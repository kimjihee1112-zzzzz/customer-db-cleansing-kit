"""
공통 유틸리티: 경로·설정 로딩, 형식 정규화(연락처/이메일/회사명/날짜), 이름 혼입 분리,
동일인 매칭·병합, customer_key 채번, 산출 파일 경로 관리.

설계서 3.2(필드별 클렌징 규칙), 3.4(동일인 매칭·병합)를 코드로 옮긴 것이다.
"""
from __future__ import annotations

import difflib
import hashlib
import json
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import yaml

if hasattr(sys.stdout, "reconfigure"):
    # Windows 콘솔(cp949)에서 em-dash 등 출력 시 UnicodeEncodeError로 죽지 않게 한다 (파일 저장은 항상 UTF-8)
    sys.stdout.reconfigure(errors="replace")

ROOT = Path(__file__).resolve().parent.parent
SOURCE_DIR = ROOT / "00_source"
BACKUP_DIR = ROOT / "01_backup"
CONFIG_DIR = ROOT / "02_config"
OUTPUT_DIR = ROOT / "04_output"
REVIEW_DIR = ROOT / "05_review"
LOG_DIR = ROOT / "06_logs"
TRASH_DIR = ROOT / "07_trash"
NEWSLETTER_DIR = ROOT / "08_newsletter"

for _d in (OUTPUT_DIR, REVIEW_DIR, LOG_DIR, TRASH_DIR):
    _d.mkdir(parents=True, exist_ok=True)

CONFIG_FILES = {
    "column_mapping": "column_mapping.yaml",
    "surname": "surname_dictionary.yaml",
    "title": "title_dictionary.yaml",
    "fit_engagement": "fit_engagement_rules.yaml",
    "db_type_mapping": "db_type_mapping.yaml",
    "email_correction": "email_correction_rules.yaml",
    "company_alias": "company_alias_map.yaml",
    "sheet_merge": "sheet_merge_rules.yaml",
    "manual_overrides": "manual_grade_overrides.yaml",
    "contact_corrections": "contact_corrections.yaml",
    "event_rules": "event_rules.yaml",
    "email_blast_exclusions": "email_blast_exclusions.yaml",
    "qa_thresholds": "qa_thresholds.yaml",
}


def load_yaml(name: str) -> dict:
    path = CONFIG_DIR / name
    if not path.exists():
        raise FileNotFoundError(f"설정파일 없음: {path}")
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def load_all_config() -> dict:
    return {key: load_yaml(fname) for key, fname in CONFIG_FILES.items()}


# ---------------------------------------------------------------------------
# 원본 파일 찾기
# ---------------------------------------------------------------------------

def resolve_source_file(cfg: dict | None = None) -> Path | None:
    """column_mapping.yaml의 source.file_patterns를 순서대로 시도해 00_source/에서 원본 1개를 찾는다.
    후보가 여러 개면 사람이 골라야 하므로 None을 반환한다(자동 선택하지 않음)."""
    cfg = cfg or load_all_config()
    patterns = cfg["column_mapping"]["source"].get("file_patterns", ["*.xlsx"])
    candidates: list[Path] = []
    for pattern in patterns:
        candidates = sorted(p for p in SOURCE_DIR.glob(pattern) if not p.name.startswith("~$"))
        if candidates:
            break
    if len(candidates) == 1:
        return candidates[0]
    if len(candidates) > 1:
        print(f"[경고] 원본 후보가 {len(candidates)}개입니다 — 자동 선택하지 않습니다: {[c.name for c in candidates]}\n"
              f"       하나만 00_source/에 남기고 나머지는 01_backup/ 등으로 옮겨주세요.")
    return None


# ---------------------------------------------------------------------------
# 연락처 정규화 (설계서 3.2 "연락처")
# ---------------------------------------------------------------------------

REVOKED_PREFIXES = ("011", "016", "017", "018", "019")


def normalize_phone(raw) -> tuple[str | None, str, str | None]:
    """
    반환: (formatted_or_None, phone_type, review_reason_or_None)
    phone_type: MOBILE / LANDLINE / INTL, 또는 내부 상태 REVIEW / INVALID (최종 phone_type에는 기록하지 않음)
    """
    if raw is None:
        return None, "INVALID", "원본 결측"
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)  # 숫자 컬럼에 결측이 섞이면 pandas가 float로 읽는다(1000000005.0)
    s = str(raw).strip()
    if not s:
        return None, "INVALID", "원본 결측"
    if s.startswith("+"):
        return s, "INTL", None  # 국제번호는 재조합하지 않고 태그만 붙인다

    digits = re.sub(r"\D", "", s)
    # 엑셀이 숫자로 읽어 앞자리 0을 떼어 낸 휴대폰(예: 1012345678)을 복원
    if len(digits) == 10 and digits.startswith("10"):
        digits = "0" + digits

    if len(digits) < 9 or len(digits) > 11:
        return None, "INVALID", f"비정상 자리수({len(digits)}자리)"
    if digits[:3] in REVOKED_PREFIXES:
        return None, "REVIEW", f"폐지 국번({digits[:3]})"
    if digits.startswith("010") and len(digits) == 11:
        return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}", "MOBILE", None
    if digits.startswith("02") and len(digits) in (9, 10):
        area, rest = digits[:2], digits[2:]
    elif len(digits) in (10, 11):
        area, rest = digits[:3], digits[3:]
    else:
        return None, "INVALID", f"패턴 불일치({digits})"
    mid = len(rest) - 4
    return f"{area}-{rest[:mid]}-{rest[mid:]}", "LANDLINE", None


# ---------------------------------------------------------------------------
# 이메일 정규화 (설계서 3.2 "이메일" / Type B)
# ---------------------------------------------------------------------------

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")


def normalize_email(raw, correction_rules: dict) -> tuple[str | None, str, str | None]:
    """반환: (email_norm_or_None, status('VALID'|'CORRECTED'|'UNKNOWN'), note)"""
    if raw is None:
        return None, "UNKNOWN", "원본 결측"
    s = str(raw).strip()
    if not s:
        return None, "UNKNOWN", "원본 결측"

    for d in correction_rules.get("multi_email_delimiter", {}).get("delimiters", [";", ","]):
        if d in s:
            s = s.split(d)[0].strip()
            break
    s = s.replace("　", "").replace(" ", "").replace("＠", "@")
    candidate = s.lower()

    # 오탈자 도메인(gmial.com 등)도 정규식은 통과하므로 typo map을 먼저 본다
    domain_map = correction_rules.get("domain_typo_map", {}) or {}
    if "@" in candidate:
        local, _, domain = candidate.partition("@")
        if domain in domain_map:
            corrected = f"{local}@{domain_map[domain]}"
            if EMAIL_RE.match(corrected):
                return corrected, "CORRECTED", f"도메인 교정: {domain} → {domain_map[domain]}"

    if EMAIL_RE.match(candidate):
        return candidate, "VALID", None
    return None, "UNKNOWN", f"형식 불일치 원본: {raw!r}"


# ---------------------------------------------------------------------------
# 회사명 정규화 (설계서 3.2 "회사명")
# ---------------------------------------------------------------------------

LEGAL_ENTITY_PATTERNS = [
    (re.compile(r"^\(주\)\s*"), ""), (re.compile(r"\s*\(주\)$"), ""),
    (re.compile(r"^주식회사\s*"), ""), (re.compile(r"\s*주식회사$"), ""),
    (re.compile(r"^㈜\s*"), ""), (re.compile(r"\s*㈜$"), ""),
    (re.compile(r"(?i)\s*,?\s*(co\.?\s*,?\s*ltd\.?|corporation|corp\.?|incorporated|inc\.?)\s*$"), ""),
]


def normalize_company_name(raw) -> str:
    """1차 표기 정규화: NFKC, 공백 제거, 법인표기 제거, 하이픈/마침표/쉼표 제거.
    예: '(주) 한빛-화학' == '한빛화학', 'Hanbit Co., Ltd.' == 'Hanbit'"""
    if not raw:
        return ""
    s = unicodedata.normalize("NFKC", str(raw)).strip()
    s = re.sub(r"\s+", "", s)
    for pattern, repl in LEGAL_ENTITY_PATTERNS:
        s = pattern.sub(repl, s)
    for ch in "-.,":
        s = s.replace(ch, "")
    return s


def resolve_company_alias(company_norm: str, alias_cfg: dict) -> str:
    """company_alias_map.yaml에 사람이 승인한 별칭만 대표명(canonical)으로 통일한다. 없는 이름은 그대로 둔다."""
    if not company_norm:
        return company_norm
    for entry in alias_cfg.get("approved_aliases", []) or []:
        canonical = normalize_company_name(entry.get("canonical"))
        aliases = {normalize_company_name(a) for a in (entry.get("aliases") or [])}
        if company_norm == canonical or company_norm in aliases:
            return canonical
    return company_norm


def resolve_company_site(company_norm: str, alias_cfg: dict) -> tuple[str, str | None]:
    """site_splits에 등록된 표기만 (대표 회사명, 사업장)으로 나눈다. 예: '한빛화학(울산)' -> ('한빛화학', '울산')"""
    if not company_norm:
        return company_norm, None
    for entry in alias_cfg.get("site_splits", []) or []:
        if company_norm == normalize_company_name(entry.get("match")):
            return normalize_company_name(entry.get("company")), entry.get("site")
    return company_norm, None


# ---------------------------------------------------------------------------
# 날짜
# ---------------------------------------------------------------------------

DATE_KOR_RE = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
DATE_ISO_RE = re.compile(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})")


def normalize_date(raw) -> str | None:
    """'YYYY년 MM월 DD일' / 'YYYY-MM-DD' / datetime → ISO 날짜 문자열."""
    if raw is None:
        return None
    if isinstance(raw, datetime):
        return raw.date().isoformat()
    if isinstance(raw, date):
        return raw.isoformat()
    s = str(raw).strip()
    m = DATE_KOR_RE.search(s) or DATE_ISO_RE.search(s)
    if not m:
        return None
    try:
        return date(*(int(x) for x in m.groups())).isoformat()
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# 이름 혼입 분리 (설계서 3.2 "이름" 규칙 ①~④)
# ---------------------------------------------------------------------------

ORG_UNIT_SUFFIXES = ("팀", "실", "파트", "본부", "센터", "그룹", "처")


def split_mixed_name(raw_name, company_name_raw, surname_cfg: dict, title_cfg: dict, alias_cfg: dict | None = None) -> dict:
    """'홍길동 부장 한빛화학 안전팀' 같은 혼입 이름을 이름/직함/부서로 나눈다.
    반환: dict(name, title, department, review_flag, review_reason)"""
    result = {"name": None, "title": None, "department": None, "review_flag": False, "review_reason": None}
    name_str = str(raw_name).strip() if raw_name else ""
    tokens = name_str.split()
    if not tokens:
        result.update(review_flag=True, review_reason="이름 원본 결측")
        return result

    # 영문 이름은 한글 성씨 사전 대상이 아니다
    if not re.search(r"[가-힣]", name_str):
        result["name"] = name_str
        return result

    doubles = surname_cfg.get("double_character_surnames", []) or []
    singles = surname_cfg.get("single_character_surnames", []) or []
    first, rest = tokens[0], tokens[1:]
    if not (any(first.startswith(d) and len(first) > len(d) for d in doubles)
            or any(first.startswith(s) for s in singles)):
        result.update(review_flag=True, review_reason=f"첫 토큰 '{first}'이 성씨 사전에 없음")
        return result

    job_titles = title_cfg.get("job_titles", []) or []
    dept_hints = title_cfg.get("department_hint_words", []) or []

    # '홍길동부장'처럼 붙어 있는 경우 — 긴 직함부터 끝부분 매칭
    name_token = first
    for jt in sorted(job_titles, key=len, reverse=True):
        if name_token.endswith(jt) and len(name_token) > len(jt):
            name_token = name_token[: -len(jt)]
            result["title"] = jt
            result.update(review_flag=True,
                          review_reason=f"이름+직함 붙어있어 자동분리: '{first}' → '{name_token}' + '{jt}' (확인 권장)")
            break
    result["name"] = name_token

    remaining = []
    for tok in rest:
        if tok in job_titles:
            result["title"] = tok
        elif tok in dept_hints or any(tok.endswith(s) and len(tok) > len(s) for s in ORG_UNIT_SUFFIXES):
            result["department"] = f"{result['department']} {tok}" if result["department"] else tok
        else:
            remaining.append(tok)

    # 규칙③: 회사명과 같은 잔여 토큰은 폐기 (승인된 별칭까지 반영해 비교)
    if company_name_raw:
        def _norm(x):
            n = normalize_company_name(x)
            return resolve_company_alias(n, alias_cfg) if alias_cfg else n
        company_norm = _norm(company_name_raw)
        # 한 글자 토큰은 회사명에 우연히 포함될 수 있어(예: '원') 폐기하지 않고 review로 남긴다
        remaining = [t for t in remaining if len(_norm(t)) < 2 or _norm(t) not in company_norm]

    if remaining:
        result.update(review_flag=True, review_reason=f"미분류 잔여 토큰: {remaining}")
    return result


# ---------------------------------------------------------------------------
# customer_key 채번 — 결정론적(같은 시트·행이면 재실행해도 같은 키)
# ---------------------------------------------------------------------------

def generate_customer_key(source_sheet: str, source_row_id, prefix: str = "CUS") -> str:
    digest = hashlib.sha1(f"{source_sheet}|{source_row_id}".encode("utf-8")).hexdigest()[:10].upper()
    return f"{prefix}-{digest}"


# ---------------------------------------------------------------------------
# 동일인 매칭·병합 (설계서 3.4)
# ---------------------------------------------------------------------------

def name_company_similarity(name_a, company_a, name_b, company_b) -> float:
    """이름+회사명 유사도(0~1). 3순위 후보 스코어링 전용(자동 병합에 쓰지 않음).
    이름 유사도가 0.8 미만이면 0점 — 같은 회사 동료끼리 회사명 덕분에 높은 점수를 받는 것을 막는다."""
    name_a, name_b = (name_a or "").strip(), (name_b or "").strip()
    if not name_a or not name_b:
        return 0.0
    name_sim = difflib.SequenceMatcher(None, name_a, name_b).ratio()
    if name_sim < 0.8:
        return 0.0
    company_a, company_b = (company_a or "").strip(), (company_b or "").strip()
    if not company_a or not company_b:
        return name_sim
    return (name_sim + difflib.SequenceMatcher(None, company_a, company_b).ratio()) / 2


def find_duplicate_candidates(records: list[dict], similarity_threshold: float = 0.85) -> dict:
    """1순위 이메일·2순위 휴대폰 완전일치는 자동 그룹으로, 3순위 이름+회사명 유사도는 사람 승인 후보로 반환.
    반환: {"auto_groups": [[idx,...]], "similarity_candidates": [(i, j, score)]}"""
    n = len(records)
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    by_key: dict[tuple, list[int]] = {}
    for i, r in enumerate(records):
        if r.get("email_norm"):
            by_key.setdefault(("email", r["email_norm"]), []).append(i)
        if r.get("mobile_phone"):
            by_key.setdefault(("phone", r["mobile_phone"]), []).append(i)

    matched = set()
    for idxs in by_key.values():
        if len(idxs) > 1:
            matched.update(idxs)
            for k in idxs[1:]:
                ra, rb = find(idxs[0]), find(k)
                if ra != rb:
                    parent[ra] = rb

    groups: dict[int, list[int]] = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)
    auto_groups = [g for g in groups.values() if len(g) > 1]

    unmatched = [i for i in range(n) if i not in matched]
    candidates = []
    for a in range(len(unmatched)):
        for b in range(a + 1, len(unmatched)):
            i, j = unmatched[a], unmatched[b]
            score = name_company_similarity(records[i].get("name"), records[i].get("company_name_norm"),
                                            records[j].get("name"), records[j].get("company_name_norm"))
            if score >= similarity_threshold:
                candidates.append((i, j, round(score, 4)))
    candidates.sort(key=lambda t: t[2], reverse=True)
    return {"auto_groups": auto_groups, "similarity_candidates": candidates}


def merge_records(records: list[dict], date_field: str = "card_registered_date") -> dict:
    """결측은 상호 보완, 상충 필드는 최신 date_field 레코드 값 채택, 출처는 배열로 보존.
    입력 레코드는 source_sheet/source_row_id를 단일값으로 가진다고 가정한다."""
    def _d(r):
        try:
            return datetime.fromisoformat(str(r.get(date_field)))
        except (TypeError, ValueError):
            return datetime.min

    ordered = sorted(records, key=_d, reverse=True)
    merged = dict(ordered[0])
    for r in ordered[1:]:
        for k, v in r.items():
            if k in ("source_sheet", "source_row_id", "review_reason"):
                continue
            if merged.get(k) in (None, "") and v not in (None, ""):
                merged[k] = v
    merged["source_sheet"] = [r.get("source_sheet") for r in ordered]
    merged["source_row_id"] = [r.get("source_row_id") for r in ordered]
    merged["review_reason"] = [x for r in ordered for x in (r.get("review_reason") or [])]
    memos = [r.get("memo") for r in ordered if r.get("memo")]
    merged["memo"] = "; ".join(dict.fromkeys(memos)) if memos else None
    return merged


# ---------------------------------------------------------------------------
# 산출 파일 경로 — 덮어쓰지 않고 매 실행마다 타임스탬프 새 파일
# ---------------------------------------------------------------------------

def timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def new_output_path(name: str, ext: str = "xlsx", directory: Path = OUTPUT_DIR) -> Path:
    """예: new_output_path('master_DB') -> 04_output/master_DB_20260101_093000.xlsx (같은 초에 겹치면 -2, -3 ...)"""
    directory.mkdir(parents=True, exist_ok=True)
    base = f"{name}_{timestamp()}"
    path = directory / f"{base}.{ext}"
    seq = 2
    while path.exists():
        path = directory / f"{base}-{seq}.{ext}"
        seq += 1
    return path


def latest_file(directory: Path, pattern: str) -> Path | None:
    files = sorted(directory.glob(pattern))
    return files[-1] if files else None


# ---------------------------------------------------------------------------
# 원본 변경 여부 추적 — 같은 원본이면 build_master 재실행을 건너뛴다
# ---------------------------------------------------------------------------

SOURCE_STATE_PATH = LOG_DIR / "source_state.json"


def file_hash(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def load_source_state() -> dict:
    if not SOURCE_STATE_PATH.exists():
        return {}
    return json.loads(SOURCE_STATE_PATH.read_text(encoding="utf-8"))


def save_source_state(state: dict) -> None:
    SOURCE_STATE_PATH.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def write_log(name: str, payload: dict) -> Path:
    path = LOG_DIR / f"{name}_{timestamp()}.json"
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    print(f"로그 저장: {path}")
    print(json.dumps(payload, ensure_ascii=False, indent=2, default=str))
    return path


# ---------------------------------------------------------------------------
# 헤더 별칭 — 양식이 매번 다른 명단(추가분/행사명단/수신동의)을 표준 컬럼으로 맞춘다
# ---------------------------------------------------------------------------

HEADER_ALIASES = {
    "company_name_raw": ["회사", "회사명", "업체명", "소속", "기관명", "company"],
    "name_raw": ["이름", "성명", "담당자", "name"],
    "classification_raw": ["고객사 분류", "고객분류", "분류", "구분"],
    "department_raw": ["부서", "부서명", "department"],
    "title_raw": ["직함", "직급", "직책", "직위", "title"],
    "email_raw": ["이메일", "이메일주소", "전자 메일 주소", "email", "e-mail", "메일"],
    "mobile_phone_raw": ["휴대폰", "핸드폰", "휴대폰번호", "핸드폰번호", "휴대전화", "h.p", "mobile", "연락처", "전화번호"],
    "work_phone_raw": ["근무처 전화", "회사전화", "사무실전화"],
    "work_fax_raw": ["근무처 팩스", "팩스", "fax"],
    "address_raw": ["주소", "근무지 주소", "근무지 주소 번지"],
    "card_registered_date_raw": ["명함 등록일", "명함등록일", "등록일"],
    "memo_raw": ["메모", "비고", "memo"],
    "attendance_raw": ["참석여부", "참석 여부", "참석"],
}


def map_headers(columns, aliases: dict[str, list[str]] = HEADER_ALIASES) -> dict[str, str]:
    """{원본 헤더: 표준 필드} — 대소문자·앞뒤 공백 무시. 같은 표준 필드는 처음 나온 헤더 하나만 쓴다."""
    lookup = {a.strip().lower(): std for std, al in aliases.items() for a in al}
    mapping, used = {}, set()
    for c in columns:
        std = lookup.get(str(c).strip().lower())
        if std and std not in used:
            mapping[c] = std
            used.add(std)
    return mapping
