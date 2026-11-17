"""
master_DB 파일 읽기/쓰기와 레코드 공통 처리.

master_DB 워크북 구조:
  - master_DB 시트: 등급 체계 대상(고객티어 + 잠재고객 A/B/C급) 전체
  - DB_type별 시트: 고객티어 / 잠재고객A급 / 잠재고객B급 / 잠재고객C급 / 협력사 / 경쟁사 / 기타
    (협력사·경쟁사·기타는 등급 체계 밖이라 master_DB 시트에는 없고 자기 시트에만 있다)
  - 그 밖의 부가 시트(예: 행사 제외명단)는 다음 갱신 때도 그대로 옮겨진다
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

import common

MAIN_SHEET = "master_DB"
MASTER_PREFIX = "master_DB"
DB_TYPE_SHEET_ORDER = ["고객티어", "잠재고객A급", "잠재고객B급", "잠재고객C급", "협력사", "경쟁사", "기타"]
POTENTIAL = ("잠재고객A급", "잠재고객B급", "잠재고객C급")
ARRAY_FIELDS = ("source_sheet", "source_row_id", "review_reason")
EVENT_PREFIX = "event_"

OUTPUT_COLUMNS = [
    "customer_key", "name", "title", "department",
    "company_name_raw", "company_name_norm", "company_site", "industry",
    "mobile_phone", "work_phone", "work_fax", "phone_type",
    "email", "email_norm", "address_raw", "card_registered_date", "memo",
    "db_type", "fit_score", "engagement_score", "fit_evidence", "engagement_evidence",
    "tier_source", "no_signal",
    "source_sheet", "source_row_id",
    "review_flag", "review_reason",
]


def category_only_values(cfg: dict) -> set[str]:
    return set(cfg["db_type_mapping"].get("category_only") or ["협력사", "경쟁사", "기타"])


def latest_master_path() -> Path:
    path = common.latest_file(common.OUTPUT_DIR, f"{MASTER_PREFIX}_*.xlsx")
    if path is None:
        raise FileNotFoundError(f"{common.OUTPUT_DIR}에 {MASTER_PREFIX}_*.xlsx가 없습니다 — build_master.py를 먼저 실행하세요")
    return path


def _clean(v):
    if isinstance(v, float) and pd.isna(v):
        return None
    return v


def read_master(path: Path, cfg: dict) -> tuple[list[dict], dict[str, pd.DataFrame]]:
    """반환: (전체 레코드[master_DB 시트 + 협력사/경쟁사/기타 시트], 레코드가 아닌 부가 시트 {이름: df})"""
    xl = pd.ExcelFile(path)
    record_sheets = [MAIN_SHEET] + [s for s in DB_TYPE_SHEET_ORDER if s in category_only_values(cfg)]
    records: list[dict] = []
    for sheet in record_sheets:
        if sheet not in xl.sheet_names:
            continue
        for row in pd.read_excel(xl, sheet_name=sheet).to_dict(orient="records"):
            rec = {k: _clean(v) for k, v in row.items()}
            for f in ARRAY_FIELDS:
                val = rec.get(f)
                if isinstance(val, str):
                    try:
                        val = json.loads(val)
                    except json.JSONDecodeError:
                        pass
                rec[f] = [] if val in (None, "") else (val if isinstance(val, list) else [val])
            records.append(rec)
    known = set(DB_TYPE_SHEET_ORDER) | {MAIN_SHEET}
    extra = {s: pd.read_excel(xl, sheet_name=s) for s in xl.sheet_names if s not in known}
    return records, extra


def identity_key(rec: dict) -> tuple:
    """'이미 master에 있는 사람인가' 판단용: email_norm 우선, 없으면 (이름, 회사명 정규화)."""
    if rec.get("email_norm"):
        return ("email", str(rec["email_norm"]).lower())
    if rec.get("name") or rec.get("company_name_norm"):
        return ("name_company", rec.get("name"), rec.get("company_name_norm"))
    return ("customer_key", rec.get("customer_key"))


def to_output_df(records: list[dict], event_cols: list[str] | None = None) -> pd.DataFrame:
    if event_cols is None:
        event_cols = sorted({k for r in records for k in r if k.startswith(EVENT_PREFIX)})
    columns = OUTPUT_COLUMNS + event_cols
    rows = []
    for r in records:
        row = {c: r.get(c) for c in columns}
        for f in ARRAY_FIELDS:
            row[f] = json.dumps(row[f] if row[f] is not None else [], ensure_ascii=False, default=str)
        rows.append(row)
    return pd.DataFrame(rows, columns=columns)


def write_master(records: list[dict], cfg: dict, extra_sheets: dict[str, pd.DataFrame] | None = None) -> Path:
    """새 타임스탬프 master_DB 파일을 쓴다(기존 파일은 덮어쓰지 않음). 반환: 저장 경로"""
    cat_only = category_only_values(cfg)
    main = [r for r in records if r.get("db_type") not in cat_only]
    event_cols = sorted({k for r in records for k in r if k.startswith(EVENT_PREFIX)})

    by_type: dict[str, list[dict]] = {t: [] for t in DB_TYPE_SHEET_ORDER}
    for r in records:
        by_type.setdefault(r.get("db_type") or "미분류", []).append(r)

    path = common.new_output_path(MASTER_PREFIX)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        to_output_df(main, event_cols).to_excel(w, index=False, sheet_name=MAIN_SHEET)
        for t, recs in by_type.items():
            to_output_df(recs, event_cols).to_excel(w, index=False, sheet_name=t[:31])
        for name, df in (extra_sheets or {}).items():
            df.to_excel(w, index=False, sheet_name=name[:31])
    print(f"저장: {path} (master_DB {len(main)}건 + 협력사·경쟁사·기타 {len(records) - len(main)}건 = {len(records)}건)")
    return path


def split_type_b_trash(records: list[dict]) -> tuple[list[dict], list[dict]]:
    """설계서 4절: 이메일도(형식오류 포함) 휴대폰도 근무처 전화도 없는 '완전 무연락' 레코드만 휴지통으로."""
    kept, trashed = [], []
    for r in records:
        if not r.get("email_norm") and not r.get("mobile_phone") and not r.get("work_phone"):
            trashed.append(r)
        else:
            kept.append(r)
    return kept, trashed


def write_trash(records: list[dict], label: str) -> Path | None:
    """휴지통 파일: 사유 + 원본 출처 + 전체 필드 스냅샷(복구 가능)."""
    if not records:
        return None
    rows = []
    for r in records:
        reason = r.get("_trash_reason") or (
            "unknown mail — 형식오류 교정불가 및 대체연락처 없음" if r.get("email") and not r.get("email_norm")
            else "이메일·전화 모두 없음 — 완전 무연락")
        rows.append({
            "customer_key": r.get("customer_key"), "name": r.get("name"),
            "company_name_norm": r.get("company_name_norm"), "삭제사유": reason, "삭제일시": common.timestamp(),
            "원본출처": json.dumps({"source_sheet": r.get("source_sheet"), "source_row_id": r.get("source_row_id")},
                               ensure_ascii=False, default=str),
            "원본데이터": json.dumps(r, ensure_ascii=False, default=str),
        })
    path = common.new_output_path(f"휴지통_{label}", directory=common.TRASH_DIR)
    pd.DataFrame(rows).to_excel(path, index=False)
    print(f"저장(휴지통): {path} ({len(rows)}건)")
    return path


def db_type_counts(records: list[dict]) -> dict:
    return pd.Series([r.get("db_type") for r in records], dtype=object).value_counts().to_dict()
