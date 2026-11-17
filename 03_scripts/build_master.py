"""
최초 구축(전체 재생성) — 설계서 8절 2~12단계.

00_source/의 원본을 column_mapping.yaml 기준으로 읽어 표준 스키마로 바꾸고(Type A), 시트 간 동일인을
병합(3.4)한 뒤 DB_type을 판정(3.3)해 04_output/master_DB_<timestamp>.xlsx를 만든다.
휴지통(Type B)·사람 검토 목록(05_review)·실행 로그(06_logs)도 함께 남긴다.

⚠ 최초 구축이나 규칙 자체를 바꿔 전체를 다시 계산해야 할 때만 쓴다. 일상적인 신규 리드 반영은
  update_master_incremental.py(새 원본 vs 최신 master 증분)를 쓴다 — 설계서 8-A.

    python 03_scripts/build_master.py            # 원본이 지난 실행과 같으면 건너뜀
    python 03_scripts/build_master.py --force    # 강제로 다시 생성
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

import common
import grade
import master_io as mio

TRUTHY = {"o", "y", "yes", "참석", "참가", "1", "true", "v", "✓"}

# 회사명에 이직을 "<원회사> -> 이직" 또는 "<원회사> -> <새회사>"로 적는 관행 지원:
# company_name_raw는 원문 보존, company_name_norm은 '이직'이면 원회사, 새 회사명이 있으면 새 회사로 계산
JOB_CHANGE_ARROW_RE = re.compile(r"^(.*?)\s*->\s*(.+?)\s*$")


def is_truthy(v) -> bool:
    return v is not None and str(v).strip().lower() in TRUTHY


def company_norm_and_site(raw, alias_cfg: dict) -> tuple[str | None, str | None]:
    if raw and (m := JOB_CHANGE_ARROW_RE.match(str(raw))):
        old, new = m.group(1).strip(), m.group(2).strip()
        raw = old if new == "이직" else new
    norm = common.normalize_company_name(raw) or None
    if not norm:
        return None, None
    norm, site = common.resolve_company_site(norm, alias_cfg)
    return common.resolve_company_alias(norm, alias_cfg), site


def _clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, str) and not v.strip():
        return None
    return v


# ---------------------------------------------------------------------------
# Type A 표준화
# ---------------------------------------------------------------------------

def standardize_record(rec: dict, split_name: bool, cfg: dict) -> dict:
    """원본 raw 필드(name_raw, email_raw ...)를 표준 필드로 바꾸고 review_reason을 누적한다."""
    rec = {k: _clean(v) for k, v in rec.items()}
    reasons: list[str] = list(rec.get("review_reason") or [])

    if split_name:
        s = common.split_mixed_name(rec.get("name_raw"), rec.get("company_name_raw"),
                                    cfg["surname"], cfg["title"], cfg["company_alias"])
        rec["name"] = s["name"]
        rec["title"] = rec.get("title_raw") or s["title"]
        rec["department"] = rec.get("department_raw") or s["department"]
        if s["review_flag"]:
            reasons.append(f"name_split: {s['review_reason']}")
    else:
        rec["name"] = str(rec["name_raw"]).strip() if rec.get("name_raw") else None
        rec["title"] = rec.get("title_raw")
        rec["department"] = rec.get("department_raw")

    phone_types = []
    for field in ("mobile_phone", "work_phone", "work_fax"):
        rec[field] = None
        if rec.get(f"{field}_raw") is not None:
            formatted, ptype, reason = common.normalize_phone(rec[f"{field}_raw"])
            rec[field] = formatted
            if field != "work_fax":
                phone_types.append(ptype)
            if reason:
                reasons.append(f"{field}: {reason}")
    # 휴대폰 칸에 유선번호가 들어온 경우 근무처 전화로 옮긴다
    if rec["mobile_phone"] and phone_types and phone_types[0] == "LANDLINE":
        rec["work_phone"] = rec["work_phone"] or rec["mobile_phone"]
        rec["mobile_phone"] = None
    rec["phone_type"] = next((t for t in phone_types if t in ("MOBILE", "LANDLINE", "INTL")), None)

    email_norm, status, note = common.normalize_email(rec.get("email_raw"), cfg["email_correction"])
    rec["email"] = rec.get("email_raw")
    rec["email_norm"] = email_norm
    if note and status != "VALID" and rec.get("email_raw"):
        reasons.append(f"email: {note}")

    rec["company_name_norm"], rec["company_site"] = company_norm_and_site(rec.get("company_name_raw"), cfg["company_alias"])
    rec["card_registered_date"] = common.normalize_date(rec.get("card_registered_date_raw"))
    rec["memo"] = rec.get("memo_raw")
    rec["industry"] = rec.get("industry_raw")
    rec["review_reason"] = reasons
    rec["review_flag"] = bool(reasons)
    return rec


def load_sheet(src: Path, sheet_name: str, sheet_cfg: dict) -> list[dict]:
    header_row = sheet_cfg.get("header_row", 1)
    df = pd.read_excel(src, sheet_name=sheet_name, header=header_row - 1)
    df = df.drop(columns=[c for c in sheet_cfg.get("drop_columns", []) if c in df.columns])
    records = []
    for i, row in df.iterrows():
        if row.isna().all():
            continue  # 서식만 남은 빈 행
        rec = {"source_sheet": sheet_name, "source_row_id": header_row + 1 + int(i)}
        for std_field, raw_col in sheet_cfg["columns"].items():
            rec[std_field] = row.get(raw_col) if raw_col in df.columns else None
        records.append(rec)
    return records


# ---------------------------------------------------------------------------
# 행사 이력 / 파생 조건
# ---------------------------------------------------------------------------

def event_labels(cfg: dict) -> tuple[dict[str, str], dict[str, str]]:
    """반환: ({attendance 필드: 이벤트 라벨}, {시트명: 이벤트 라벨})
    - attendance_<...>_raw 필드: 원본 헤더 텍스트(공백 제거)를 그대로 이벤트 라벨로 쓴다
    - 시트에 event_label이 있으면 그 시트에 있는 사람 전원이 해당 행사 참가자"""
    field_labels, sheet_labels = {}, {}
    for sheet, scfg in cfg["column_mapping"]["source"]["sheets"].items():
        for field, header in scfg["columns"].items():
            if field.startswith("attendance_") and field.endswith("_raw"):
                field_labels[field] = re.sub(r"\s+", "", str(header))
        if scfg.get("event_label"):
            sheet_labels[sheet] = scfg["event_label"]
    return field_labels, sheet_labels


def apply_event_history(rec: dict, cfg: dict) -> None:
    field_labels, sheet_labels = event_labels(cfg)
    attended = False
    for field, label in field_labels.items():
        if is_truthy(rec.get(field)):
            rec[f"{mio.EVENT_PREFIX}{label}"] = "참가"
            attended = True
    for sheet in rec.get("source_sheet") or []:
        if sheet in sheet_labels:
            rec[f"{mio.EVENT_PREFIX}{sheet_labels[sheet]}"] = "참가"
            attended = True
    # fit_engagement_rules.yaml의 서술형 신호(high_if)가 참조하는 파생 조건
    rec["_cond_참석이력"] = attended


# ---------------------------------------------------------------------------
# 사람 승인 설정 반영 (manual_grade_overrides.yaml / contact_corrections.yaml)
# ---------------------------------------------------------------------------

def apply_contact_corrections(records: list[dict], cfg: dict) -> int:
    """customer_key 단위 연락처 정정. 정정한 raw 값으로 email_norm / company_name_norm을 다시 계산한다."""
    entries = {e["customer_key"]: e for e in (cfg["contact_corrections"].get("corrections") or [])}
    n = 0
    for rec in records:
        e = entries.get(rec.get("customer_key"))
        if not e:
            continue
        fields = e.get("fields") or {}
        for field, value in fields.items():
            rec[field] = value
            if not field.endswith("_raw") and f"{field}_raw" in rec:
                rec[f"{field}_raw"] = value
        if "email_raw" in fields or "email" in fields:
            raw = fields.get("email_raw", fields.get("email"))
            rec["email"] = raw
            rec["email_norm"] = common.normalize_email(raw, cfg["email_correction"])[0]
        if "company_name_raw" in fields:
            rec["company_name_norm"], rec["company_site"] = company_norm_and_site(fields["company_name_raw"], cfg["company_alias"])
        if "mobile_phone_raw" in fields:
            rec["mobile_phone"] = common.normalize_phone(fields["mobile_phone_raw"])[0]
        tag = f"contact_correction: {e.get('reason') or '연락처 정정'}"
        rec["review_reason"] = list(rec.get("review_reason") or [])
        if tag not in rec["review_reason"]:
            rec["review_reason"].append(tag)
        rec["review_flag"] = True
        n += 1
    return n


def apply_bounced_emails(records: list[dict], cfg: dict) -> int:
    """반송 확인된 이메일은 공란 처리 + review (다른 연락처가 없으면 이후 Type B 휴지통으로 간다)."""
    entries = {e["customer_key"]: e for e in (cfg["contact_corrections"].get("bounced") or [])}
    n = 0
    for rec in records:
        e = entries.get(rec.get("customer_key"))
        if e:
            rec["email"] = rec["email_norm"] = None
            rec["review_reason"] = list(rec.get("review_reason") or []) + [f"bounced_email: {e.get('reason') or '메일 반송'}"]
            rec["review_flag"] = True
            n += 1
    return n


def apply_manual_grade_overrides(records: list[dict], cfg: dict) -> int:
    """사람이 승인한 개별 DB_type 조정. fit/engagement 근거는 그대로 두고 db_type·tier_source만 바꾼다."""
    ov = cfg["manual_overrides"]
    common_meta = ov.get("common") or {}
    by_key = {p["customer_key"]: p for p in (ov.get("promotions") or [])}
    by_company = {common.normalize_company_name(p["company"]): p for p in (ov.get("company_promotions") or [])}
    n = 0
    for rec in records:
        p = by_key.get(rec.get("customer_key")) or by_company.get(rec.get("company_name_norm") or "")
        if not p:
            continue
        reason = p.get("reason") or common_meta.get("reason") or "manual override"
        approved = f"{p.get('approved_by') or common_meta.get('approved_by')}, {p.get('approved_date') or common_meta.get('approved_date')}"
        if rec.get("db_type") != p["target_db_type"]:
            rec["tier_source"] = f"manual_override: {reason} (승인: {approved}, 이전: {rec.get('db_type')})"
            rec["db_type"] = p["target_db_type"]
            n += 1
    return n


def split_manual_trash(records: list[dict], cfg: dict) -> tuple[list[dict], list[dict]]:
    """manual_grade_overrides.yaml의 manual_trash — 연락처가 있어도 사람이 폐기로 확인한 레코드."""
    entries = {e["customer_key"]: e for e in (cfg["manual_overrides"].get("manual_trash") or [])}
    kept, trashed = [], []
    for rec in records:
        e = entries.get(rec.get("customer_key"))
        if e:
            rec = dict(rec, _trash_reason=f"사람 확인 후 폐기: {e.get('reason', '')} (승인: {e.get('approved_by')}, {e.get('approved_date')})")
            trashed.append(rec)
        else:
            kept.append(rec)
    return kept, trashed


def split_job_change_trash(records: list[dict], cfg: dict) -> tuple[list[dict], list[dict]]:
    """메모에 이직이 '확정'된 레코드는 휴지통으로 ('이직예정'처럼 제외 키워드가 함께 있으면 유지)."""
    rule = cfg["db_type_mapping"].get("job_change_trash") or {}
    if not rule.get("enabled", True):
        return records, []
    kw = rule.get("memo_keyword", "이직")
    excl = rule.get("exclude_if_contains", ["예정"])
    kept, trashed = [], []
    for rec in records:
        memo = str(rec.get("memo") or "")
        if kw in memo and not any(x in memo for x in excl):
            trashed.append(dict(rec, _trash_reason=f"담당자 이직 확인(메모: {memo})"))
        else:
            kept.append(rec)
    return kept, trashed


def build_manual_new_records(cfg: dict) -> list[dict]:
    """contact_corrections.yaml의 new_records — 원본에 없는 담당자를 같은 표준화 로직으로 편입."""
    out = []
    sheet = "수동추가"
    for i, e in enumerate(cfg["contact_corrections"].get("new_records") or [], start=1):
        rec = {"source_sheet": sheet, "source_row_id": i}
        rec.update({k: v for k, v in e.items() if k.endswith("_raw")})
        std = standardize_record(rec, split_name=False, cfg=cfg)
        std["customer_key"] = common.generate_customer_key(sheet, i, key_prefix(cfg))
        std["review_reason"].append(f"manual_new_record: {e.get('reason') or '수동 추가'}")
        std["review_flag"] = True
        out.append(std)
    return out


def key_prefix(cfg: dict) -> str:
    return cfg["column_mapping"].get("customer_key_prefix", "CUS")


# ---------------------------------------------------------------------------
# 전체 빌드
# ---------------------------------------------------------------------------

def build_records(cfg: dict, src: Path) -> tuple[list[dict], list[dict]]:
    """반환: (등급 판정까지 끝난 레코드, 사람 승인 필요한 3순위 동일인 후보)"""
    sheets = cfg["column_mapping"]["source"]["sheets"]
    raw: list[dict] = []
    for sheet_name, scfg in sheets.items():
        for rec in load_sheet(src, sheet_name, scfg):
            std = standardize_record(rec, split_name=scfg.get("split_name", False), cfg=cfg)
            std["customer_key"] = common.generate_customer_key(sheet_name, std["source_row_id"], key_prefix(cfg))
            raw.append(std)
        print(f"  - 시트 '{sheet_name}': {sum(1 for r in raw if r['source_sheet'] == sheet_name)}건")

    apply_contact_corrections(raw, cfg)
    apply_bounced_emails(raw, cfg)
    raw.extend(build_manual_new_records(cfg))

    merge_cfg = cfg["sheet_merge"]
    review_candidates: list[dict] = []
    if merge_cfg.get("enabled", True):
        dup = common.find_duplicate_candidates(raw, merge_cfg.get("similarity_threshold", 0.85))
        merged_idx = set()
        records = []
        for group in dup["auto_groups"]:
            # 병합 사실은 source_sheet/source_row_id 배열에 남으므로 review 사유로는 올리지 않는다
            records.append(common.merge_records([raw[i] for i in group],
                                                merge_cfg.get("conflict_date_field", "card_registered_date")))
            merged_idx.update(group)
        for i, r in enumerate(raw):
            if i not in merged_idx:
                records.append(dict(r, source_sheet=[r["source_sheet"]], source_row_id=[r["source_row_id"]]))
        for i, j, score in dup["similarity_candidates"]:
            a, b = raw[i], raw[j]
            review_candidates.append({
                "유사도": score,
                "A_customer_key": a["customer_key"], "A_이름": a.get("name"), "A_회사": a.get("company_name_norm"),
                "A_출처": f"{a['source_sheet']}:{a['source_row_id']}",
                "B_customer_key": b["customer_key"], "B_이름": b.get("name"), "B_회사": b.get("company_name_norm"),
                "B_출처": f"{b['source_sheet']}:{b['source_row_id']}",
                "판단(동일인/별개)": "",
            })
        print(f"  - 동일인 자동 병합 {len(dup['auto_groups'])}그룹 / 사람 확인 후보 {len(review_candidates)}쌍")
    else:
        records = [dict(r, source_sheet=[r["source_sheet"]], source_row_id=[r["source_row_id"]]) for r in raw]

    for rec in records:
        apply_event_history(rec, cfg)
        rec.update(grade.determine_db_type(rec, cfg["fit_engagement"], cfg["db_type_mapping"]))
        rec["review_flag"] = bool(rec.get("review_reason"))
    n_override = apply_manual_grade_overrides(records, cfg)
    if n_override:
        print(f"  - 수동 등급 조정 {n_override}건 반영")
    return records, review_candidates


def tier_company_fuzzy_candidates(records: list[dict], cfg: dict, cutoff: float = 0.6) -> list[dict]:
    """계약 실적 회사 리스트 중 완전일치 안 된 이름과 비슷한 DB 회사명 — 사람 확인용(자동 반영 안 함)."""
    import difflib
    lst = cfg["db_type_mapping"].get("customer_tier_company_list") or {}
    known = lst.get("exact_match_companies") or []
    dismissed = {e.get("candidate") for e in (lst.get("reviewed_non_matches") or [])}
    db_companies = sorted({r["company_name_norm"] for r in records if r.get("company_name_norm")})
    out = []
    for k in known:
        if k in db_companies:
            continue
        for m in difflib.get_close_matches(k, db_companies, n=3, cutoff=cutoff):
            out.append({"계약실적_회사명": k, "DB_회사명_후보": m,
                        "유사도": round(difflib.SequenceMatcher(None, k, m).ratio(), 4),
                        "검토상태": "검토완료(별개)" if m in dismissed else "미검토"})
    return out


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--force", action="store_true", help="원본이 지난 실행과 같아도 다시 생성")
    args = parser.parse_args()

    cfg = common.load_all_config()
    src = common.resolve_source_file(cfg)
    if src is None:
        raise SystemExit("00_source/에서 원본을 찾지 못했습니다 (column_mapping.yaml의 source.file_patterns 확인)")

    h = common.file_hash(src)
    state = common.load_source_state()
    if not args.force and state.get("hash") == h:
        print(f"[건너뜀] 원본({src.name})이 지난 실행과 같습니다 — 다시 만들려면 --force")
        return

    print(f"[원본] {src.name}")
    records, review_candidates = build_records(cfg, src)

    records, manual_trash = split_manual_trash(records, cfg)
    records, job_trash = split_job_change_trash(records, cfg)
    records, typeb_trash = mio.split_type_b_trash(records)
    trash = manual_trash + job_trash + typeb_trash

    out_path = mio.write_master(records, cfg)
    mio.write_trash(trash, "build")

    ts = common.timestamp()
    if review_candidates:
        p = common.REVIEW_DIR / f"동일인_후보_{ts}.xlsx"
        pd.DataFrame(review_candidates).to_excel(p, index=False)
        print(f"저장(사람 확인): {p}")
    name_fail = [r for r in records if any(str(x).startswith("name_split") for x in r.get("review_reason") or [])]
    if name_fail:
        p = common.REVIEW_DIR / f"이름분리_확인_{ts}.xlsx"
        mio.to_output_df(name_fail).to_excel(p, index=False)
        print(f"저장(사람 확인): {p} ({len(name_fail)}건)")
    fuzzy = tier_company_fuzzy_candidates(records, cfg)
    if fuzzy:
        p = common.REVIEW_DIR / f"계약실적_회사명_유사후보_{ts}.xlsx"
        pd.DataFrame(fuzzy).to_excel(p, index=False)
        print(f"저장(사람 확인): {p} ({len(fuzzy)}건)")

    common.write_log("build_master", {
        "원본": src.name, "산출파일": out_path.name, "전체_건수": len(records),
        "DB_type_분포": mio.db_type_counts(records),
        "근거신호없이_C급": sum(1 for r in records if r.get("no_signal")),
        "review_flag_건수": sum(1 for r in records if r.get("review_flag")),
        "휴지통": {"수동": len(manual_trash), "이직": len(job_trash), "완전무연락": len(typeb_trash)},
        "동일인_후보(사람확인)": len(review_candidates),
        "fit_engagement_rules_status": cfg["fit_engagement"].get("status"),
    })
    state.update({"hash": h, "source_file": src.name, "processed_at": common.timestamp()})
    common.save_source_state(state)


if __name__ == "__main__":
    main()
