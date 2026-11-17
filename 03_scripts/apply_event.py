"""
행사(세미나·전시회·웨비나 등) 등록자/참석자 명단을 master_DB에 반영한다.

처리:
  1. 동일인 매칭: 이메일 → 휴대폰 → 이름+회사명. 이메일/휴대폰이 같아도 이름이 다르면 다른 사람으로 본다
     (동료 이메일로 대리 등록한 경우 등). event_rules.yaml의 manual_matches로 사람이 직접 연결할 수도 있다.
  2. 매칭된 레코드(없으면 신규 추가)에 이벤트 컬럼 event_<행사>_<단계> 값을 채운다.
     행사명 규칙: "YYYY-MM-DD_행사명" 또는 "YYYY-MM-DD_행사명_세부" (컬럼이 날짜순으로 정렬됨)
  3. 분류는 기존 master 기준을 유지한다 — 고객티어/협력사/경쟁사/기타는 바꾸지 않고, 명단의 '구분' 값은
     분류에 쓰지 않는다. 잠재고객만 event_rules.yaml의 단계별 승급표대로 한 단계 올린다.
  4. 신규 등록자는 기존 파이프라인 판정(grade.determine_db_type)을 따르되, 잠재고객이면 C급에서 출발해
     같은 승급표를 적용한다. 같은 회사에 고객티어 담당자가 있으면 고객티어를 따른다(옵션).
  5. --exclude-groups로 지정한 구분(예: 강연자, 스태프)은 master에 반영하지 않고 검토 파일에만 남긴다.

입력 명단 헤더는 자동 인식(이름/성명, 회사명/소속, 이메일, 핸드폰/휴대폰, 참석여부, 구분 ...).

    python 03_scripts/apply_event.py --input 등록명단.xlsx --event 2026-03-12_eventD --stage 등록
    python 03_scripts/apply_event.py --input 참석명단.xlsx --event 2026-03-12_eventD --stage 참석 --exclude-groups 강연자
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

import build_master as bm
import common
import grade
import master_io as mio


def _name(v) -> str:
    return re.sub(r"\s+", "", str(v or "")).lower()


def _digits(v) -> str:
    return re.sub(r"\D", "", str(v or ""))


def load_list(path: Path, cfg: dict) -> pd.DataFrame:
    raw = pd.read_csv(path, dtype=str, encoding="utf-8-sig") if path.suffix.lower() == ".csv" else pd.read_excel(path, dtype=str)
    headers = common.map_headers(raw.columns)
    df = raw.rename(columns=headers)
    for col in ("name_raw", "company_name_raw", "email_raw", "mobile_phone_raw", "department_raw", "title_raw",
                "classification_raw", "attendance_raw", "memo_raw"):
        if col not in df.columns:
            df[col] = None
    if df["name_raw"].isna().all():
        raise SystemExit(f"이름 컬럼을 찾지 못했습니다. 헤더: {list(raw.columns)}")
    df["row_no"] = range(2, len(df) + 2)  # 엑셀 행 번호(헤더=1행)
    df["email_norm"] = [common.normalize_email(v if isinstance(v, str) else None, cfg["email_correction"])[0] for v in df["email_raw"]]
    df["mobile"] = [common.normalize_phone(v if isinstance(v, str) else None)[0] for v in df["mobile_phone_raw"]]
    return df[df["name_raw"].notna()]


def find_match(row: pd.Series, records: list[dict], cfg: dict) -> tuple[dict | None, str | None, str | None]:
    """반환: (매칭 레코드, 매칭 기준, 이름이 달라 기각한 사유)"""
    rejected = None
    tests = []
    if row["email_norm"]:
        tests.append(("email", lambda r: str(r.get("email_norm") or "").lower() == row["email_norm"]))
    phone = _digits(row["mobile"])
    if len(phone) >= 10:
        tests.append(("phone", lambda r: _digits(r.get("mobile_phone")) == phone))
    for how, test in tests:
        hits = [r for r in records if test(r)]
        same = [r for r in hits if _name(r.get("name")) == _name(row["name_raw"])]
        if same:
            return same[0], how, None
        if hits and rejected is None:
            rejected = f"{how} 일치하나 이름 다름(DB: {hits[0].get('name')}, {hits[0].get('customer_key')})"
    company, _ = bm.company_norm_and_site(row["company_name_raw"], cfg["company_alias"])
    hits = [r for r in records if _name(r.get("name")) == _name(row["name_raw"]) and r.get("company_name_norm") == company]
    if hits:
        return hits[0], "name+company", None
    return None, None, rejected


def new_record(row: pd.Series, event: str, cfg: dict, rejected: str | None) -> dict:
    sheet = f"행사_{event}"
    rec = {"source_sheet": sheet, "source_row_id": int(row["row_no"]),
           "name_raw": row["name_raw"], "company_name_raw": row["company_name_raw"],
           "department_raw": row["department_raw"], "title_raw": row["title_raw"],
           "email_raw": None if (rejected or "").startswith("email") else row["email_raw"],  # 남의 이메일로 등록한 경우 저장 안 함
           "mobile_phone_raw": None if (rejected or "").startswith("phone") else row["mobile_phone_raw"]}
    std = bm.standardize_record(rec, split_name=False, cfg=cfg)
    std["customer_key"] = common.generate_customer_key(sheet, int(row["row_no"]), bm.key_prefix(cfg))
    std["source_sheet"], std["source_row_id"] = [sheet], [int(row["row_no"])]
    if isinstance(row["memo_raw"], str):
        std["memo"] = f"{event} 명단 비고: {row['memo_raw']}"
    std.update(grade.determine_db_type(std, cfg["fit_engagement"], cfg["db_type_mapping"]))
    if std["db_type"] in mio.POTENTIAL:
        std["db_type"] = "잠재고객C급"  # 출발점 — 아래에서 단계별 승급표 적용
    std["review_reason"].append(f"{event} 명단 신규 — 분류·연락처 확인 필요")
    if rejected:
        std["review_reason"].append(f"{rejected} — 별도 인물로 추가")
    std["review_flag"] = True
    return std


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, type=Path, help="등록/참석 명단 xlsx·csv")
    parser.add_argument("--event", required=True, help="행사명 (예: 2026-03-12_eventD)")
    parser.add_argument("--stage", required=True, help="event_rules.yaml stages의 키 (기본: 등록 / 참석)")
    parser.add_argument("--exclude-groups", nargs="*", default=[], help="반영하지 않을 '구분' 값 (예: 강연자 스태프)")
    parser.add_argument("--baseline", default=None, help="기준 master_DB (생략 시 최신)")
    args = parser.parse_args()

    cfg = common.load_all_config()
    rules = cfg["event_rules"]
    stage = (rules.get("stages") or {}).get(args.stage)
    if stage is None:
        raise SystemExit(f"event_rules.yaml에 stage '{args.stage}'가 없습니다: {list(rules.get('stages', {}))}")
    upgrade = stage.get("upgrade") or {}
    event_col = f"{mio.EVENT_PREFIX}{args.event}_{args.stage}"

    lst = load_list(args.input, cfg)
    excluded = lst[lst["classification_raw"].fillna("").str.strip().isin(args.exclude_groups)]
    targets = lst.drop(excluded.index)
    attend_values = set(rules.get("attended_values") or ["참석", "O", "Y"])
    if stage.get("require_attendance_flag") and targets["attendance_raw"].notna().any():
        targets = targets[targets["attendance_raw"].fillna("").str.strip().isin(attend_values)]

    baseline_path = Path(args.baseline) if args.baseline else mio.latest_master_path()
    records, extra = mio.read_master(baseline_path, cfg)
    print(f"[입력] {args.input.name} — 명단 {len(lst)}명, 반영 대상 {len(targets)}명, 제외 구분 {len(excluded)}명")
    print(f"[기준선] {baseline_path.name} — {len(records)}건 → 컬럼 {event_col}")

    manual = {(m["name"], m.get("company")): m["customer_key"] for m in (rules.get("manual_matches") or [])}
    by_key = {r["customer_key"]: r for r in records}
    matched_log, grade_log, new = [], [], []
    for _, row in targets.iterrows():
        key = manual.get((row["name_raw"], row["company_name_raw"]))
        if key and key in by_key:
            rec, how, rejected = by_key[key], "manual", None
        else:
            rec, how, rejected = find_match(row, records + new, cfg)
        if rec is None:
            rec = new_record(row, args.event, cfg, rejected)
            if rules.get("inherit_customer_tier_from_company") and rec["db_type"] in mio.POTENTIAL:
                peers = [r["customer_key"] for r in records
                         if r.get("company_name_norm") == rec.get("company_name_norm") and r.get("db_type") == "고객티어"]
                if peers:
                    rec["db_type"] = "고객티어"
                    rec["tier_source"] = f"같은 회사 기존 고객티어 담당자 기준({len(peers)}명, 예: {peers[0]})"
            new.append(rec)
            how = "신규추가"
        rec[event_col] = stage.get("value", args.stage)

        before = rec.get("db_type")
        if before in upgrade:
            rec["db_type"] = upgrade[before]
            rec["engagement_score"] = "고"
            ev = f"{args.event}_{args.stage}"
            rec["engagement_evidence"] = ",".join(x for x in [rec.get("engagement_evidence"), ev] if x)
            rec["no_signal"] = False
            rec["review_reason"] = list(rec.get("review_reason") or []) + [f"{ev} → {before}에서 {rec['db_type']}으로 승급"]
            grade_log.append({"customer_key": rec["customer_key"], "name": rec.get("name"),
                              "company": rec.get("company_name_norm"), "이전": before, "이후": rec["db_type"]})
        matched_log.append({"엑셀행": row["row_no"], "명단_이름": row["name_raw"], "명단_회사": row["company_name_raw"],
                            "매칭기준": how, "customer_key": rec["customer_key"], "DB_이름": rec.get("name"),
                            "DB_회사": rec.get("company_name_norm"), "db_type": rec.get("db_type")})

    for r in new:
        if not r.get("email_norm") and not r.get("mobile_phone") and not r.get("work_phone"):
            # 연락처가 없어도 행사 이력 보존을 위해 휴지통 대신 master에 남기고 review만 건다
            r["review_reason"].append("연락처 없음 — 행사 이력 보존을 위해 유지")
    out_path = mio.write_master(records + new, cfg, extra)

    ts = common.timestamp()
    review = common.REVIEW_DIR / f"행사반영_{args.event}_{args.stage}_{ts}.xlsx"
    with pd.ExcelWriter(review) as w:
        pd.DataFrame(matched_log or [{}]).to_excel(w, index=False, sheet_name="매칭결과")
        pd.DataFrame(grade_log or [{}]).to_excel(w, index=False, sheet_name="등급조정")
        mio.to_output_df(new).to_excel(w, index=False, sheet_name="신규추가")
        excluded[["row_no", "name_raw", "company_name_raw", "classification_raw", "email_norm", "mobile"]].to_excel(
            w, index=False, sheet_name="제외(구분)")
    print(f"저장(검토용): {review}")

    common.write_log("event", {
        "행사": args.event, "단계": args.stage, "이벤트컬럼": event_col, "입력": args.input.name,
        "기준선": baseline_path.name, "반영대상": len(targets), "제외": len(excluded),
        "매칭기준별": pd.Series([m["매칭기준"] for m in matched_log], dtype=object).value_counts().to_dict(),
        "승급": pd.Series([f"{g['이전']}->{g['이후']}" for g in grade_log], dtype=object).value_counts().to_dict(),
        "신규추가": len(new), "최종_건수": len(records) + len(new), "산출파일": out_path.name,
    })


if __name__ == "__main__":
    main()
