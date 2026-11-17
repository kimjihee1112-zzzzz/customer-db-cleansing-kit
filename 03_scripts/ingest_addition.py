"""
담당자가 직접 분류해서 넘겨준 추가분(명함첩·상담 명단 등)을 master_DB에 반영한다.

- 담당자가 이미 분류(고객/잠재고객A~C/협력사/경쟁사/기타)를 정했으므로 Fit×Engagement 자동판정을 하지 않고
  '고객사 분류' 값을 db_type_mapping.yaml의 manual_classification_map으로 바꿔 그대로 쓴다.
- master에 이미 있는 사람(email_norm → 이름+회사명): 새로 추가하지 않고 db_type만 담당자 분류로 갱신,
  빈 필드만 보완한다. 단 --keep-existing-class를 주면 기존 분류를 유지하고 빈 필드만 보완한다.
- 처음 보는 사람만 새 레코드로 추가한다.

입력 헤더는 common.HEADER_ALIASES로 자동 인식한다(회사/회사명, 이름/성명, 이메일/전자 메일 주소 ...).

    python 03_scripts/ingest_addition.py --input 00_source/20260301_추가분.xlsx
    python 03_scripts/ingest_addition.py --input 명단.csv --default-class 잠재고객C --split-name
"""
from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd

import build_master as bm
import common
import master_io as mio

FILL_FIELDS = ["title", "department", "company_name_raw", "company_name_norm", "company_site", "industry",
               "mobile_phone", "work_phone", "work_fax", "phone_type", "email", "email_norm",
               "address_raw", "card_registered_date"]


def read_table(path: Path, sheet: str | None) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    return pd.read_excel(path, sheet_name=sheet or 0, dtype=str)


def load_addition(path: Path, sheet: str | None, cfg: dict, default_class: str | None, split_name: bool) -> list[dict]:
    df = read_table(path, sheet)
    headers = common.map_headers(df.columns)
    if "name_raw" not in headers.values():
        raise SystemExit(f"이름 컬럼을 찾지 못했습니다. 헤더: {list(df.columns)}")
    class_map = cfg["db_type_mapping"].get("manual_classification_map") or {}
    batch = path.stem[:8]
    label = f"추가분_{path.stem}"

    out = []
    for i, row in df.iterrows():
        if row.isna().all():
            continue
        rec = {"source_sheet": label, "source_row_id": int(i) + 2}
        for col, std in headers.items():
            rec[std] = row[col]
        std = bm.standardize_record(rec, split_name=split_name, cfg=cfg)
        std["customer_key"] = common.generate_customer_key(f"추가분_{batch}", std["source_row_id"], bm.key_prefix(cfg))
        std["source_sheet"], std["source_row_id"] = [label], [std["source_row_id"]]

        raw_class = str(std.get("classification_raw") or default_class or "").strip()
        target = class_map.get(raw_class)
        if target is None:
            std["review_reason"].append(f"분류 미인식값 {raw_class!r} — 잠재고객C급으로 임시 분류, 사람 확인 필요")
            target = "잠재고객C급"
        std.update(db_type=target, no_signal=False, fit_score=None, engagement_score=None,
                   fit_evidence=None, engagement_evidence=None,
                   tier_source=f"manual_classification: 담당자 분류({path.name}: {raw_class or '-'})")
        std["review_flag"] = bool(std["review_reason"])
        out.append(std)
    return out


def merge_into(base: dict, add: dict, keep_class: bool) -> tuple[dict, str | None]:
    rec = dict(base)
    old = rec.get("db_type")
    changed = None
    if not keep_class and add["db_type"] != old:
        rec["db_type"] = add["db_type"]
        rec["tier_source"] = f"{add['tier_source']} (이전: {old})"
        changed = old
    for f in FILL_FIELDS:
        if rec.get(f) in (None, "") and add.get(f) not in (None, ""):
            rec[f] = add[f]
    if add.get("memo") and add["memo"] not in str(rec.get("memo") or ""):
        rec["memo"] = f"{rec['memo']}; {add['memo']}" if rec.get("memo") else add["memo"]
    rec["source_sheet"] = list(rec.get("source_sheet") or []) + add["source_sheet"]
    rec["source_row_id"] = list(rec.get("source_row_id") or []) + add["source_row_id"]
    return rec, changed


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, type=Path, help="추가분 xlsx/csv")
    parser.add_argument("--sheet", default=None, help="xlsx 시트명 (생략 시 첫 시트)")
    parser.add_argument("--baseline", default=None, help="기준 master_DB (생략 시 최신)")
    parser.add_argument("--default-class", default=None, help="분류 컬럼이 비어 있을 때 쓸 값 (예: 잠재고객C)")
    parser.add_argument("--split-name", action="store_true", help="이름 칸에 직함·회사가 섞여 있으면 분리")
    parser.add_argument("--keep-existing-class", action="store_true", help="이미 있는 사람의 분류는 바꾸지 않음")
    args = parser.parse_args()

    cfg = common.load_all_config()
    baseline_path = Path(args.baseline) if args.baseline else mio.latest_master_path()
    records, extra = mio.read_master(baseline_path, cfg)
    print(f"[기준선] {baseline_path.name} — {len(records)}건")

    additions = load_addition(args.input, args.sheet, cfg, args.default_class, args.split_name)
    print(f"[추가분] {args.input.name} — {len(additions)}건")

    index = {}
    for i, r in enumerate(records):
        index.setdefault(mio.identity_key(r), i)
    updated_log, new = [], []
    for a in additions:
        i = index.get(mio.identity_key(a))
        if i is None:
            new.append(a)
            continue
        records[i], old = merge_into(records[i], a, args.keep_existing_class)
        updated_log.append({"customer_key": records[i]["customer_key"], "name": records[i].get("name"),
                            "company": records[i].get("company_name_norm"),
                            "이전_db_type": old or records[i]["db_type"], "현재_db_type": records[i]["db_type"]})

    new, trash = mio.split_type_b_trash(new)
    out_path = mio.write_master(records + new, cfg, extra)
    mio.write_trash(trash, "addition")

    ts = common.timestamp()
    review = common.REVIEW_DIR / f"추가분_반영내역_{ts}.xlsx"
    with pd.ExcelWriter(review) as w:
        mio.to_output_df(new).to_excel(w, index=False, sheet_name="신규추가")
        pd.DataFrame(updated_log or [{}]).to_excel(w, index=False, sheet_name="기존인물_갱신")
    print(f"저장(검토용): {review}")

    common.write_log("addition", {
        "입력": args.input.name, "기준선": baseline_path.name, "기준선_건수": len(records),
        "추가분_건수": len(additions), "기존인물_갱신": len(updated_log), "신규": len(new),
        "휴지통": len(trash), "최종_건수": len(records) + len(new), "산출파일": out_path.name,
        "신규_DB_type_분포": mio.db_type_counts(new),
    })


if __name__ == "__main__":
    main()
