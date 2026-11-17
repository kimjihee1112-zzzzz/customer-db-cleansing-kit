"""
최신 master_DB에 사람이 승인한 설정 변경만 다시 적용한다 — 전체 재생성 없이.

적용 대상:
  - company_alias_map.yaml (approved_aliases + site_splits) → 모든 레코드의 company_name_norm/company_site 재계산
  - contact_corrections.yaml (corrections / bounced)       → customer_key 단위 연락처 정정·반송 처리
  - manual_grade_overrides.yaml (promotions / company_promotions / manual_trash) → 개별 등급 조정·폐기

추가분·행사 반영으로 master가 원본만으로는 재생성할 수 없게 된 뒤에도 쓸 수 있도록, 기준선 산출물
위에 덧씌우는 방식이다. 변경 내역은 05_review/에 필드 단위로 남는다.

    python 03_scripts/apply_master_cleanup.py [--baseline 04_output/master_DB_....xlsx]
"""
from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd

import build_master as bm
import common
import master_io as mio

TRACKED = ("name", "title", "company_name_norm", "company_site", "email_norm", "mobile_phone", "db_type")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--baseline", default=None, help="기준 master_DB (생략 시 최신)")
    args = parser.parse_args()

    cfg = common.load_all_config()
    baseline_path = Path(args.baseline) if args.baseline else mio.latest_master_path()
    records, extra = mio.read_master(baseline_path, cfg)
    print(f"[기준선] {baseline_path.name} — {len(records)}건")
    before = {r["customer_key"]: {f: r.get(f) for f in TRACKED} for r in records}

    for r in records:
        r["company_name_norm"], r["company_site"] = bm.company_norm_and_site(r.get("company_name_raw"), cfg["company_alias"])
    bm.apply_contact_corrections(records, cfg)
    bm.apply_bounced_emails(records, cfg)
    bm.apply_manual_grade_overrides(records, cfg)
    records, trash = bm.split_manual_trash(records, cfg)

    changes = []
    for r in records:
        for f, old in before[r["customer_key"]].items():
            new = r.get(f)
            if (old or None) != (new or None):
                changes.append({"customer_key": r["customer_key"], "name": r.get("name"), "field": f, "before": old, "after": new})
    print(f"[변경] {len({c['customer_key'] for c in changes})}명 / {len(changes)}개 필드, 수동 폐기 {len(trash)}건")

    out_path = mio.write_master(records, cfg, extra)
    mio.write_trash(trash, "cleanup")
    review = common.REVIEW_DIR / f"정리_변경내역_{common.timestamp()}.xlsx"
    pd.DataFrame(changes or [{}]).to_excel(review, index=False)
    print(f"저장(검토용): {review}")

    common.write_log("cleanup", {"기준선": baseline_path.name, "건수": len(records),
                                 "변경_인원": len({c["customer_key"] for c in changes}), "변경_필드": len(changes),
                                 "수동폐기": len(trash), "산출파일": out_path.name})


if __name__ == "__main__":
    main()
