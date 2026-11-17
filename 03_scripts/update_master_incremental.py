"""
정기 갱신(증분) — 설계서 8-A.

새 원본을 "가장 최신 master_DB 산출물"과 비교해, master에 없는 사람만 새로 등급 판정해서 얹는다.
기존 master 레코드는 재계산하지 않고 그대로 보존한다(그 사이 쌓인 수동 보정·행사 이력·추가분 유지).
원본 스냅샷끼리(지난 원본 vs 새 원본) 비교하지 않는다.

    python 03_scripts/update_master_incremental.py [--baseline 04_output/master_DB_....xlsx]

전제: 00_source/에 새 원본 하나만 있어야 한다(이전 원본은 01_backup/으로 이동).
"""
from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd

import build_master as bm
import common
import master_io as mio


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--baseline", default=None, help="기준 master_DB (생략 시 04_output/ 최신)")
    args = parser.parse_args()

    cfg = common.load_all_config()
    baseline_path = Path(args.baseline) if args.baseline else mio.latest_master_path()
    baseline, extra_sheets = mio.read_master(baseline_path, cfg)
    print(f"[기준선] {baseline_path.name} — {len(baseline)}건")

    src = common.resolve_source_file(cfg)
    if src is None:
        raise SystemExit("00_source/에서 새 원본을 찾지 못했습니다")
    print(f"[새 원본] {src.name}")

    candidates, _ = bm.build_records(cfg, src)
    candidates, _ = bm.split_manual_trash(candidates, cfg)
    candidates, _ = bm.split_job_change_trash(candidates, cfg)

    known = {mio.identity_key(r) for r in baseline}
    new = [r for r in candidates if mio.identity_key(r) not in known]
    print(f"[비교] 새 원본 후보 {len(candidates)}건 중 master에 없는 신규 {len(new)}건")

    # 새 원본의 행 번호가 기준선의 다른 사람과 같은 키를 만들 수 있으므로, 원본 파일명 앞 8자리(날짜)를
    # 배치 구분자로 붙여 재채번하고 충돌을 검사한다
    batch = src.stem[:8]
    existing_keys = {r.get("customer_key") for r in baseline}
    for r in new:
        r["customer_key"] = common.generate_customer_key(f"{r['source_sheet'][0]}_{batch}", r["source_row_id"][0], bm.key_prefix(cfg))
    collided = [r["customer_key"] for r in new if r["customer_key"] in existing_keys]
    if collided:
        raise SystemExit(f"신규 customer_key가 기준선과 충돌합니다: {collided} — 같은 원본을 두 번 반영했는지 확인하세요")

    new, trash = mio.split_type_b_trash(new)
    out_path = mio.write_master(baseline + new, cfg, extra_sheets)
    mio.write_trash(trash, "incremental")

    if new:
        p = common.REVIEW_DIR / f"증분_신규레코드_{common.timestamp()}.xlsx"
        mio.to_output_df(new).to_excel(p, index=False)
        print(f"저장(검토용 — 이번에 추가된 레코드): {p}")

    common.write_log("incremental_update", {
        "기준선": baseline_path.name, "새원본": src.name, "기준선_건수": len(baseline),
        "신규_건수": len(new), "휴지통_건수": len(trash), "최종_건수": len(baseline) + len(new),
        "신규_DB_type_분포": mio.db_type_counts(new), "산출파일": out_path.name,
    })


if __name__ == "__main__":
    main()
