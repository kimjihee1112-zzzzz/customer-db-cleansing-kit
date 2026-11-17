"""
파이프라인 진입점 (설계서 8절).

    python 03_scripts/run_pipeline.py --stage config-check   # 설정 로드 + 원본 배치 확인
    python 03_scripts/run_pipeline.py --stage backup         # 00_source 원본을 01_backup/<timestamp>/로 복사
    python 03_scripts/run_pipeline.py --stage all            # 백업 → build_master → QA
"""
from __future__ import annotations

import argparse
import shutil
import sys

import build_master
import common
import qa_check


def backup() -> None:
    src = common.resolve_source_file()
    if src is None:
        sys.exit("00_source/에서 원본을 찾지 못했습니다")
    dest = common.BACKUP_DIR / common.timestamp()
    dest.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dest / src.name)
    print(f"백업: {src.name} -> {dest / src.name}")


def config_check() -> None:
    cfg = common.load_all_config()
    print("설정파일 로드 성공:")
    for k, v in cfg.items():
        print(f"  - {common.CONFIG_FILES[k]}: status={v.get('status', '-')}")
    src = common.resolve_source_file(cfg)
    print(f"원본: {src.name if src else '(없음 — 00_source/에 원본 xlsx를 넣으세요)'}")
    if src:
        import pandas as pd
        xl = pd.ExcelFile(src)
        for sheet, scfg in cfg["column_mapping"]["source"]["sheets"].items():
            if sheet not in xl.sheet_names:
                print(f"  ✗ 시트 '{sheet}'가 원본에 없습니다 (원본 시트: {xl.sheet_names})")
                continue
            headers = set(pd.read_excel(xl, sheet_name=sheet, header=scfg.get("header_row", 1) - 1, nrows=0).columns)
            missing = [h for h in scfg["columns"].values() if h not in headers]
            print(f"  {'✓' if not missing else '✗'} 시트 '{sheet}' 헤더 {len(scfg['columns']) - len(missing)}/{len(scfg['columns'])} 일치"
                  + (f" — 없는 헤더: {missing}" if missing else ""))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--stage", choices=["config-check", "backup", "all"], default="config-check")
    args = parser.parse_args()
    if args.stage == "config-check":
        config_check()
    elif args.stage == "backup":
        backup()
    else:
        backup()
        sys.argv = [sys.argv[0], "--force"]
        build_master.main()
        qa_check.main([])


if __name__ == "__main__":
    main()
