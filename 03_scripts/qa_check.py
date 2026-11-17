"""
QA 체크리스트(설계서 9절)를 최신(또는 지정한) master_DB에 대해 자동 점검한다. 기준값은 qa_thresholds.yaml.

    python 03_scripts/qa_check.py [--master 04_output/master_DB_....xlsx]
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

import common
import master_io as mio

MOBILE_RE = re.compile(r"^010-\d{4}-\d{4}$")


def pct(n: int, d: int) -> float:
    return round(100.0 * n / d, 2) if d else 100.0


def main(argv: list[str] | None = None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--master", default=None)
    args = parser.parse_args(argv)

    cfg = common.load_all_config()
    th = cfg["qa_thresholds"]
    path = Path(args.master) if args.master else mio.latest_master_path()
    records, _ = mio.read_master(path, cfg)
    df = pd.DataFrame(records)
    cat_only = mio.category_only_values(cfg)
    main_sheet = pd.read_excel(path, sheet_name=mio.MAIN_SHEET)

    mobiles = df["mobile_phone"].dropna().astype(str)
    mobiles = mobiles[~mobiles.str.startswith("+")]  # 해외번호(INTL)는 형식 기준 대상 아님
    emails = df["email_norm"].dropna().astype(str)
    potential = df[df["db_type"].isin(mio.POTENTIAL)]
    checks = [
        ("휴대폰 010-XXXX-XXXX 형식 준수율(%)", pct(mobiles.str.match(MOBILE_RE).sum(), len(mobiles)),
         th.get("mobile_phone_format_min_pct", 98), ">="),
        ("email_norm 정규식 통과율(%)", pct(emails.map(lambda e: bool(common.EMAIL_RE.match(e))).sum(), len(emails)),
         th.get("email_regex_pass_min_pct", 100), ">="),
        ("master_DB 시트에 섞인 협력사·경쟁사·기타(건)", int(main_sheet["db_type"].isin(cat_only).sum()), 0, "=="),
        ("customer_key 중복(건)", int(df["customer_key"].duplicated().sum()), 0, "=="),
        ("이메일 중복(건, 공용메일 가능)", int(emails.str.lower().duplicated().sum()),
         th.get("duplicate_email_max", 0), "<="),
        ("근거신호 없이 C급 비율(%, 잠재고객 중)", pct(potential["no_signal"].fillna(False).astype(bool).sum(), len(potential)),
         th.get("no_signal_c_max_pct", 100), "<="),
    ]
    ops = {">=": lambda a, b: a >= b, "<=": lambda a, b: a <= b, "==": lambda a, b: a == b}
    print(f"[QA] {path.name} — {len(df)}건")
    result = {}
    for label, value, target, op in checks:
        ok = ops[op](value, target)
        result[label] = {"값": value, "기준": f"{op} {target}", "판정": "PASS" if ok else "FAIL"}
        print(f"  {'PASS' if ok else 'FAIL'}  {label}: {value} (기준 {op} {target})")
    result["DB_type_분포"] = mio.db_type_counts(records)
    result["review_flag_건수"] = int(df["review_flag"].fillna(False).astype(bool).sum())
    common.write_log("qa", {"master": path.name, "결과": result})


if __name__ == "__main__":
    main()
