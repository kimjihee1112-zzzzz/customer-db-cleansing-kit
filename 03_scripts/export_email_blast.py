"""
이메일 발송용 DB 추출 (최신 master_DB 기준, master는 변경하지 않음).

기본: master_DB 시트(고객티어 + 잠재고객 A~C급) + 협력사 시트. 경쟁사·기타는 항상 제외.
이메일이 있는 레코드만, 이메일 중복 제거 후 회사명/사업장/이메일/핸드폰/이름/부서/직함으로 정리한다.
뉴스레터 수신거부 목록(08_newsletter/뉴스레터_수신거부.csv)에 있는 주소는 항상 뺀다.

    python 03_scripts/export_email_blast.py
    python 03_scripts/export_email_blast.py --exclude-partners --exclude-customers --exclude-db-types 잠재고객C급
    python 03_scripts/export_email_blast.py --exclude-list --with-group
"""
from __future__ import annotations

import argparse

import pandas as pd

import common
import master_io as mio

COLUMNS = {"company_name_norm": "회사명", "company_site": "사업장", "email_norm": "이메일주소",
           "mobile_phone": "핸드폰번호", "name": "이름", "department": "부서명", "title": "직함"}
GROUP_LABELS = {"고객티어": "고객사"}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--exclude-partners", action="store_true", help="협력사도 제외")
    parser.add_argument("--exclude-customers", action="store_true", help="고객티어 제외(잠재고객만)")
    parser.add_argument("--exclude-db-types", nargs="+", default=[], help="추가로 제외할 db_type (예: 잠재고객C급)")
    parser.add_argument("--exclude-list", action="store_true", help="email_blast_exclusions.yaml의 주소 제외(예: 이미 등록한 사람)")
    parser.add_argument("--with-group", action="store_true", help="발송 툴 그룹/태그용 '구분' 컬럼 추가")
    args = parser.parse_args()

    latest = mio.latest_master_path()
    print(f"[기준] {latest.name}")
    df = pd.read_excel(latest, sheet_name=mio.MAIN_SHEET)
    if not args.exclude_partners:
        df = pd.concat([df, pd.read_excel(latest, sheet_name="협력사")], ignore_index=True)

    drop_types = set(args.exclude_db_types) | ({"고객티어"} if args.exclude_customers else set())
    df = df[~df["db_type"].isin(drop_types)]
    df = df[df["email_norm"].notna() & (df["email_norm"].astype(str).str.strip() != "")]
    key = df["email_norm"].astype(str).str.strip().str.lower()
    df = df[~key.duplicated(keep="first")]
    print(f"이메일 보유·중복 제거 후 {len(df)}건")

    blocked = set()
    optout = common.NEWSLETTER_DIR / "뉴스레터_수신거부.csv"
    if optout.exists():
        blocked |= set(pd.read_csv(optout, dtype=str, encoding="utf-8-sig")["이메일주소"].dropna().str.strip().str.lower())
    if args.exclude_list:
        blocked |= {str(e).strip().lower() for e in (common.load_yaml("email_blast_exclusions.yaml").get("emails") or [])}
    hit = df["email_norm"].astype(str).str.strip().str.lower().isin(blocked)
    df = df[~hit]
    print(f"수신거부/제외목록 {int(hit.sum())}건 제외 → {len(df)}건")

    out = df.reindex(columns=list(COLUMNS)).rename(columns=COLUMNS)
    if args.with_group:
        out["구분"] = df["db_type"].replace(GROUP_LABELS).values

    name = "email_blast_DB"
    name += "_협력사제외" if args.exclude_partners else ""
    name += "_고객제외" if args.exclude_customers else ""
    name += "".join(f"_{t.replace('잠재고객', '')}제외" for t in args.exclude_db_types)
    name += "_제외목록반영" if args.exclude_list else ""
    name += "_구분포함" if args.with_group else ""
    path = common.new_output_path(name)
    out.to_excel(path, index=False, sheet_name="발송DB")
    out.to_csv(path.with_suffix(".csv"), index=False, encoding="utf-8-sig")
    print(f"저장: {path} / .csv ({len(out)}건)")


if __name__ == "__main__":
    main()
