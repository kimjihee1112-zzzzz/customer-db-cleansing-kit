"""
고객(고객티어) + 협력사 DB를 별도 파일로 추출한다 (최신 master_DB 기준, master는 변경하지 않음).
이메일이 없는 사람도 모두 포함하고, 연락처·주소·행사 이력까지 보존한다. 뉴스레터 DB의 시작점으로도 쓴다.

산출: 04_output/고객_협력사_DB_<timestamp>.xlsx (시트: 전체 / 고객 / 협력사) + .csv(전체)

    python 03_scripts/export_customer_partner_db.py
"""
from __future__ import annotations

import pandas as pd

import common
import master_io as mio

COLUMNS = {"분류": "분류", "company_name_norm": "회사명", "company_site": "사업장", "industry": "업종",
           "name": "이름", "department": "부서명", "title": "직함", "email_norm": "이메일주소",
           "mobile_phone": "핸드폰번호", "work_phone": "회사전화", "work_fax": "팩스", "address_raw": "주소",
           "card_registered_date": "명함등록일", "memo": "메모", "customer_key": "customer_key"}
SHEETS = {"고객티어": "고객", "협력사": "협력사"}


def main():
    latest = mio.latest_master_path()
    print(f"[기준] {latest.name}")
    parts = []
    for sheet, label in SHEETS.items():
        part = pd.read_excel(latest, sheet_name=sheet)
        part.insert(0, "분류", label)
        parts.append(part)
        print(f"  {sheet}: {len(part)}건")
    df = pd.concat(parts, ignore_index=True).sort_values(["분류", "company_name_norm", "name"], kind="stable")
    event_cols = [c for c in df.columns if c.startswith(mio.EVENT_PREFIX) and df[c].notna().any()]
    out = df.reindex(columns=list(COLUMNS) + event_cols).rename(columns=COLUMNS)

    path = common.new_output_path("고객_협력사_DB")
    with pd.ExcelWriter(path) as w:
        out.to_excel(w, index=False, sheet_name="전체")
        for label in SHEETS.values():
            out[out["분류"] == label].to_excel(w, index=False, sheet_name=label)
    out.to_csv(path.with_suffix(".csv"), index=False, encoding="utf-8-sig")
    print(f"저장: {path} / .csv ({len(out)}건)")


if __name__ == "__main__":
    main()
