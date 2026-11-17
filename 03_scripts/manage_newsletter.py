"""
뉴스레터 수신 DB 관리 — master_DB와 분리해 08_newsletter/에서 따로 관리한다(설계서 5절 Type C).

  init   : 처음 한 번, 고객_협력사_DB(또는 아무 명단)로 시작
  add    : 수신동의 명단 추가 (이메일 기준 중복 제외, 수신거부 이력자는 다시 넣지 않음)
  remove : 수신거부 처리 (DB에서 빼고 수신거부 목록에 누적 → 이후 add·이메일 발송 DB에서 자동 차단)

폴더 구성 (갱신할 때마다 xlsx·csv를 같이 새로 만든다):
  08_newsletter/뉴스레터_DB_<timestamp>.xlsx / .csv   ← 최신본 한 쌍만 최상위
  08_newsletter/history/                              ← 이전 버전
  08_newsletter/뉴스레터_수신거부.csv                  ← 누적 수신거부 목록
  08_newsletter/뉴스레터_변경이력.csv                  ← 추가/삭제 로그

    python 03_scripts/manage_newsletter.py init --seed 04_output/고객_협력사_DB_....xlsx
    python 03_scripts/manage_newsletter.py add --file 수신동의.xlsx --source "eventD 수신동의"
    python 03_scripts/manage_newsletter.py remove --email someone@example.com --reason "메일 회신으로 수신거부"
"""
from __future__ import annotations

import argparse
import shutil
from datetime import date
from pathlib import Path

import pandas as pd

import common

D = common.NEWSLETTER_DIR
DB_COLUMNS = ["분류", "회사명", "사업장", "업종", "이름", "부서명", "직함", "이메일주소", "핸드폰번호",
              "회사전화", "팩스", "주소", "추가일", "추가경로", "customer_key"]
OPTOUT_COLUMNS = ["이메일주소", "이름", "회사명", "수신거부일", "사유"]
LOG_COLUMNS = ["일시", "작업", "이메일주소", "이름", "회사명", "내용"]
OPTOUT_PATH = D / "뉴스레터_수신거부.csv"
LOG_PATH = D / "뉴스레터_변경이력.csv"
ALIASES = {
    "이메일주소": ["이메일주소", "이메일", "email", "e-mail", "메일", "메일주소", "전자 메일 주소"],
    "이름": ["이름", "성명", "name"],
    "회사명": ["회사명", "회사", "소속", "기관명", "company"],
    "부서명": ["부서명", "부서", "department"],
    "직함": ["직함", "직급", "직책", "title"],
    "핸드폰번호": ["핸드폰번호", "핸드폰", "휴대폰", "휴대폰번호", "휴대전화", "연락처", "mobile"],
    "사업장": ["사업장"], "분류": ["분류"],
}


def key(s: pd.Series) -> pd.Series:
    return s.fillna("").astype(str).str.strip().str.lower()


def read_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    xl = pd.ExcelFile(path)
    return pd.read_excel(xl, sheet_name="전체" if "전체" in xl.sheet_names else 0, dtype=str)


def standardize(df: pd.DataFrame) -> pd.DataFrame:
    df = df.rename(columns=common.map_headers(df.columns, ALIASES))
    if "이메일주소" not in df.columns:
        raise SystemExit(f"이메일 컬럼을 찾지 못했습니다. 헤더: {list(df.columns)}")
    return df


def latest_db() -> Path | None:
    return common.latest_file(D, "뉴스레터_DB_*.xlsx")


def load_db() -> pd.DataFrame:
    path = latest_db()
    if path is None:
        raise SystemExit("08_newsletter/에 뉴스레터 DB가 없습니다 — init을 먼저 실행하세요")
    print(f"[현재 DB] {path.name}")
    return pd.read_excel(path, sheet_name="뉴스레터_DB", dtype=str)


def load_optout() -> pd.DataFrame:
    return pd.read_csv(OPTOUT_PATH, dtype=str, encoding="utf-8-sig") if OPTOUT_PATH.exists() else pd.DataFrame(columns=OPTOUT_COLUMNS)


def append_log(rows: list[dict]) -> None:
    if rows:
        pd.DataFrame(rows, columns=LOG_COLUMNS).to_csv(LOG_PATH, index=False, encoding="utf-8-sig", mode="a",
                                                       header=not LOG_PATH.exists())


def save(db: pd.DataFrame, optout: pd.DataFrame) -> None:
    (D / "history").mkdir(parents=True, exist_ok=True)
    previous = list(D.glob("뉴스레터_DB_*.xlsx")) + list(D.glob("뉴스레터_DB_*.csv"))
    db = db.reindex(columns=DB_COLUMNS).sort_values(["분류", "회사명", "이름"], kind="stable", na_position="last")
    optout = optout.reindex(columns=OPTOUT_COLUMNS)
    path = common.new_output_path("뉴스레터_DB", directory=D)
    with pd.ExcelWriter(path) as w:
        db.to_excel(w, index=False, sheet_name="뉴스레터_DB")
        optout.to_excel(w, index=False, sheet_name="수신거부")
    db.to_csv(path.with_suffix(".csv"), index=False, encoding="utf-8-sig")
    optout.to_csv(OPTOUT_PATH, index=False, encoding="utf-8-sig")
    for p in previous:
        shutil.move(str(p), str(D / "history" / p.name))
    print(f"저장: {path.name} / .csv ({len(db)}건)")


def cmd_init(seed: Path) -> None:
    if latest_db() is not None:
        raise SystemExit("이미 뉴스레터 DB가 있습니다 — init은 처음 한 번만 실행합니다")
    db = standardize(read_table(seed))
    db = db[key(db["이메일주소"]) != ""]
    db = db[~key(db["이메일주소"]).duplicated()]
    db["추가일"] = date.today().isoformat()
    db["추가경로"] = f"초기 구축({seed.stem})"
    save(db, load_optout())
    append_log([{"일시": common.timestamp(), "작업": "초기구축", "내용": f"{seed.name}에서 {len(db)}건"}])


def cmd_add(file: Path, source: str) -> None:
    db, optout = load_db(), load_optout()
    rules = common.load_yaml("email_correction_rules.yaml")
    new = standardize(read_table(file))
    new["이메일주소"] = [common.normalize_email(v if pd.notna(v) else None, rules)[0] for v in new["이메일주소"]]
    if "핸드폰번호" in new.columns:
        new["핸드폰번호"] = [common.normalize_phone(v if pd.notna(v) else None)[0] or v for v in new["핸드폰번호"]]
    invalid = int(new["이메일주소"].isna().sum())
    new = new[new["이메일주소"].notna()]
    new = new[~key(new["이메일주소"]).duplicated()]

    k = key(new["이메일주소"])
    dup = k.isin(set(key(db["이메일주소"])))
    blocked = k.isin(set(key(optout["이메일주소"]))) & ~dup
    added = new[~dup & ~blocked].copy()
    added["분류"] = added["분류"].fillna("신규") if "분류" in added.columns else "신규"
    added["추가일"] = date.today().isoformat()
    added["추가경로"] = source or file.stem
    print(f"명단 {len(new) + invalid}건: 추가 {len(added)}, 이미 있음 {int(dup.sum())}, "
          f"수신거부 이력 {int(blocked.sum())}, 이메일 오류 {invalid}")
    for e in new[blocked]["이메일주소"]:
        print(f"  - 수신거부 이력으로 제외: {e} (다시 받으려면 수신거부 목록에서 먼저 지워야 함)")
    if added.empty:
        print("추가할 건이 없어 파일을 새로 만들지 않았습니다.")
        return
    save(pd.concat([db, added], ignore_index=True), optout)
    append_log([{"일시": common.timestamp(), "작업": "추가", "이메일주소": r["이메일주소"], "이름": r.get("이름"),
                 "회사명": r.get("회사명"), "내용": r["추가경로"]} for _, r in added.iterrows()])


def cmd_remove(emails: list[str], file: Path | None, reason: str) -> None:
    db, optout = load_db(), load_optout()
    if file:
        emails = emails + standardize(read_table(file))["이메일주소"].dropna().tolist()
    targets = {e.strip().lower() for e in emails if e and e.strip()}
    hit = key(db["이메일주소"]).isin(targets)
    removed = db[hit]
    info = {e: r for e, (_, r) in zip(key(removed["이메일주소"]), removed.iterrows())}
    print(f"수신거부 {len(targets)}건: DB에서 삭제 {len(removed)}, DB에 없음 {len(targets) - len(info)}")

    known = set(key(optout["이메일주소"]))
    today = date.today().isoformat()
    rows = [{"이메일주소": e, "이름": info[e]["이름"] if e in info else None,
             "회사명": info[e]["회사명"] if e in info else None, "수신거부일": today, "사유": reason}
            for e in sorted(targets) if e not in known]
    optout = pd.concat([optout, pd.DataFrame(rows, columns=OPTOUT_COLUMNS)], ignore_index=True)
    save(db[~hit], optout)
    append_log([{"일시": common.timestamp(), "작업": "수신거부삭제", "이메일주소": e,
                 "이름": info[e]["이름"] if e in info else None, "회사명": info[e]["회사명"] if e in info else None,
                 "내용": reason if e in info else f"{reason} (DB에 없음)"} for e in sorted(targets)])


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("init")
    p.add_argument("--seed", type=Path, required=True)
    p = sub.add_parser("add")
    p.add_argument("--file", type=Path, required=True)
    p.add_argument("--source", default="")
    p = sub.add_parser("remove")
    p.add_argument("--email", nargs="+", default=[])
    p.add_argument("--file", type=Path, default=None)
    p.add_argument("--reason", default="수신거부")
    args = parser.parse_args()

    D.mkdir(parents=True, exist_ok=True)
    if args.cmd == "init":
        cmd_init(args.seed)
    elif args.cmd == "add":
        cmd_add(args.file, args.source)
    else:
        if not args.email and not args.file:
            parser.error("remove에는 --email 또는 --file이 필요합니다")
        cmd_remove(args.email, args.file, args.reason)


if __name__ == "__main__":
    main()
