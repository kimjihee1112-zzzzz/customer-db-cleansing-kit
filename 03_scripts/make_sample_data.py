"""
체험·테스트용 샘플 데이터를 samples/에 만든다. 모든 회사·사람·연락처는 가상이다
(이메일 도메인은 *.example / example.com, 휴대폰은 010-0000-XXXX 대역, 이름은 자리표시용).
모든 파일에 '안내' 시트(CSV는 비고 컬럼)와 행마다 [샘플] 표시를 넣는다.

    python 03_scripts/make_sample_data.py            # samples/에 생성
    python 03_scripts/make_sample_data.py --install  # 원본(sample_고객DB.xlsx)을 00_source/에도 복사

만들어지는 파일 (원본 10명 규모 — 행마다 확인할 수 있는 기능을 하나씩 담았다):
  sample_고객DB.xlsx      원본 (시트: 고객명단 10행 / 전시회방문자 4행 / 안내)
  sample_추가분.xlsx      담당자 분류가 붙은 추가분 3행 (ingest_addition.py)
  sample_행사등록.xlsx    행사 등록 명단 4행 (apply_event.py --stage 등록)
  sample_행사참석.xlsx    행사 참석 명단 5행, 강연자 포함 (apply_event.py --stage 참석)
  sample_수신동의.csv     뉴스레터 수신동의 명단 3행 (manage_newsletter.py add)
"""
from __future__ import annotations

import argparse
import shutil

import pandas as pd

import common

SAMPLES = common.ROOT / "samples"
TAG = "[샘플]"
NOTICE = pd.DataFrame({"안내": [
    "이 파일은 고객 DB 클렌징 키트 체험용 샘플 데이터입니다.",
    "모든 회사·사람·이메일·전화번호는 가상이며 실제와 관련이 없습니다.",
    "이메일 도메인: *.example / example.com, 휴대폰: 010-0000-XXXX",
]})
A, B = "2025-05-20_eventA 참석", "2025-10-15_eventB 참석"

# 고객명단 — 비고 칸의 [ ] 안이 그 행으로 확인할 수 있는 기능
SOURCE = [
    # No, 고객분류, 산업영역, 회사명, 담당자, 직함, 부서명, 휴대폰, 이메일, 회사전화, 명함등록일, 비고, eventA, eventB
    (1, "고객사", "화학", "(주)한빛화학", "김가나", "부장", "품질관리팀", "010-0000-0001", "user01@hanbit-chem.example",
     "02-000-1001", "2025년 3월 2일", "법인표기 제거 → 한빛화학, 고객티어", None, None),
    (2, "고객사", "화학", "Hanbit Chemical Co., Ltd.", "이다라", "과장", "생산기술팀", "01000000002", "user02@hanbit-chem.example",
     None, "2025년 4월 9일", "영문 표기 → alias로 한빛화학, 하이픈 없는 휴대폰", None, None),
    (3, "고객사", "화학", "한빛화학(울산)", "박마바", "팀장", "안전환경팀", "010-0000-0003", "  USER03@Hanbit-Chem.example ",
     None, "2025년 6월 1일", "사업장 분리 → company_site=울산, 이메일 공백·대문자 정리", None, None),
    (4, "잠재고객", "바이오", "새솔바이오", "최사아", "이사", "연구소", "010-0000-0004", "user04@saesol-bio.example",
     None, "2025년 2월 14일", "Fit 고(바이오·임원) + Engagement 고(행사) → A급", "O", None),
    (5, "잠재고객", "식품", "가람식품", "정자차", "대리", "구매팀", "011-000-0005", "user05@exmaple.com",
     None, "2025년 7월 7일", "011 국번 review, 도메인 오탈자 교정", None, None),
    (6, "잠재고객", "제약", "누리제약 주식회사", "강카타", "차장", "QA팀", "010-0000-0006", "이직예정",
     None, "2025년 8월 8일", "이직예정 — 이메일 칸 메모 → 공란+review, '예정'은 휴지통 아님", None, "O"),
    (7, "잠재고객", "전자", "다온전자", "조파하", "과장", "IT팀", "010-0000-0007", "user07@daon-elec.example",
     None, "2025년 1월 5일", "2025-12 이직 — 이직 확정 → 휴지통", None, None),
    (8, "협력사", "IT서비스", "라온테크", "윤가다", "부장", "기술지원팀", None, None,
     None, "2025년 9월 9일", "완전 무연락 → 휴지통", None, None),
    (9, "협력사", "IT서비스", "소담시스템", "장나라", "팀장", "솔루션팀", "010-0000-0009", "user09@sodam-sys.example",
     None, "2025년 10월 1일", "협력사 시트로 분리", None, None),
    (10, "경쟁사", "IT서비스", "별무리솔루션", "임다마", "매니저", "영업팀", "010-0000-0010", "user10@byeolmuri.example",
     None, "2025년 11월 3일", "경쟁사 시트로 분리", "O", "O"),
]

# 전시회방문자 — 이름 칸에 직함·회사가 섞여 있는 시트(split_name: true), 시트 전체가 eventC 참가자
VISITORS = [
    ("최사아 이사 새솔바이오", "새솔바이오", None, "user04@saesol-bio.example", "최종결정자"),    # 이메일로 4번과 병합
    ("정자차 대리 구매팀", "가람식품", "01000000005", None, "구매의뢰"),                         # 휴대폰으로 병합 대상 없음(5번은 011) → 별도 + 동일인 후보
    ("한라바과장", "해담에너지", "01000000011", "user11@haedam-energy.example", "중간결정자"),     # 이름+직함 붙음 → 분리 + review
    ("김가나", "한빛화학 본사", None, "personal01@example.com", "권한없음"),                     # 이름+회사 유사 → 동일인 후보(사람 확인)
]


def with_notice(path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path) as w:
        for name, df in sheets.items():
            df.to_excel(w, index=False, sheet_name=name)
        NOTICE.to_excel(w, index=False, sheet_name="안내")  # 마지막 시트 — 스크립트는 첫 시트/매핑된 시트만 읽는다


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--install", action="store_true", help="원본을 00_source/에도 복사")
    args = parser.parse_args()
    SAMPLES.mkdir(exist_ok=True)

    src = pd.DataFrame(SOURCE, columns=["No.", "고객분류", "산업영역", "회사명", "담당자", "직함", "부서명", "휴대폰",
                                        "이메일", "회사전화", "명함등록일", "비고", A, B])
    src["비고"] = TAG + " " + src["비고"]
    vis = pd.DataFrame(VISITORS, columns=["이름", "소속", "핸드폰", "이메일", "구매결정권한"])
    vis["비고"] = TAG
    path = SAMPLES / "sample_고객DB.xlsx"
    with_notice(path, {"고객명단": src, "전시회방문자": vis})

    add = pd.DataFrame([
        ("소담시스템", "장나라", "잠재고객A", "솔루션팀", "팀장", "user09@sodam-sys.example", "010-0000-0009"),   # 기존 인물 → 분류 갱신
        ("미르소재", "서사자", "고객", "연구소", "책임연구원", "user12@mir-materials.example", "010-0000-0012"),  # 신규 고객
        ("온새미로지스", "오아차", "기타", "물류팀", "과장", "user13@onsaemi-logis.example", "010-0000-0013"),   # 신규 기타
    ], columns=["회사", "이름", "고객사 분류", "부서", "직함", "전자 메일 주소", "휴대폰"])
    add["메모"] = TAG
    with_notice(SAMPLES / "sample_추가분.xlsx", {"추가분": add})

    reg = pd.DataFrame([
        ("정자차", "가람식품", "구매팀", "대리", "user05@example.com", "010-0000-0005", "잠재고객"),       # 기존 인물
        ("김가나", "한빛화학", "품질관리팀", "부장", "user01@hanbit-chem.example", None, "고객"),            # 고객티어는 그대로
        ("대리등록자", "새솔바이오", None, None, "user04@saesol-bio.example", None, "잠재고객"),            # 남의 이메일 → 별도 인물
        ("송카파", "다온전자", "연구소", "연구원", "user14@daon-elec.example", "010-0000-0014", "잠재고객"),  # 신규
    ], columns=["이름", "회사명", "부서명", "직급", "이메일", "핸드폰", "구분"])
    reg["비고"] = TAG
    with_notice(SAMPLES / "sample_행사등록.xlsx", {"등록명단": reg})

    att = reg.copy()
    att.insert(0, "참석여부", ["참석", "참석", "불참", "참석"])
    att.loc[len(att)] = ["참석", "홍타하", "특별세션", None, "발표자", "speaker@example.com", None, "강연자", TAG]
    with_notice(SAMPLES / "sample_행사참석.xlsx", {"참석명단": att})

    pd.DataFrame([
        ("장나라", "소담시스템", "user09@sodam-sys.example", TAG),
        ("강카타", "누리제약", "user06@nuri-pharma.example", TAG),
        ("구독신청자", "가람식품", "newsletter@garam-food.example", TAG),
    ], columns=["성명", "소속", "이메일", "비고"]).to_csv(SAMPLES / "sample_수신동의.csv", index=False, encoding="utf-8-sig")

    print(f"샘플 생성: {SAMPLES} (원본 {len(src)}+{len(vis)}행, 추가분 {len(add)}, 등록 {len(reg)}, 참석 {len(att)}, 수신동의 3)")
    if args.install:
        common.SOURCE_DIR.mkdir(exist_ok=True)
        shutil.copy2(path, common.SOURCE_DIR / path.name)
        print(f"원본 배치: {common.SOURCE_DIR / path.name}")


if __name__ == "__main__":
    main()
