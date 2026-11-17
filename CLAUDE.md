# 고객 DB 클렌징 키트 — 에이전트 운영 규칙

이 폴더는 고객 명단을 정제·등급화하고 계속 관리하는 파이프라인이다. 설계: `docs/설계서.md`, 사용법: `docs/사용자_매뉴얼.md`, 행사명: `docs/행사명_설정_가이드.md`.

## 폴더

| 폴더 | 용도 |
|---|---|
| `00_source/` | 원본·추가분·행사 명단 입력 (원본 xlsx는 하나만) |
| `01_backup/` | 원본 백업 |
| `02_config/` | 모든 규칙(YAML) — 사람 승인 기록 |
| `03_scripts/` | 파이프라인 코드 |
| `04_output/` | `master_DB_<timestamp>.xlsx` 등 산출물 (최신 파일 = 기준선) |
| `05_review/` | 사람 확인용 목록 |
| `06_logs/` | 실행 로그 JSON |
| `07_trash/` | 휴지통(사유 + 원본 스냅샷) |
| `08_newsletter/` | 뉴스레터 DB·수신거부·변경이력 |

## 요청 → 실행 매핑

| 요청 | 실행 |
|---|---|
| 최초 구축 / 규칙 전체 변경 | `run_pipeline.py --stage config-check` → `run_pipeline.py --stage all` |
| 새 원본(전체 재추출본) 반영 | 이전 원본을 `01_backup/`으로 옮김 → `update_master_incremental.py` |
| 담당자가 분류한 명단·채팅에 붙여 넣은 인물 추가 | 표준 헤더(회사/이름/고객사 분류/부서/직함/이메일/휴대폰)로 `00_source/YYYYMMDD_추가분.xlsx` 작성 → `ingest_addition.py --input ...` |
| 행사 등록/참석 명단 | `apply_event.py --input ... --event YYYY-MM-DD_행사명 --stage 등록|참석 [--exclude-groups 강연자]` |
| 회사명 통일·연락처 정정·등급 조정·폐기 | 해당 YAML 수정(승인 후) → `apply_master_cleanup.py` |
| 발송 DB / 고객·협력사 DB | `export_email_blast.py [옵션]` / `export_customer_partner_db.py` |
| 뉴스레터 수신동의·수신거부 | `manage_newsletter.py add|remove` |
| 점검 | `qa_check.py` |

실행 후에는 로그의 건수(기준선 → 최종, 신규, 갱신, 휴지통)를 확인하고, 새 master를 열어 대상 레코드가 의도한 시트·분류에 들어갔는지 검증한 뒤 보고한다.

## 반드시 지킬 것

1. **산출물을 덮어쓰거나 지우지 않는다.** 모든 스크립트는 새 타임스탬프 파일을 만든다. master 엑셀을 직접 수정하지 않는다.
2. **사람 승인 없이 판단성 설정을 바꾸지 않는다.** `company_alias_map.yaml`, `manual_grade_overrides.yaml`, `contact_corrections.yaml`, `fit_engagement_rules.yaml`의 임계값은 후보·근거를 먼저 보여 주고 승인받은 것만 기록한다(approved_by/approved_date/evidence 포함).
3. **회사명은 현재 공식 명칭으로 통일**하되, 근거(공식 홈페이지·공시·보도)를 확인한다. 사명 변경·합병은 새 이름이 canonical. 별개 법인(자회사·계열사)은 병합하지 않는다. 공장·지사 표기는 `site_splits`로 `company_site`에 분리한다.
4. **추가분·행사 반영 시 기존 분류를 존중한다.** 행사 반영은 잠재고객만 한 단계 승급하고 고객티어·협력사·경쟁사·기타는 바꾸지 않는다. 명단의 '구분' 값은 분류에 쓰지 않는다.
5. **이메일·휴대폰이 같아도 이름이 다르면 다른 사람**으로 본다(대리 등록). 애매하면 `event_rules.yaml` manual_matches 후보로 보고하고 묻는다.
6. **증분 갱신은 새 원본 vs 최신 master로만 비교**한다. 원본끼리 비교하지 않는다. `build_master.py --force`는 최초 구축·규칙 전면 변경 때만, 그동안의 추가분·행사 반영이 사라진다는 점을 알리고 승인받은 뒤 실행한다.
7. **개인정보를 외부로 보내지 않는다.** 웹 검색은 회사명 리서치에만 쓰고, 사람 이름·이메일·전화번호를 검색어나 외부 서비스에 넣지 않는다.
8. 원본에 없는 새 행사 컬럼은 `column_mapping.yaml`에 `attendance_<이름>_raw` 한 줄 추가로 처리한다(코드 수정 불필요). 행사명은 `YYYY-MM-DD_행사명(_세부)`.

## 서브에이전트

| 이름 | 쓰는 때 |
|---|---|
| `company-name-researcher` | 회사명 변형·사명 변경·계열사 여부 리서치 → alias/site_splits 후보 + 근거 |
| `signal-threshold-researcher` | 원본 값 분포를 보고 Fit·Engagement 신호 초안 |
| `db-change-reviewer` | 반영 전후 master 비교 — 건수·분류 변화·누락·중복 검증 |
