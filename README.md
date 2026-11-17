# 고객 DB 클렌징 키트

![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![License: MIT](https://img.shields.io/badge/license-MIT-green) ![Claude Code](https://img.shields.io/badge/Claude%20Code-agent%20ready-orange)

영업·마케팅 부서가 엑셀로 쌓아 온 고객 명단을 **정제하고, 등급을 매기고, 계속 관리**하는 Python 파이프라인과 Claude Code 에이전트 설정입니다.

> **EN** — A config-driven pipeline that cleans messy Korean B2B customer lists in Excel (phones, emails, company names, mixed name fields), merges duplicates, grades leads by Fit × Engagement, and keeps the DB up to date with incremental updates, event attendance, and newsletter opt-outs. Ships with Claude Code agent rules and subagents for human-in-the-loop review.

```mermaid
flowchart LR
    A[원본 엑셀] --> B[형식 표준화<br/>전화·이메일·회사명·이름 분리]
    B --> C[동일인 병합<br/>이메일 → 휴대폰]
    C --> D{DB_type 판정}
    D -->|분류값=고객| E[고객티어]
    D -->|Fit × Engagement| F[잠재고객 A/B/C급]
    D -->|분류값| G[협력사·경쟁사·기타]
    E & F & G --> H[(master_DB)]
    H --> I[이메일 발송 DB]
    H --> J[고객·협력사 DB → 뉴스레터]
    K[새 원본 · 추가분 · 행사 명단] -->|증분 반영| H
```

- 형식 표준화: 전화번호·이메일·날짜·회사명 표기, 이름 칸에 섞인 직함·부서 분리
- 동일인 병합: 이메일 → 휴대폰 자동, 이름+회사 유사도는 사람 확인
- 등급 분류: 고객티어 / 잠재고객 A·B·C급(적합도 × 관심도) / 협력사·경쟁사·기타
- 운영: 새 원본 증분 반영, 담당자 분류 명단 추가, 행사 등록·참석 반영(단계별 승급), 회사명 통일·연락처 정정
- 추출: 이메일 발송 DB, 고객·협력사 DB, 뉴스레터 수신 DB(수신거부 자동 차단)
- 원칙: 원본 보존, 산출물은 항상 새 파일, 판단이 필요한 변경은 사람 승인, 삭제 대신 휴지통(복구 가능)

## 빠른 시작

```bash
pip install -r requirements.txt
python 03_scripts/make_sample_data.py --install   # 샘플 데이터(약 10명, 가상) 생성
python 03_scripts/run_pipeline.py --stage all     # 백업 → master 생성 → QA
```

`04_output/master_DB_<시각>.xlsx`가 생깁니다. 자세한 사용법은 [사용자 매뉴얼](docs/사용자_매뉴얼.md).

## 문서

| 문서 | 내용 |
|---|---|
| [docs/설계서.md](docs/설계서.md) | 클렌징 규칙, 등급 체계, 처리 프로세스, QA |
| [docs/사용자_매뉴얼.md](docs/사용자_매뉴얼.md) | 설치, 최초 구축, 상황별 실행 방법, 문제 해결 |
| [docs/행사명_설정_가이드.md](docs/행사명_설정_가이드.md) | 샘플 행사명(eventA~D)을 실제 행사명으로 바꾸는 방법 |
| [CLAUDE.md](CLAUDE.md) | Claude Code 에이전트 운영 규칙 |

## 구성

```
00_source/      원본·추가분·행사 명단 입력
01_backup/      원본 백업
02_config/      규칙(YAML) — 매핑, 사전, 등급 신호, 회사명 별칭, 수동 조정
03_scripts/     파이프라인 코드
04_output/      master_DB 등 산출물 (타임스탬프, 덮어쓰지 않음)
05_review/      사람 확인 목록
06_logs/        실행 로그
07_trash/       휴지통 (사유 + 원본 스냅샷)
08_newsletter/  뉴스레터 DB
samples/        샘플 데이터 (약 10명, 가상)
docs/           설계서·매뉴얼·가이드
.claude/agents/ 서브에이전트(회사명 리서치, 등급 신호 초안, 변경 검증)
```

| 스크립트 | 용도 |
|---|---|
| `run_pipeline.py` | 설정·헤더 점검(`config-check`), 백업, 전체 실행(`all`) |
| `build_master.py` | 최초 구축(전체 재생성) |
| `update_master_incremental.py` | 새 원본 증분 반영 |
| `ingest_addition.py` | 담당자 분류 명단 추가 |
| `apply_event.py` | 행사 등록·참석 반영 |
| `apply_master_cleanup.py` | 회사명·연락처·수동 조정 재적용 |
| `export_email_blast.py` | 이메일 발송 DB |
| `export_customer_partner_db.py` | 고객·협력사 DB |
| `manage_newsletter.py` | 뉴스레터 DB init/add/remove |
| `qa_check.py` | QA 자동 점검 |
| `make_sample_data.py` | 샘플 데이터 생성 |

## 요구 사항

Python 3.10+, pandas, openpyxl, PyYAML

## 개인정보 주의

`.gitignore`가 `00_source/`, `01_backup/`, `04_output/`~`08_newsletter/`의 실제 데이터를 커밋하지 않도록 막습니다. 저장소에 올리기 전에 `git status`로 데이터 파일이 포함되지 않았는지 확인하세요. `samples/`는 약 10명 규모의 **샘플 데이터**로, 모든 파일에 '안내' 시트와 행마다 `[샘플]` 표시가 있습니다. 회사·사람·연락처는 모두 가상입니다(도메인 `*.example`/`example.com`, 휴대폰 `010-0000-XXXX`).

## 라이선스

[MIT](LICENSE) — 자유롭게 쓰고 고쳐서 배포할 수 있습니다. 도움이 됐다면 ⭐ Star로 알려 주세요!
