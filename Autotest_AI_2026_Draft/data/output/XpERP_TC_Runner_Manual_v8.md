# XpERP TC Runner 매뉴얼 v8

> 간편전자고지서 기획안 TC 자동화 테스트 실행 가이드
> 스크립트 버전: v10 / TC 문서 버전: V6 / 작성일: 2026-02-24

---

## 1. 개요

기획서(UID) 기반으로 생성된 테스트 케이스(TC)를 Playwright 브라우저 자동화로 실행하고,
결과를 Excel/JSON/HTML 리포트로 자동 기록하는 시스템입니다.

### 파일 구성

```
data/output/
├── 3_Run_XpERP_TC_Draft_Test_v10.py   ← 메인 테스트 스크립트
├── 5_TC_Runner_Server.py              ← 웹 UI 서버 (포트 8089)
├── 4_TC_Runner_UI.html                ← 웹 UI 프론트엔드
├── Full_TestCase_XpERP_V6.xlsx        ← TC 문서 (결과 자동 기록)
├── uid_menu_tree.json                 ← UID 메뉴트리 데이터
├── menu_tree_map.html                 ← 메뉴트리 시각화
├── menu_tree_tc_map.html              ← 메뉴트리-TC 매핑 시각화
├── TC_Draft_Test_Result.json          ← 실행 결과 (JSON)
├── TC_Draft_Test_Report.html          ← 실행 결과 리포트 (HTML)
└── screenshots/                       ← 실패 TC 스크린샷
```

---

## 2. 사전 준비 (최초 1회)

### 2-1. Python 패키지 설치

```bash
pip install playwright openpyxl
```

### 2-2. Playwright 브라우저 설치

```bash
playwright install chromium
```

> **주의**: 이 단계를 건너뛰면 `playwright` 패키지는 있지만 브라우저 바이너리가 없어 실행 시 에러가 발생합니다.

### 2-3. 설치 확인

```bash
# 패키지 확인
python -c "from playwright.sync_api import sync_playwright; print('OK')"

# 브라우저 확인
python -m playwright --version
```

---

## 3. 실행 방법 A: CLI 직접 실행

### 3-1. 기본 실행

```bash
cd Autotest_AI_2026_Draft/data/output

# 전체 TC 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py

# TC 목록만 확인 (실행하지 않음)
python 3_Run_XpERP_TC_Draft_Test_v10.py --list
```

### 3-2. 필터 옵션

| 옵션 | 설명 | 사용 예시 |
|------|------|-----------|
| `--list` | TC 목록만 출력 (실행 안 함) | `--list` |
| `--category` | 대분류 필터 | `--category XpERP` |
| `--sub` | 중분류 필터 | `--sub 부과마감등록` |
| `--tc` | 특정 TC ID 지정 | `--tc TC-001 TC-002` 또는 `--tc TC-001,TC-002` |
| `--phase` | Phase 번호 필터 | `--phase 2 3` |
| `--source-level` | 출처등급 필터 (S1~S4) | `--source-level S1` |
| `--headless` | 브라우저 화면 숨김 모드 | `--headless` |
| `--browser` | 브라우저 종류 지정 | `--browser chromium` |

**사용 가능한 카테고리**: XpERP, 아파트아이, 알림톡, XpBIZ, API
**사용 가능한 브라우저**: chromium, chrome, firefox, edge

### 3-3. 필터 조합 예시

```bash
# TC 목록 확인 (카테고리별)
python 3_Run_XpERP_TC_Draft_Test_v10.py --list --category XpERP

# 특정 카테고리만 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --category XpERP
python 3_Run_XpERP_TC_Draft_Test_v10.py --category XpBIZ

# 특정 중분류만 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --sub 부과마감등록
python 3_Run_XpERP_TC_Draft_Test_v10.py --sub 입주등록

# 특정 TC만 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --tc TC-001 TC-002 TC-003

# 특정 Phase만 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --phase 2 3

# 출처등급 S1만 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --source-level S1

# 복합 조건: XpERP + S1 등급 + Phase 2
python 3_Run_XpERP_TC_Draft_Test_v10.py --category XpERP --source-level S1 --phase 2

# headless 모드로 특정 TC 실행
python 3_Run_XpERP_TC_Draft_Test_v10.py --tc TC-001 TC-003 --headless
```

### 3-4. 환경변수 오버라이드

CLI 옵션으로 제공되지 않는 설정은 환경변수로 변경할 수 있습니다.

| 환경변수 | 설명 | 기본값 |
|----------|------|--------|
| `TC_URL` | 대상 시스템 URL | `https://devel.xperp.co.kr/login.do` |
| `TC_USER_ID` | 로그인 ID | `qa00005` |
| `TC_USER_PW` | 로그인 비밀번호 | `a123456789` |
| `TC_DANGI_CODE` | 단지 코드 | `00130` |
| `TC_SLOW_MO` | 동작 간 지연시간 (ms) | `300` |
| `TC_BROWSER` | 브라우저 종류 | `chromium` |
| `TC_HEADLESS` | 헤드리스 모드 (1=ON / 0=OFF) | `0` |
| `TC_SCREENSHOT` | 실패 시 스크린샷 (1=ON / 0=OFF) | `1` |

```bash
# 예시: 다른 환경에서 headless 실행
TC_URL="https://staging.xperp.co.kr/login.do" TC_USER_ID="qa00010" TC_HEADLESS=1 \
  python 3_Run_XpERP_TC_Draft_Test_v10.py
```

---

## 4. 실행 방법 B: 웹 UI (TC Runner)

브라우저에서 TC를 선택하고 실행/모니터링할 수 있는 웹 인터페이스입니다.

### 4-1. 서버 시작

```bash
cd Autotest_AI_2026_Draft/data/output

python 5_TC_Runner_Server.py
```

### 4-2. 브라우저 접속

서버 시작 후 아래 주소로 접속합니다.

```
http://localhost:8089
```

### 4-3. 웹 UI 주요 기능

- **TC 목록 조회**: 전체 TC 목록을 카테고리/Phase별로 확인
- **선택 실행**: 원하는 TC만 선택하여 실행
- **설정 변경**: URL, 계정, 브라우저, headless 등 실행 설정을 UI에서 변경
- **실시간 로그**: 테스트 실행 중 콘솔 로그를 실시간으로 확인
- **결과 리포트**: 실행 완료 후 결과 리포트 즉시 확인
- **스크립트 선택**: 여러 스크립트 버전 중 실행할 스크립트 선택

### 4-4. 관련 파일

| 파일 | 역할 |
|------|------|
| `5_TC_Runner_Server.py` | HTTP 서버 (Python 내장 모듈만 사용, 포트 8089) |
| `4_TC_Runner_UI.html` | 웹 UI 프론트엔드 (단일 HTML 파일) |
| `3_Run_XpERP_TC_Draft_Test_v10.py` | 서버가 호출하는 기본 실행 스크립트 |

---

## 5. 스크립트 구조

### 5-1. 실행 Phase

```
Phase 0      로그인 (URL 접속 → ID/PW 입력 → 로그인)
Phase 0.5    단지변경 (팝업 → 검색 → 더블클릭 → 접속 사유 선택)
Phase 2      부과마감등록 / 전자고지서 신청리스트 팝업
Phase 2.5    부과마감 실행/취소
Phase 3      간편전자고지서 발송내역
Phase 3.5    알림톡 발송
Phase 4      전자고지서현황
Phase 4.5    전자고지서 메뉴 / 리포트
Phase 5      입주등록 / 입주관리 / 입주자관리 / 거래처등록
Phase 7      고지서출력
Phase 7.5    알림톡 자동발송
Phase 7.7    개인정보 처리방침
Phase Final  결과 출력 + JSON 저장 + Excel TestResult 자동 기록
```

### 5-2. TC 레지스트리 (출처등급)

| 등급 | 의미 |
|------|------|
| S1 | 기획서에 명시된 핵심 기능 |
| S2 | 기획서에서 유추 가능한 보조 기능 |
| S3 | 일반적 QA 관점의 추가 검증 |
| S4 | 엣지 케이스 / 예외 처리 |

### 5-3. 공통 헬퍼 함수

| 함수명 | 용도 |
|--------|------|
| `navigate_menu(page, menu_name)` | MenuCall JS로 메뉴 이동 |
| `get_active_frame(page)` | 활성 iframe 반환 |
| `close_all_alerts(page)` | 알림 팝업 자동 닫기 |
| `log_result(tc_id, name, status, detail)` | TC 결과 기록 |

---

## 6. 결과 확인

### 6-1. 산출물

| 파일 | 내용 |
|------|------|
| `TC_Draft_Test_Result.json` | TC별 상태, 타임스탬프, 에러 상세 내용 |
| `TC_Draft_Test_Report.html` | HTML 형식 테스트 리포트 (브라우저에서 열기) |
| `Full_TestCase_XpERP_V6.xlsx` | TestResult 컬럼 자동 업데이트 (색상 표시) |
| `screenshots/YYYYMMDD_HHMMSS/` | 실패 TC 스크린샷 (타임스탬프별 폴더) |
| 콘솔 출력 | Total / PASS / FAIL / SKIP 요약 |

### 6-2. 결과 상태

| 상태 | Excel 색상 | 의미 | 후속 조치 |
|------|------------|------|-----------|
| PASS | 녹색 | 기대결과 충족 | 없음 |
| FAIL | 빨강 | 기대결과 미충족 | 원인 분석 → 기능 결함 or 스크립트 수정 |
| SKIP | 노랑 | 선행 조건 미충족 / 미배포 | 기능 배포 후 재실행 |

### 6-3. 실패 스크린샷

FAIL 발생 시 자동으로 스크린샷이 저장됩니다.

```
screenshots/
└── 20260223_120805/
    ├── Phase2_전자고지서_신청리스트/
    │   ├── TC-004-1_FAIL_120922.png
    │   └── TC-004-1_FAIL_popup0_120922.png
    ├── Phase5_입주등록/
    │   └── TC-016_FAIL_120943.png
    └── Phase6_XpBIZ_입주관리/
        └── TC-019_FAIL_120950.png
```

---

## 7. 트러블슈팅

### 브라우저 실행 에러

```
Error: Executable doesn't exist at ...
```

→ `playwright install chromium` 실행 필요

### 로그인 실패 / 타임아웃

- `TC_SLOW_MO` 값을 늘려서 재시도 (기본 300 → 500)
- 네트워크 상태 확인
- 대상 시스템 접속 가능 여부 확인

### 단지변경 실패

- `TC_DANGI_CODE` 환경변수 값이 올바른지 확인
- 해당 계정에 단지 접근 권한이 있는지 확인

### 웹 UI 서버 접속 불가

- `5_TC_Runner_Server.py`가 실행 중인지 확인
- 포트 8089가 다른 프로세스에서 사용 중인지 확인: `lsof -i :8089`

---

## 8. 전체 프로세스 흐름 (참고)

```
Step 1          Step 2          Step 3           Step 4          Step 5          Step 6
기획서 업로드 → TC 자동 생성 → UI 탐색/분석 → 자동화 분류 → 스크립트 생성 → 실행/결과 기록
  (UID PDF)     (LLM 분석)    (셀렉터 수집)   (설정값 정리)   (Phase별 검증)   (Excel 자동 반영)
```

| Step | 산출물 | 파일명 |
|------|--------|--------|
| Step 1 | 기획서 원본 | `간편전자고지서_기획안.pdf` |
| Step 2 | TC 문서 (Excel) | `Full_TestCase_XpERP_V6.xlsx` |
| Step 3 | 메뉴트리 문서 | `uid_menu_tree.json` + `menu_tree_map.html` |
| Step 4 | 환경 설정 | 스크립트 내 CONFIG (환경변수 오버라이드 가능) |
| Step 5 | 자동화 스크립트 | `3_Run_XpERP_TC_Draft_Test_v10.py` |
| Step 6 | 실행 결과 | `TC_Draft_Test_Result.json` + `TC_Draft_Test_Report.html` |
| - | 웹 UI Runner | `5_TC_Runner_Server.py` + `4_TC_Runner_UI.html` |
| - | 실패 스크린샷 | `screenshots/` 폴더 |
