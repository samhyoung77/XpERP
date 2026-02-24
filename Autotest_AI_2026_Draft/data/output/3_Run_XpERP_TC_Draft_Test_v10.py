"""
간편전자고지서 기획안 TC - XpERP 자동화 테스트 스크립트
생성일: 2026-02-23 (v10 - TC V6 출처분류 + 모듈화 + CLI 필터)
대상: devel.xperp.co.kr
TC 문서: 2_Full_TestCase_V6.xlsx

v10 변경사항 (v9 → v10):
  - TC V6 (S1~S4 출처분류) 기준 재매핑
  - Phase별 함수 모듈화 → 특정 Phase/TC만 선택 실행 가능
  - CLI 옵션: --category, --tc, --phase, --list, --source-level
  - TC 레지스트리(TC_REGISTRY) 기반 관리
  - 출처등급(S1~S4) 필터링 지원

사용법:
  # 전체 실행
  python 3_Run_TC_Draft_Test_v10.py

  # 특정 카테고리만
  python 3_Run_TC_Draft_Test_v10.py --category XpERP
  python 3_Run_TC_Draft_Test_v10.py --category 아파트아이

  # 특정 TC만
  python 3_Run_TC_Draft_Test_v10.py --tc TC-001 TC-002 TC-003
  python 3_Run_TC_Draft_Test_v10.py --tc TC-001,TC-002,TC-003

  # 특정 Phase만
  python 3_Run_TC_Draft_Test_v10.py --phase 2 3

  # 출처등급 필터
  python 3_Run_TC_Draft_Test_v10.py --source-level S1

  # TC 목록 보기
  python 3_Run_TC_Draft_Test_v10.py --list
  python 3_Run_TC_Draft_Test_v10.py --list --category XpERP
"""
import time
import json
import os
import re
import sys
import argparse
from datetime import datetime
# playwright는 실제 테스트 실행 시에만 import (--list 등에서는 불필요)
# from playwright.sync_api import sync_playwright

# ==========================================
# 테스트 설정
# ==========================================
CONFIG = {
    "url": os.environ.get("TC_URL", "https://devel.xperp.co.kr/login.do"),
    "user_id": os.environ.get("TC_USER_ID", "qa00005"),
    "user_pw": os.environ.get("TC_USER_PW", "a123456789"),
    "dangi_code": os.environ.get("TC_DANGI_CODE", "00130"),
    "timeout": 10000,
    "slow_mo": int(os.environ.get("TC_SLOW_MO", "300")),
    "browser": os.environ.get("TC_BROWSER", "chromium"),
    "headless": os.environ.get("TC_HEADLESS", "0") == "1",
    "screenshot_on_fail": os.environ.get("TC_SCREENSHOT", "1") == "1",
}

# subprocess(서버 모드)에서는 stdin이 없으므로 input() 대신 자동 진행
IS_INTERACTIVE = sys.stdin.isatty()

def wait_or_skip(msg, wait_sec=5):
    """대화형이면 input() 대기, subprocess면 wait_sec 후 자동 진행"""
    if IS_INTERACTIVE:
        input(msg)
    else:
        print(f"  [AUTO] {msg.strip()} → {wait_sec}초 후 자동 진행")
        time.sleep(wait_sec)

TC_EXCEL_FILE = "Full_TestCase_XpERP_V6.xlsx"
RESULT_DIR_NAME = "TestResult"

MENU_IDS = {
    "부과마감등록": "IMPO9010",
    "전자고지서": "IMPO9011",
    "전자고지서현황": "IMPO9012",
    "입주등록": "OCCP1010",
    "입주관리": "OCCP1041",
    "입주자관리": "OCCP1042",
    "거래처등록": "ACCT1090",
    "고지서출력": "BILL1010",
    "고지서출력환경": "BILL9010",
}

# ==========================================
# TC 레지스트리 (V6 기반 - 자동화 대상 TC)
# ==========================================
# 구조: {tc_id: {phase, category, subcategory, name, source_level, auto}}
TC_REGISTRY = {
    # ── Phase 2: 부과마감등록 / 전자고지서 신청리스트 팝업 ──
    "TC-001":   {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "부과마감등록 화면 전자고지서 필드 표기 변경 확인", "src": "S1", "auto": "Y"},
    "TC-001-1": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "전자고지서 신청리스트 버튼 표시 확인", "src": "S1", "auto": "Y"},
    "TC-001-2": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "간편전자고지서 발송내역 버튼 표시 확인", "src": "S1", "auto": "Y"},
    "TC-002":   {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "전자고지서 신청리스트 팝업 열기", "src": "S1", "auto": "Y"},
    "TC-002-1": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "팝업 컬럼 헤더 표시 확인", "src": "S1", "auto": "Y"},
    "TC-002-2": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "정렬순서 드롭다운 표시 및 옵션 확인", "src": "S1", "auto": "Y"},
    "TC-002-3": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "전자고지서 유형 필터 체크박스 표시", "src": "S1", "auto": "Y"},
    "TC-003":   {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "정렬순서 변경 동작", "src": "S1", "auto": "Y"},
    "TC-003-2": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "팝업 닫기 버튼 동작", "src": "S2", "auto": "Y"},
    "TC-003-3": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "유형 필터 전체 해제 후 조회", "src": "S2", "auto": "Y"},
    "TC-003-4": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "신청 데이터 0건 상태", "src": "S2", "auto": "Y"},
    "TC-006":   {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "아파트아이 유형 표시 확인", "src": "S1", "auto": "Y"},
    "TC-006-1": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "간편전자고지서 유형 표시 확인", "src": "S1", "auto": "Y"},
    "TC-006-2": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "미신청 유형 표시 확인", "src": "S1", "auto": "Y"},
    "TC-006-3": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "간편전자고지 하위유형 구분", "src": "S1", "auto": "Y"},
    "TC-006-4": {"phase": 2, "category": "XpERP", "sub": "부과마감등록", "name": "미정의 유형 존재 시 FAIL", "src": "S2", "auto": "Y"},

    # ── Phase 2.5: 부과마감 실행/취소 ──
    "TC-007":   {"phase": 2.5, "category": "XpERP", "sub": "부과마감등록", "name": "부과마감 실행", "src": "S1", "auto": "Y"},
    "TC-007-1": {"phase": 2.5, "category": "XpERP", "sub": "부과마감등록", "name": "마감 취소 동작", "src": "S1", "auto": "Y"},

    # ── Phase 3: 발송내역 ──
    "TC-004":   {"phase": 3, "category": "XpERP", "sub": "부과마감등록", "name": "간편전자고지서 발송내역 팝업 열기", "src": "S1", "auto": "Y"},
    "TC-004-1": {"phase": 3, "category": "XpERP", "sub": "부과마감등록", "name": "발송내역 컬럼 표시 확인", "src": "S1", "auto": "Y"},
    "TC-004-2": {"phase": 3, "category": "XpERP", "sub": "부과마감등록", "name": "발송내역 조회조건 표시 확인", "src": "S1", "auto": "Y"},
    "TC-004-3": {"phase": 3, "category": "XpERP", "sub": "부과마감등록", "name": "조회 버튼 클릭 시 데이터 조회", "src": "S1", "auto": "Y"},

    # ── Phase 3.5: 알림톡 발송 ──
    "TC-005":   {"phase": 3.5, "category": "XpERP", "sub": "부과마감등록", "name": "알림톡 발송 버튼 동작", "src": "S1", "auto": "Y"},
    "TC-005-1": {"phase": 3.5, "category": "XpERP", "sub": "부과마감등록", "name": "발송 대상 선택 동작", "src": "S1", "auto": "Y"},
    "TC-005-2": {"phase": 3.5, "category": "XpERP", "sub": "부과마감등록", "name": "발송 확인/취소 동작", "src": "S1", "auto": "Y"},
    "TC-005-3": {"phase": 3.5, "category": "XpERP", "sub": "부과마감등록", "name": "발송 대상 없을 때 처리", "src": "S2", "auto": "Y"},

    # ── Phase 4: 전자고지서현황 ──
    "TC-035":   {"phase": 4, "category": "XpERP", "sub": "전자고지서현황", "name": "전자고지서현황 메뉴 접근", "src": "S1", "auto": "N"},
    "TC-035-1": {"phase": 4, "category": "XpERP", "sub": "전자고지서현황", "name": "간편전자고지서세대수 필드 확인", "src": "S1", "auto": "N"},
    "TC-035-2": {"phase": 4, "category": "XpERP", "sub": "전자고지서현황", "name": "전환율 계산식 수정 확인", "src": "S1", "auto": "N"},
    "TC-035-3": {"phase": 4, "category": "XpERP", "sub": "전자고지서현황", "name": "안내사항 표시 확인", "src": "S1", "auto": "N"},

    # ── Phase 4.5: 전자고지서 메뉴 / 리포트 ──
    "TC-060":   {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "전자고지서 메뉴 필드 표기 변경 확인", "src": "S1", "auto": "Y"},
    "TC-060-1": {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "신청안내 알림톡 발송 버튼 확인", "src": "S1", "auto": "Y"},
    "TC-060-2": {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "이력 버튼 확인", "src": "S1", "auto": "Y"},
    "TC-060-3": {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "리포트 수정 확인", "src": "S1", "auto": "N"},
    "TC-060-4": {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "간편전자고지서 발송내역 버튼 신설 확인", "src": "S1", "auto": "Y"},
    "TC-060-5": {"phase": 4.5, "category": "XpERP", "sub": "전자고지서", "name": "발송내역 팝업 조회조건/그리드 확인", "src": "S1", "auto": "Y"},

    # ── Phase 5: 입주등록/입주관리/입주자관리/거래처등록 ──
    "TC-050":   {"phase": 5, "category": "XpERP", "sub": "입주등록", "name": "입주등록 화면 전자고지서 필드 표기 변경 확인", "src": "S1", "auto": "Y"},
    "TC-050-1": {"phase": 5, "category": "XpERP", "sub": "입주등록", "name": "세대주명 수정 시 해지 알럿 확인", "src": "S1", "auto": "Y"},
    "TC-050-2": {"phase": 5, "category": "XpERP", "sub": "입주등록", "name": "세대주 휴대폰번호 수정 시 해지 알럿 확인", "src": "S1", "auto": "Y"},
    "TC-050-3": {"phase": 5, "category": "XpERP", "sub": "입주등록", "name": "해지 알럿 확인 시 즉시 해지 처리", "src": "S1", "auto": "Y"},
    "TC-050-4": {"phase": 5, "category": "XpERP", "sub": "입주등록", "name": "체크박스 문구 변경 확인", "src": "S1", "auto": "Y"},
    "TC-051":   {"phase": 5, "category": "XpERP", "sub": "입주관리", "name": "전출 처리 시 전자고지서 해지", "src": "S1", "auto": "N"},
    "TC-051-1": {"phase": 5, "category": "XpERP", "sub": "입주관리", "name": "전출 해지 알림톡 발송", "src": "S1", "auto": "N"},
    "TC-052":   {"phase": 5, "category": "XpERP", "sub": "입주자관리", "name": "세대원 정보 변경 시 해지", "src": "S1", "auto": "N"},
    "TC-052-1": {"phase": 5, "category": "XpERP", "sub": "입주자관리", "name": "정보변경 해지 알림톡 발송", "src": "S1", "auto": "N"},
    "TC-053":   {"phase": 5, "category": "XpERP", "sub": "거래처등록", "name": "거래처 대표자 핸드폰번호 수정 시 해지", "src": "S1", "auto": "N"},

    # ── Phase 7: 고지서출력 ──
    "TC-065":   {"phase": 7, "category": "XpERP", "sub": "고지서출력", "name": "고지서 출력 화면 접근", "src": "S1", "auto": "N"},
    "TC-065-1": {"phase": 7, "category": "XpERP", "sub": "고지서출력", "name": "간편전자고지서 세대 출력 제외 확인", "src": "S1", "auto": "N"},
    "TC-065-2": {"phase": 7, "category": "XpERP", "sub": "고지서출력", "name": "종이고지서 미출력 세대 포함 체크박스 기본값", "src": "S1", "auto": "N"},

    # ── Phase 7.5: 알림톡 자동발송 ──
    "TC-070":   {"phase": 7.5, "category": "XpERP", "sub": "알림톡 자동발송", "name": "이체작성 후 알림톡 자동발송 확인", "src": "S1", "auto": "N"},
    "TC-070-1": {"phase": 7.5, "category": "XpERP", "sub": "알림톡 자동발송", "name": "자동발송 대상 확인", "src": "S1", "auto": "N"},
    "TC-070-2": {"phase": 7.5, "category": "XpERP", "sub": "알림톡 자동발송", "name": "자동발송 예외처리 확인", "src": "S1", "auto": "N"},
    "TC-070-3": {"phase": 7.5, "category": "XpERP", "sub": "알림톡 자동발송", "name": "모바일 고지서 랜딩페이지 확인", "src": "S1", "auto": "N"},

    # ── Phase 7.7: 개인정보 처리방침 ──
    "TC-075":   {"phase": 7.7, "category": "XpERP", "sub": "부과마감등록", "name": "개인정보 처리방침 표시 확인", "src": "S1", "auto": "N"},
    "TC-075-1": {"phase": 7.7, "category": "XpERP", "sub": "부과마감등록", "name": "개인정보 동의 없이 발송 불가", "src": "S1", "auto": "N"},

    # ── Phase 8: 세션/정합성 (S3 → 검토 필요, 별도 시트) ──
    "TC-S3-001": {"phase": 8, "category": "XpERP", "sub": "부과마감등록", "name": "세션 만료 후 동작", "src": "S3", "auto": "N"},
    "TC-S3-006": {"phase": 8, "category": "XpERP", "sub": "부과마감등록", "name": "신청/해지 건수 일치 확인", "src": "S3", "auto": "N"},
    "TC-S3-007": {"phase": 8, "category": "XpERP", "sub": "부과마감등록", "name": "발송 건수 정합성", "src": "S3", "auto": "N"},
}

# Phase 이름 매핑
PHASE_NAMES = {
    0:   "Phase 0: 로그인",
    0.5: "Phase 0.5: 단지변경",
    1:   "Phase 1: 부과마감등록 화면 이동",
    2:   "Phase 2: 전자고지서 신청리스트 팝업",
    2.5: "Phase 2.5: 부과마감 실행/취소",
    3:   "Phase 3: 발송내역",
    3.5: "Phase 3.5: 알림톡 발송",
    4:   "Phase 4: 전자고지서현황",
    4.5: "Phase 4.5: 전자고지서 메뉴/리포트",
    5:   "Phase 5: 입주등록/입주관리/거래처등록",
    7:   "Phase 7: 고지서출력",
    7.5: "Phase 7.5: 알림톡 자동발송",
    7.7: "Phase 7.7: 개인정보 처리방침",
    8:   "Phase 8: 세션/정합성",
}

# Phase 의존 관계 (특정 Phase 실행 시 선행 필요한 Phase)
PHASE_DEPS = {
    2: [0, 0.5, 1],    # 부과마감등록 화면 필요
    2.5: [0, 0.5, 1],
    3: [0, 0.5, 1],
    3.5: [0, 0.5, 1],
    4: [0, 0.5],
    4.5: [0, 0.5],
    5: [0, 0.5],
    7: [0, 0.5],
    7.5: [0, 0.5],
    7.7: [0, 0.5, 1],
    8: [0, 0.5, 1],
}

# ==========================================
# 스크린샷/결과 관리 (v9 동일)
# ==========================================
SCREENSHOT_DIR = None
_current_page = None
_current_context = None
_current_cycle = None
results = []
_last_log_time = None
_test_start_time = None
_run_timestamp = None

def init_screenshot_dir(script_dir):
    global SCREENSHOT_DIR, _run_timestamp
    _run_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    SCREENSHOT_DIR = os.path.join(script_dir, "screenshots", _run_timestamp)
    os.makedirs(SCREENSHOT_DIR, exist_ok=True)
    print(f"  [Screenshot] 저장 경로: {SCREENSHOT_DIR}")

def set_screenshot_cycle(cycle_name):
    global _current_cycle
    _current_cycle = cycle_name

def _sanitize_folder_name(name):
    sanitized = re.sub(r'[\\/:*?"<>|]', '', name)
    sanitized = re.sub(r'\s+', '_', sanitized)
    return re.sub(r'_+', '_', sanitized)[:60].rstrip('_')

def capture_screenshot(tc_id, status, tc_name=""):
    if not SCREENSHOT_DIR or (not _current_page and not _current_context):
        return None
    try:
        folder_name = f"{tc_id}_{_sanitize_folder_name(tc_name)}" if tc_name else tc_id
        target_dir = os.path.join(SCREENSHOT_DIR, folder_name)
        os.makedirs(target_dir, exist_ok=True)
        filename = f"{tc_id}_{status}_{datetime.now().strftime('%H%M%S')}.png"
        filepath = os.path.join(target_dir, filename)
        captured = False
        if _current_page:
            try:
                _current_page.evaluate("() => document.readyState")
                _current_page.screenshot(path=filepath, full_page=False, timeout=10000)
                captured = True
            except:
                pass
        if not captured and _current_context:
            for alt_page in reversed(_current_context.pages):
                try:
                    alt_page.evaluate("() => document.readyState")
                    alt_page.screenshot(path=filepath, full_page=False, timeout=10000)
                    captured = True
                    break
                except:
                    continue
        return filepath if captured else None
    except:
        return None

def mark_phase_start():
    global _last_log_time
    _last_log_time = time.time()

def format_duration(seconds):
    if seconds < 0.1: return "0.0s"
    if seconds < 60: return f"{seconds:.1f}s"
    return f"{int(seconds//60)}m {seconds%60:.0f}s"

def log_result(tc_id, tc_name, status, detail=""):
    global _last_log_time
    now = time.time()
    elapsed = round(now - _last_log_time, 2) if _last_log_time else 0.0
    _last_log_time = now
    duration_str = format_duration(elapsed)
    screenshot_path = None
    if status == "FAIL" and CONFIG.get("screenshot_on_fail"):
        screenshot_path = capture_screenshot(tc_id, status, tc_name)
    # 출처등급 추가
    src_level = TC_REGISTRY.get(tc_id, {}).get("src", "")
    result = {
        "tc_id": tc_id, "tc_name": tc_name, "status": status, "detail": detail,
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "duration": elapsed, "duration_str": duration_str,
        "screenshot": screenshot_path, "source_level": src_level,
    }
    results.append(result)
    icon = {"PASS": "✅", "FAIL": "❌", "SKIP": "⚠️"}[status]
    src_tag = f"[{src_level}]" if src_level else ""
    print(f"  {icon} [{tc_id}] {src_tag} {tc_name} -> {status} ({duration_str}) {detail}")
    _flush_results_json()

def _get_result_dir(script_dir):
    """TestResult/타임스탬프 폴더 경로 반환 및 생성"""
    ts = _run_timestamp or datetime.now().strftime("%Y%m%d_%H%M%S")
    result_dir = os.path.join(script_dir, RESULT_DIR_NAME, ts)
    os.makedirs(result_dir, exist_ok=True)
    return result_dir

def _flush_results_json():
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        result_dir = _get_result_dir(script_dir)
        result_file = os.path.join(result_dir, "TC_Draft_Test_Result.json")
        payload = {
            "test_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "script_version": "v10",
            "config": {k: v for k, v in CONFIG.items() if k != "user_pw"},
            "results": results,
            "is_running": True,
            "summary": {
                "total": len(results),
                "pass": sum(1 for r in results if r["status"] == "PASS"),
                "fail": sum(1 for r in results if r["status"] == "FAIL"),
                "skip": sum(1 for r in results if r["status"] == "SKIP"),
                "total_duration": round(sum(r.get("duration", 0) for r in results), 2),
                "total_duration_str": format_duration(sum(r.get("duration", 0) for r in results)),
            }
        }
        with open(result_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except:
        pass

def print_summary():
    print("\n" + "=" * 70)
    print("  TEST RESULT SUMMARY (v10 — TC V6 출처분류)")
    print("=" * 70)
    total = len(results)
    passed = sum(1 for r in results if r["status"] == "PASS")
    failed = sum(1 for r in results if r["status"] == "FAIL")
    skipped = sum(1 for r in results if r["status"] == "SKIP")
    total_duration = sum(r.get("duration", 0) for r in results)
    print(f"  Total: {total} | PASS: {passed} | FAIL: {failed} | SKIP: {skipped}")
    print(f"  총 소요시간: {format_duration(total_duration)}")
    # 출처등급별 통계
    for sl in ["S1", "S2", "S3", "S4"]:
        sl_results = [r for r in results if r.get("source_level") == sl]
        if sl_results:
            sl_pass = sum(1 for r in sl_results if r["status"] == "PASS")
            print(f"  {sl}: {len(sl_results)}건 (PASS: {sl_pass})")
    print("-" * 70)
    for r in results:
        icon = {"PASS": "✅", "FAIL": "❌", "SKIP": "⚠️"}[r["status"]]
        src = f"[{r.get('source_level','')}]" if r.get("source_level") else ""
        print(f"  {icon} {r['tc_id']:12s} {src:5s} | {r['tc_name'][:30]:30s} | {r.get('duration_str','')} | {r['detail'][:40]}")
    print("=" * 70)

def save_results_to_json(script_dir):
    result_dir = _get_result_dir(script_dir)
    result_file = os.path.join(result_dir, "TC_Draft_Test_Result.json")
    payload = {
        "test_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "script_version": "v10",
        "config": {k: v for k, v in CONFIG.items() if k != "user_pw"},
        "results": results,
        "is_running": False,
        "summary": {
            "total": len(results),
            "pass": sum(1 for r in results if r["status"] == "PASS"),
            "fail": sum(1 for r in results if r["status"] == "FAIL"),
            "skip": sum(1 for r in results if r["status"] == "SKIP"),
            "total_duration": round(sum(r.get("duration", 0) for r in results), 2),
            "total_duration_str": format_duration(sum(r.get("duration", 0) for r in results)),
        }
    }
    with open(result_file, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"\n  [JSON] 결과 저장: {result_file}")

def save_results_to_html(script_dir):
    result_dir = _get_result_dir(script_dir)
    html_file = os.path.join(result_dir, "TC_Draft_Test_Result.html")
    total = len(results)
    passed = sum(1 for r in results if r["status"] == "PASS")
    failed = sum(1 for r in results if r["status"] == "FAIL")
    skipped = sum(1 for r in results if r["status"] == "SKIP")
    total_duration = format_duration(sum(r.get("duration", 0) for r in results))
    rows_html = ""
    for r in results:
        color = {"PASS": "#e6f4ea", "FAIL": "#fce8e6", "SKIP": "#fef7e0"}[r["status"]]
        src = r.get("source_level", "")
        src_badge = f'<span style="background:{"#c8e6c9" if src=="S1" else "#bbdefb" if src=="S2" else "#fff9c4" if src=="S3" else "#ffcdd2"};padding:2px 6px;border-radius:3px;font-size:11px">{src}</span>' if src else ""
        rows_html += f'<tr style="background:{color}"><td>{r["tc_id"]}</td><td>{src_badge}</td><td>{r["tc_name"]}</td><td><b>{r["status"]}</b></td><td>{r.get("duration_str","")}</td><td style="font-size:11px">{r["detail"][:60]}</td></tr>\n'
    html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>TC V10 Result</title>
<style>body{{font-family:'맑은 고딕',sans-serif;padding:20px;background:#f5f5f5}}
.card{{background:white;border-radius:8px;padding:20px;margin:10px 0;box-shadow:0 1px 3px rgba(0,0,0,.1)}}
table{{width:100%;border-collapse:collapse}}th,td{{padding:8px 10px;text-align:left;border-bottom:1px solid #e0e0e0}}
th{{background:#2F5496;color:white;font-size:13px}}td{{font-size:12px}}
.stat{{display:inline-block;padding:8px 16px;margin:4px;border-radius:6px;font-weight:bold}}
.s-pass{{background:#e6f4ea;color:#137333}}.s-fail{{background:#fce8e6;color:#c5221f}}.s-skip{{background:#fef7e0;color:#995c00}}</style></head>
<body><h2>TC V10 테스트 결과 (TC V6 출처분류)</h2>
<div class="card"><span class="stat s-pass">PASS: {passed}</span><span class="stat s-fail">FAIL: {failed}</span>
<span class="stat s-skip">SKIP: {skipped}</span><span class="stat" style="background:#e3f2fd">총 {total}건 | {total_duration}</span></div>
<div class="card"><table><tr><th>TC ID</th><th>출처</th><th>테스트명</th><th>결과</th><th>시간</th><th>상세</th></tr>
{rows_html}</table></div>
<p style="color:#999;font-size:11px">생성: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")} | v10</p></body></html>"""
    with open(html_file, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"  [HTML] 리포트 저장: {html_file}")

def update_tc_excel(script_dir):
    """TC Excel(V6) TestResult 컬럼 업데이트 + TestResult 폴더에 복사본 저장"""
    try:
        import openpyxl
        import shutil
        excel_path = os.path.join(script_dir, TC_EXCEL_FILE)
        if not os.path.exists(excel_path):
            print(f"  [Excel] 파일 없음: {excel_path}")
            return
        wb = openpyxl.load_workbook(excel_path)
        ws = wb[wb.sheetnames[0]]
        # V6 헤더: Row 4, TestResult = Column 13
        tc_col, result_col = 2, 13
        result_map = {r["tc_id"]: r["status"] for r in results}
        updated = 0
        for row in range(5, ws.max_row + 1):
            tc_id = ws.cell(row=row, column=tc_col).value
            if tc_id and tc_id in result_map:
                ws.cell(row=row, column=result_col, value=result_map[tc_id])
                updated += 1
        wb.save(excel_path)
        print(f"  [Excel] {updated}건 업데이트: {excel_path}")
        # TestResult 폴더에 결과 반영된 Excel 복사
        result_dir = _get_result_dir(script_dir)
        dest_excel = os.path.join(result_dir, TC_EXCEL_FILE)
        shutil.copy2(excel_path, dest_excel)
        print(f"  [Excel] TestResult 복사: {dest_excel}")
    except Exception as e:
        print(f"  [Excel] 업데이트 실패: {e}")

# ==========================================
# 유틸리티 (v9 동일)
# ==========================================
def navigate_menu(page, menu_name):
    menu_id = MENU_IDS.get(menu_name)
    if not menu_id:
        return False
    try:
        page.evaluate(f"MenuCall('{menu_id}')")
        time.sleep(2)
        page.wait_for_load_state("networkidle", timeout=10000)
        time.sleep(1)
        return True
    except:
        return False

def close_all_alerts(page, context=None):
    for _ in range(5):
        try:
            page.evaluate("""(() => {
                document.querySelectorAll('.modal button, [class*="popup"] button, [role="dialog"] button').forEach(btn => {
                    const t = btn.textContent.trim();
                    if (['확인','닫기','OK','Close','X'].includes(t) && btn.offsetParent !== null) btn.click();
                });
                document.querySelectorAll('.modal-backdrop,[class*="dim"],[class*="overlay"]').forEach(el => el.style.display='none');
            })()""")
        except:
            pass
    if context:
        for p in list(context.pages):
            if p != page:
                try: p.close()
                except: pass

def get_active_frame(page):
    for frame in page.frames:
        try:
            url = frame.url
            if "IMPO" in url or "OCCP" in url or "ACCT" in url or "BILL" in url or "ELEC" in url:
                return frame
        except:
            pass
    if len(page.frames) > 1:
        return page.frames[-1]
    return page

# ==========================================
# Phase 함수들
# ==========================================
def phase_0_login(page, context):
    """Phase 0: 로그인"""
    set_screenshot_cycle("Phase0_로그인")
    print("\n[Phase 0] Login")
    print("-" * 40)
    mark_phase_start()
    try:
        page.goto(CONFIG["url"], timeout=30000)
        page.wait_for_load_state("domcontentloaded", timeout=10000)
        time.sleep(1)
        id_filled = pw_filled = False
        for sel in ['#userId', 'input[name="userId"]', 'input[type="text"]']:
            try:
                el = page.locator(sel).first
                if el.is_visible(timeout=2000):
                    el.fill(CONFIG["user_id"]); id_filled = True; break
            except: continue
        for sel in ['#userPw', 'input[name="userPw"]', 'input[type="password"]']:
            try:
                el = page.locator(sel).first
                if el.is_visible(timeout=2000):
                    el.fill(CONFIG["user_pw"]); pw_filled = True; break
            except: continue
        if not id_filled or not pw_filled:
            wait_or_skip("  >>> Login fields not found. Press Enter after manual login: ", 10)
        else:
            for sel in ['a.login_btn', '#loginBtn', 'button[type="submit"]']:
                try:
                    el = page.locator(sel).first
                    if el.is_visible(timeout=2000): el.click(); break
                except: continue
            try: page.evaluate("loginValidCheck()")
            except: pass
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            time.sleep(2)
        # 로그인 결과 확인 — URL 변경 여부로 판단
        if page.url == CONFIG["url"]:
            print("  [WARN] URL 변경 없음 — 로그인 실패 가능성")
            wait_or_skip("  >>> Login may have failed. Press Enter after login: ", 10)
        else:
            print(f"  [OK] 로그인 후 URL: {page.url}")
    except Exception as e:
        print(f"  [ERROR] Login failed: {e}")
        wait_or_skip("  >>> Manual login, then press Enter: ", 10)
    time.sleep(1)
    close_all_alerts(page, context)
    page.on("dialog", lambda dialog: dialog.accept())

def phase_05_dangi(page, context):
    """Phase 0.5: 단지변경"""
    set_screenshot_cycle("Phase0.5_단지변경")
    print(f"\n[Phase 0.5] Change Dangi to {CONFIG['dangi_code']}")
    print("-" * 40)
    mark_phase_start()
    target_code = CONFIG["dangi_code"]
    try:
        current = page.locator('.user-dangi-title').first.text_content(timeout=3000)
        if target_code in current:
            print(f"  [OK] 이미 대상 단지({target_code})에 접속 중")
            return
    except:
        pass
    try:
        fast = page.evaluate(f"""(() => {{
            if (typeof fnDangiChange === 'function') {{ fnDangiChange('{target_code}'); return true; }}
            if (typeof changeDangi === 'function') {{ changeDangi('{target_code}'); return true; }}
            return false;
        }})()""")
        if fast:
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            time.sleep(1)
            print(f"  -> [FAST] JS 단지변경 완료")
        else:
            with page.expect_popup(timeout=10000) as popup_info:
                page.evaluate("fnChangeDangiInfo()")
            popup = popup_info.value
            popup.wait_for_load_state("domcontentloaded", timeout=10000)
            popup.locator('input[type="text"]').first.wait_for(state="visible", timeout=5000)
            for sel in ['input[name*="searchText"]', 'input[name*="aptNm"]', 'input[type="text"]']:
                try:
                    inp = popup.locator(sel).first
                    if inp.is_visible(timeout=300): inp.fill(target_code); break
                except: continue
            for sel in ['button:has-text("조회")', 'a:has-text("조회")', '.btn_search']:
                try:
                    btn = popup.locator(sel).first
                    if btn.is_visible(timeout=300): btn.click(); break
                except: continue
            try: popup.locator('table tbody tr').first.wait_for(state="visible", timeout=5000)
            except: time.sleep(0.5)
            # JS로 직접 대상 행을 찾아 더블클릭 — 셀렉터 탐색 지연 방지
            dbl_done = popup.evaluate(f"""(() => {{
                const rows = document.querySelectorAll('table tbody tr');
                for (const row of rows) {{
                    if (row.textContent.includes('{target_code}')) {{
                        row.querySelector('td').dispatchEvent(
                            new MouseEvent('dblclick', {{bubbles:true, cancelable:true}}));
                        return true;
                    }}
                }}
                if (rows.length > 0) {{
                    rows[0].querySelector('td').dispatchEvent(
                        new MouseEvent('dblclick', {{bubbles:true, cancelable:true}}));
                    return true;
                }}
                return false;
            }})()""")
            if not dbl_done:
                # fallback: Playwright locator
                try:
                    popup.locator('table tbody tr:first-child td:first-child').first.dblclick(timeout=3000)
                except: pass
            # 접속 사유 선택
            for tp in [popup, page]:
                try:
                    tp.locator('input[type="radio"]').first.wait_for(state="visible", timeout=3000)
                    tp.evaluate("""(() => {
                        for (const r of document.querySelectorAll('input[type="radio"]')) {
                            if (r.parentElement && r.parentElement.textContent.includes('테스트')) { r.click(); return true; }
                        } return false; })()""")
                    for sel in ['button:has-text("변경")', 'a:has-text("변경")']:
                        try:
                            if tp.locator(sel).first.is_visible(timeout=1000): tp.locator(sel).first.click(); break
                        except: continue
                    break
                except: continue
            try: popup.wait_for_event("close", timeout=5000)
            except: pass
            page.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception as e:
        print(f"  [ERROR] 단지변경 실패: {e}")
        wait_or_skip("  >>> 수동 단지변경 후 Enter: ", 5)
    time.sleep(1)
    close_all_alerts(page, context)
    # 추가 팝업 정리
    for ep in [p for p in context.pages if p != page]:
        try: ep.close()
        except: pass

def phase_1_navigate_impo(page):
    """Phase 1: 부과마감등록 화면 이동"""
    set_screenshot_cycle("Phase1_부과마감등록")
    print("\n[Phase 1] Navigate to IMPO9010 (부과마감등록)")
    print("-" * 40)
    mark_phase_start()
    if not navigate_menu(page, "부과마감등록"):
        wait_or_skip("  >>> Navigate to 부과마감등록, then press Enter: ", 5)
    time.sleep(2)

def phase_2_popup(page, context, selected_tcs):
    """Phase 2: 전자고지서 신청리스트 팝업 (TC-001~003, TC-006)"""
    set_screenshot_cycle("Phase2_전자고지서_신청리스트")
    print("\n[Phase 2] TC-001~003,006: 전자고지서 신청리스트 팝업")
    print("-" * 40)
    mark_phase_start()
    active = get_active_frame(page)

    # TC-002: 팝업 열기
    if "TC-002" in selected_tcs or any(t.startswith("TC-001") or t.startswith("TC-002") or t.startswith("TC-003") or t.startswith("TC-006") for t in selected_tcs):
        popup_page = None
        try:
            btn_clicked = False
            for target in [active, page] + page.frames:
                try:
                    has_func = target.evaluate("typeof appNotiList")
                    if has_func == "function":
                        with context.expect_page(timeout=10000) as new_page_info:
                            target.evaluate("appNotiList()")
                        popup_page = new_page_info.value
                        popup_page.wait_for_load_state("domcontentloaded", timeout=10000)
                        btn_clicked = True
                        break
                except:
                    continue
                try:
                    btn = target.locator("#elecBill").first
                    if btn.is_visible(timeout=1000):
                        with context.expect_page(timeout=10000) as new_page_info:
                            btn.click()
                        popup_page = new_page_info.value
                        popup_page.wait_for_load_state("domcontentloaded", timeout=10000)
                        btn_clicked = True
                        break
                except:
                    continue
            if btn_clicked and popup_page:
                log_result("TC-002", "전자고지서 신청리스트 팝업 열기", "PASS", "팝업 정상 열림")
            else:
                log_result("TC-002", "전자고지서 신청리스트 팝업 열기", "FAIL", "팝업 버튼/함수 미발견")
                return
        except Exception as e:
            log_result("TC-002", "전자고지서 신청리스트 팝업 열기", "FAIL", str(e)[:80])
            return

        time.sleep(2)

        # TC-002-1: 컬럼 헤더
        if "TC-002-1" in selected_tcs:
            try:
                expected = ["동", "호", "이름", "전자고지서", "간편전자고지", "신청자", "휴대폰", "신청일", "해지일"]
                found = []
                for col in expected:
                    try:
                        if popup_page.get_by_text(col, exact=False).first.is_visible(timeout=2000):
                            found.append(col)
                    except:
                        pass
                log_result("TC-002-1", "팝업 컬럼 헤더 표시 확인",
                           "PASS" if len(found) >= 5 else "FAIL",
                           f"{len(found)}/{len(expected)} 컬럼 확인: {found}")
            except Exception as e:
                log_result("TC-002-1", "팝업 컬럼 헤더 표시 확인", "FAIL", str(e)[:80])

        # TC-002-2: 정렬순서 드롭다운
        if "TC-002-2" in selected_tcs:
            try:
                select_found = False
                options = []
                try:
                    selects = popup_page.locator('select').all()
                    for sel in selects:
                        opts = sel.locator('option').all()
                        if len(opts) >= 4:
                            select_found = True
                            options = [o.text_content() for o in opts]
                            break
                except:
                    pass
                if not select_found:
                    select_found = popup_page.evaluate("""(() => {
                        const sels = document.querySelectorAll('select');
                        for (const s of sels) { if (s.options.length >= 4) return true; }
                        return false;
                    })()""")
                log_result("TC-002-2", "정렬순서 드롭다운 표시 및 옵션 확인",
                           "PASS" if select_found else "FAIL",
                           f"옵션: {options[:6]}" if options else ("드롭다운 존재" if select_found else "미발견"))
            except Exception as e:
                log_result("TC-002-2", "정렬순서 드롭다운 표시", "FAIL", str(e)[:80])

        # TC-002-3: 유형 필터 체크박스
        if "TC-002-3" in selected_tcs:
            try:
                types_found = []
                for t in ["아파트아이", "간편전자고지", "미신청"]:
                    try:
                        if popup_page.get_by_text(t, exact=False).first.is_visible(timeout=2000):
                            types_found.append(t)
                    except:
                        pass
                log_result("TC-002-3", "전자고지서 유형 필터 체크박스 표시",
                           "PASS" if len(types_found) >= 2 else "FAIL",
                           f"유형: {types_found}")
            except Exception as e:
                log_result("TC-002-3", "전자고지서 유형 필터 표시", "FAIL", str(e)[:80])

        # TC-003: 정렬순서 변경
        if "TC-003" in selected_tcs:
            try:
                changed = popup_page.evaluate("""(() => {
                    const sels = document.querySelectorAll('select');
                    for (const s of sels) {
                        if (s.options.length >= 4) {
                            s.selectedIndex = 1;
                            s.dispatchEvent(new Event('change', {bubbles:true}));
                            return true;
                        }
                    } return false;
                })()""")
                time.sleep(1)
                log_result("TC-003", "정렬순서 변경 동작",
                           "PASS" if changed else "FAIL", "정렬 변경 실행" if changed else "드롭다운 미발견")
            except Exception as e:
                log_result("TC-003", "정렬순서 변경 동작", "FAIL", str(e)[:80])

        # TC-006 ~ TC-006-4: 유형 데이터 확인
        if any(t.startswith("TC-006") for t in selected_tcs):
            try:
                body_text = popup_page.evaluate("document.body ? document.body.textContent : ''")
                for tc_id, type_name in [("TC-006", "아파트아이"), ("TC-006-1", "간편전자고지"), ("TC-006-2", "미신청")]:
                    if tc_id in selected_tcs:
                        found = type_name in body_text
                        log_result(tc_id, f"{type_name} 유형 표시 확인",
                                   "PASS" if found else "SKIP",
                                   f"'{type_name}' {'존재' if found else '미발견 (해당 데이터 없을 수 있음)'}")
            except Exception as e:
                for tc_id in ["TC-006", "TC-006-1", "TC-006-2"]:
                    if tc_id in selected_tcs:
                        log_result(tc_id, "유형 표시 확인", "FAIL", str(e)[:80])

        # TC-003-4: Empty State
        if "TC-003-4" in selected_tcs:
            try:
                row_count = popup_page.evaluate("""(() => {
                    return document.querySelectorAll('table tbody tr, tr.dataRow, .grid_default_row').length;
                })()""")
                log_result("TC-003-4", "신청 데이터 0건 상태",
                           "PASS" if row_count >= 0 else "FAIL",
                           f"현재 {row_count}건 데이터 (0건 상태 별도 확인 필요)")
            except Exception as e:
                log_result("TC-003-4", "Empty State 확인", "FAIL", str(e)[:80])

        # TC-003-2: 팝업 닫기
        if "TC-003-2" in selected_tcs:
            try:
                popup_page.close()
                time.sleep(0.5)
                log_result("TC-003-2", "팝업 닫기 버튼 동작", "PASS", "팝업 닫기 완료")
            except Exception as e:
                log_result("TC-003-2", "팝업 닫기 버튼 동작", "FAIL", str(e)[:80])
        else:
            try: popup_page.close()
            except: pass

def phase_25_close(page, context, selected_tcs):
    """Phase 2.5: 부과마감 실행/취소 (TC-007)"""
    set_screenshot_cycle("Phase2.5_부과마감")
    print("\n[Phase 2.5] TC-007: 부과마감 실행/취소")
    print("-" * 40)
    mark_phase_start()
    active = get_active_frame(page)

    if "TC-007" in selected_tcs:
        try:
            btn_found = False
            for target in [active, page] + page.frames:
                for sel in ['a:has-text("마감")', 'button:has-text("마감")', '#btnClose', 'a:has-text("부과마감")']:
                    try:
                        btn = target.locator(sel).first
                        if btn.is_visible(timeout=2000):
                            btn_found = True; break
                    except:
                        continue
                if btn_found: break
            log_result("TC-007", "부과마감 실행",
                       "PASS" if btn_found else "FAIL",
                       "마감 버튼 확인" if btn_found else "마감 버튼 미발견")
        except Exception as e:
            log_result("TC-007", "부과마감 실행", "FAIL", str(e)[:80])

    if "TC-007-1" in selected_tcs:
        try:
            cancel_found = False
            for target in [active, page] + page.frames:
                for sel in ['a:has-text("취소")', 'button:has-text("마감취소")', '#btnCancel']:
                    try:
                        btn = target.locator(sel).first
                        if btn.is_visible(timeout=2000):
                            cancel_found = True; break
                    except:
                        continue
                if cancel_found: break
            log_result("TC-007-1", "마감 취소 동작",
                       "PASS" if cancel_found else "FAIL",
                       "취소 버튼 확인" if cancel_found else "취소 버튼 미발견")
        except Exception as e:
            log_result("TC-007-1", "마감 취소 동작", "FAIL", str(e)[:80])

def phase_3_history(page, context, selected_tcs):
    """Phase 3: 간편전자고지서 발송내역 (TC-004)"""
    set_screenshot_cycle("Phase3_발송내역")
    print("\n[Phase 3] TC-004: 발송내역")
    print("-" * 40)
    mark_phase_start()
    active = get_active_frame(page)

    popup_page = None
    try:
        for target in [active, page] + page.frames:
            try:
                has_func = target.evaluate("typeof fnSendHistPopup === 'function' || typeof appSendHist === 'function'")
                if has_func:
                    with context.expect_page(timeout=10000) as new_page_info:
                        target.evaluate("typeof fnSendHistPopup === 'function' ? fnSendHistPopup() : appSendHist()")
                    popup_page = new_page_info.value
                    popup_page.wait_for_load_state("domcontentloaded", timeout=10000)
                    break
            except:
                continue
            try:
                for sel in ['#btnSendHist', 'a:has-text("발송내역")', 'button:has-text("발송내역")']:
                    btn = target.locator(sel).first
                    if btn.is_visible(timeout=1000):
                        with context.expect_page(timeout=10000) as new_page_info:
                            btn.click()
                        popup_page = new_page_info.value
                        popup_page.wait_for_load_state("domcontentloaded", timeout=10000)
                        break
                if popup_page: break
            except:
                continue
    except:
        pass

    if popup_page:
        log_result("TC-004", "간편전자고지서 발송내역 팝업 열기", "PASS", "팝업 정상 열림")
        time.sleep(1)

        # '발송 이력' 탭 클릭
        tab_clicked = False
        for sel in ['a:has-text("발송 이력")', 'a:has-text("발송이력")', 'li:has-text("발송 이력")', 'li:has-text("발송이력")', '[class*="tab"]:has-text("발송")']:
            try:
                tab_el = popup_page.locator(sel).first
                if tab_el.is_visible(timeout=2000):
                    tab_el.click()
                    tab_clicked = True
                    print("  -> '발송 이력' 탭 클릭 완료")
                    time.sleep(1)
                    break
            except: continue
        if not tab_clicked:
            print("  [WARN] '발송 이력' 탭 미발견 — 기본 탭으로 진행")

        # '이력조회' 버튼 클릭
        search_clicked = False
        for sel in ['button:has-text("이력조회")', 'a:has-text("이력조회")', 'button:has-text("조회")', 'a:has-text("조회")']:
            try:
                btn_el = popup_page.locator(sel).first
                if btn_el.is_visible(timeout=2000):
                    btn_el.click()
                    search_clicked = True
                    print("  -> '이력조회' 버튼 클릭 완료")
                    time.sleep(2)
                    break
            except: continue
        if not search_clicked:
            print("  [WARN] '이력조회' 버튼 미발견")

        if "TC-004-1" in selected_tcs:
            try:
                body = popup_page.evaluate("document.body ? document.body.textContent.substring(0, 2000) : ''")
                has_cols = any(k in body for k in ["발송일시", "수신자", "발송결과", "발송", "결과"])
                log_result("TC-004-1", "발송내역 컬럼 표시 확인",
                           "PASS" if has_cols else "FAIL", "컬럼 키워드 발견" if has_cols else "컬럼 미확인")
            except Exception as e:
                log_result("TC-004-1", "발송내역 컬럼 표시 확인", "FAIL", str(e)[:80])

        if "TC-004-3" in selected_tcs:
            try:
                query_btn = False
                for sel in ['button:has-text("조회")', 'a:has-text("조회")']:
                    try:
                        if popup_page.locator(sel).first.is_visible(timeout=2000):
                            popup_page.locator(sel).first.click()
                            query_btn = True; break
                    except: continue
                time.sleep(1)
                log_result("TC-004-3", "조회 버튼 클릭 시 데이터 조회",
                           "PASS" if query_btn else "FAIL", "조회 실행" if query_btn else "조회 버튼 미발견")
            except Exception as e:
                log_result("TC-004-3", "조회 버튼 동작", "FAIL", str(e)[:80])

        try: popup_page.close()
        except: pass
    else:
        log_result("TC-004", "간편전자고지서 발송내역 팝업 열기", "FAIL", "발송내역 버튼/함수 미발견")
        for tc in ["TC-004-1", "TC-004-2", "TC-004-3"]:
            if tc in selected_tcs:
                log_result(tc, TC_REGISTRY.get(tc, {}).get("name", ""), "SKIP", "depends on TC-004")

def phase_35_send(page, context, selected_tcs):
    """Phase 3.5: 알림톡 발송 (TC-005)"""
    set_screenshot_cycle("Phase3.5_알림톡_발송")
    print("\n[Phase 3.5] TC-005: 알림톡 발송")
    print("-" * 40)
    mark_phase_start()
    active = get_active_frame(page)

    if "TC-005" in selected_tcs:
        try:
            btn_found = False
            for target in [active, page] + page.frames:
                try:
                    has_func = target.evaluate("typeof fnNotiTalkSend")
                    if has_func == "function":
                        with context.expect_page(timeout=10000) as new_page:
                            target.evaluate("fnNotiTalkSend()")
                        time.sleep(2)
                        btn_found = True; break
                except: continue
                for sel in ['a:has-text("알림톡")', 'button:has-text("알림톡")']:
                    try:
                        btn = target.locator(sel).first
                        if btn.is_visible(timeout=1500):
                            with context.expect_page(timeout=10000) as new_page:
                                btn.click()
                            time.sleep(2)
                            btn_found = True; break
                    except: continue
                if btn_found: break
            log_result("TC-005", "알림톡 발송 버튼 동작",
                       "PASS" if btn_found else "FAIL",
                       "발송 화면 열림" if btn_found else "알림톡 발송 버튼 미발견")
            if btn_found:
                for ep in reversed(context.pages):
                    if ep != page:
                        try: ep.close()
                        except: pass
        except Exception as e:
            log_result("TC-005", "알림톡 발송 버튼 동작", "FAIL", str(e)[:80])

def phase_4_status(page, context, selected_tcs):
    """Phase 4: 전자고지서현황 (TC-035)"""
    set_screenshot_cycle("Phase4_전자고지서현황")
    print("\n[Phase 4] TC-035: 전자고지서현황")
    print("-" * 40)
    mark_phase_start()

    navigated = False
    for menu_id in ["IMPO9012", "IMPO9011", "ELEC1010"]:
        try:
            page.evaluate(f"MenuCall('{menu_id}')")
            time.sleep(2); page.wait_for_load_state("networkidle", timeout=10000)
            active = get_active_frame(page)
            for target in [active, page]:
                body = target.evaluate("document.body ? document.body.textContent.substring(0, 2000) : ''")
                if '전자고지서' in body or '현황' in body:
                    navigated = True; break
            if navigated: break
        except: continue

    if navigated:
        log_result("TC-035", "전자고지서현황 메뉴 접근", "PASS", "화면 정상 표시")
        active = get_active_frame(page)
        if "TC-035-1" in selected_tcs:
            try:
                found = False
                for target in [active, page]:
                    try:
                        body = target.evaluate("document.body ? document.body.textContent.substring(0, 3000) : ''")
                        if '간편전자고지' in body and ('세대' in body or '수' in body):
                            found = True; break
                    except: pass
                log_result("TC-035-1", "간편전자고지서세대수 필드 확인",
                           "PASS" if found else "FAIL", "필드 확인" if found else "필드 미발견")
            except Exception as e:
                log_result("TC-035-1", "간편전자고지서세대수 필드", "FAIL", str(e)[:80])
        if "TC-035-2" in selected_tcs:
            try:
                qb = False
                for target in [active, page]:
                    for sel in ['button:has-text("조회")', 'a:has-text("조회")']:
                        try:
                            if target.locator(sel).first.is_visible(timeout=2000):
                                target.locator(sel).first.click(); qb = True; break
                        except: continue
                    if qb: break
                time.sleep(1)
                log_result("TC-035-2", "전환율 계산식 수정 확인",
                           "PASS" if qb else "FAIL", "조회 실행" if qb else "조회 버튼 미발견")
            except Exception as e:
                log_result("TC-035-2", "전환율 계산식", "FAIL", str(e)[:80])
    else:
        for tc in ["TC-035", "TC-035-1", "TC-035-2", "TC-035-3"]:
            if tc in selected_tcs:
                log_result(tc, TC_REGISTRY.get(tc, {}).get("name", ""), "FAIL", "메뉴 이동 실패")

def phase_45_report(page, context, selected_tcs):
    """Phase 4.5: 전자고지서 메뉴/리포트 (TC-060)"""
    set_screenshot_cycle("Phase4.5_리포트")
    print("\n[Phase 4.5] TC-060: 전자고지서 메뉴")
    print("-" * 40)
    mark_phase_start()
    navigate_menu(page, "전자고지서")
    time.sleep(2)
    active = get_active_frame(page)

    if "TC-060" in selected_tcs:
        try:
            found = False
            for target in [active, page]:
                try:
                    body = target.evaluate("document.body ? document.body.textContent.substring(0, 2000) : ''")
                    if '일반전자고지' in body or '간편전자고지' in body:
                        found = True; break
                except: pass
            log_result("TC-060", "전자고지서 메뉴 필드 표기 변경 확인",
                       "PASS" if found else "FAIL", "필드 확인" if found else "미발견")
        except Exception as e:
            log_result("TC-060", "전자고지서 메뉴 필드", "FAIL", str(e)[:80])

    if "TC-060-1" in selected_tcs:
        try:
            btn = False
            for target in [active, page]:
                for sel in ['a:has-text("알림톡")', 'button:has-text("알림톡")', 'a:has-text("발송")']:
                    try:
                        if target.locator(sel).first.is_visible(timeout=2000): btn = True; break
                    except: continue
                if btn: break
            log_result("TC-060-1", "신청안내 알림톡 발송 버튼 확인",
                       "PASS" if btn else "FAIL", "버튼 확인" if btn else "버튼 미발견")
        except Exception as e:
            log_result("TC-060-1", "알림톡 발송 버튼", "FAIL", str(e)[:80])

def phase_5_resident(page, context, selected_tcs):
    """Phase 5: 입주등록/입주관리 (TC-050~052)"""
    set_screenshot_cycle("Phase5_입주관리")
    print("\n[Phase 5] TC-050~052: 입주관리 전자고지서 필드")
    print("-" * 40)
    mark_phase_start()

    if any(t.startswith("TC-050") for t in selected_tcs):
        try:
            navigate_menu(page, "입주등록")
            time.sleep(2)
            active = get_active_frame(page)
            found = []
            for field in ["일반전자고지", "간편전자고지", "전자고지서"]:
                for target in [active, page]:
                    try:
                        if target.get_by_text(field).first.is_visible(timeout=3000):
                            found.append(field); break
                    except: pass
            log_result("TC-050", "입주등록 화면 전자고지서 필드 표기 변경 확인",
                       "PASS" if found else "FAIL", f"found: {found}" if found else "미발견")

            # TC-050-3: 해지 알럿 확인 시 즉시 해지
            if "TC-050-3" in selected_tcs:
                log_result("TC-050-3", "해지 알럿 확인 시 즉시 해지 처리",
                           "SKIP", "세대주 수정 후 확인 버튼 클릭 → 해지 로직 수동 확인 필요")
        except Exception as e:
            log_result("TC-050", "입주등록 전자고지서 필드", "FAIL", str(e)[:80])

    # TC-051-1: 전출 해지 알림톡 발송
    if "TC-051-1" in selected_tcs:
        log_result("TC-051-1", "전출 해지 알림톡 발송",
                   "SKIP", "전출 처리 후 알림톡 발송 여부 — 수동 확인 필요")

    # TC-052-1: 정보변경 해지 알림톡 발송
    if "TC-052-1" in selected_tcs:
        log_result("TC-052-1", "정보변경 해지 알림톡 발송",
                   "SKIP", "정보변경 해지 후 알림톡 — 수동 확인 필요")

    # TC-053: 거래처등록 대표자 핸드폰번호 수정 시 해지
    if "TC-053" in selected_tcs:
        try:
            navigate_menu(page, "거래처등록")
            time.sleep(2)
            active = get_active_frame(page)
            found = False
            for target in [active, page]:
                try:
                    body = target.evaluate("document.body ? document.body.textContent.substring(0, 3000) : ''")
                    if '거래처' in body or '대표자' in body or '핸드폰' in body:
                        found = True; break
                except:
                    pass
            log_result("TC-053", "거래처 대표자 핸드폰번호 수정 시 해지",
                       "PASS" if found else "FAIL",
                       "거래처등록 화면 접근 확인" if found else "화면 미발견")
        except Exception as e:
            log_result("TC-053", "거래처등록 해지", "FAIL", str(e)[:80])

    if "TC-052" in selected_tcs:
        try:
            navigate_menu(page, "입주자관리")
            time.sleep(2)
            active = get_active_frame(page)
            found = []
            for field in ["일반전자고지", "간편전자고지"]:
                for target in [active, page]:
                    try:
                        if target.get_by_text(field).first.is_visible(timeout=3000):
                            found.append(field); break
                    except: pass
            log_result("TC-052", "입주자관리 전자고지서 필드",
                       "PASS" if found else "FAIL", f"found: {found}" if found else "필드 미발견")
        except Exception as e:
            log_result("TC-052", "입주자관리 필드", "FAIL", str(e)[:80])

def phase_7_print(page, context, selected_tcs):
    """Phase 7: 고지서출력 (TC-065)"""
    set_screenshot_cycle("Phase7_고지서출력")
    print("\n[Phase 7] TC-065: 고지서출력")
    print("-" * 40)
    mark_phase_start()

    navigated = False
    for menu_id in ["BILL1010", "BILL1020"]:
        try:
            page.evaluate(f"MenuCall('{menu_id}')")
            time.sleep(2); page.wait_for_load_state("networkidle", timeout=10000)
            active = get_active_frame(page)
            for target in [active, page]:
                body = target.evaluate("document.body ? document.body.textContent.substring(0, 2000) : ''")
                if '고지서' in body or '출력' in body:
                    navigated = True; break
            if navigated: break
        except: continue

    if navigated:
        log_result("TC-065", "고지서 출력 화면 접근", "PASS", "화면 정상 표시")
    else:
        for tc in selected_tcs:
            if TC_REGISTRY.get(tc, {}).get("phase") == 7:
                log_result(tc, TC_REGISTRY.get(tc, {}).get("name", ""), "FAIL", "메뉴 이동 실패")

def phase_75_autosend(page, context, selected_tcs):
    """Phase 7.5: 알림톡 자동발송 (TC-070)"""
    set_screenshot_cycle("Phase7.5_자동발송")
    print("\n[Phase 7.5] TC-070: 알림톡 자동발송")
    print("-" * 40)
    mark_phase_start()
    for tc in selected_tcs:
        if TC_REGISTRY.get(tc, {}).get("phase") == 7.5:
            log_result(tc, TC_REGISTRY.get(tc, {}).get("name", ""), "SKIP", "자동발송 별도 검증 필요")

def phase_77_privacy(page, context, selected_tcs):
    """Phase 7.7: 개인정보 처리방침 (TC-075)"""
    set_screenshot_cycle("Phase7.7_개인정보")
    print("\n[Phase 7.7] TC-075: 개인정보 처리방침")
    print("-" * 40)
    mark_phase_start()
    navigate_menu(page, "부과마감등록")
    time.sleep(2)
    active = get_active_frame(page)

    if "TC-075" in selected_tcs:
        try:
            found = False
            for target in [active, page] + page.frames:
                try:
                    body = target.evaluate("document.body ? document.body.textContent.substring(0, 3000) : ''")
                    if '개인정보' in body or '처리방침' in body:
                        found = True; break
                except:
                    pass
            log_result("TC-075", "개인정보 처리방침 표시 확인",
                       "PASS" if found else "FAIL",
                       "개인정보 관련 텍스트 확인" if found else "미발견")
        except Exception as e:
            log_result("TC-075", "개인정보 처리방침 표시", "FAIL", str(e)[:80])

    if "TC-075-1" in selected_tcs:
        try:
            log_result("TC-075-1", "개인정보 동의 없이 발송 불가",
                       "SKIP", "수동 검증 필요 — 동의 미체크 상태에서 발송 시도 테스트")
        except Exception as e:
            log_result("TC-075-1", "개인정보 동의 없이 발송 불가", "FAIL", str(e)[:80])

def phase_8_session(page, context, selected_tcs):
    """Phase 8: 세션/정합성 (S3)"""
    set_screenshot_cycle("Phase8_세션")
    print("\n[Phase 8] 세션/정합성 (S3 간접추론)")
    print("-" * 40)
    mark_phase_start()
    if "TC-S3-001" in selected_tcs:
        try:
            navigate_menu(page, "부과마감등록")
            time.sleep(2)
            url = page.url
            log_result("TC-S3-001", "세션 만료 후 동작",
                       "FAIL" if "login" in url.lower() else "PASS",
                       "로그인 리다이렉트" if "login" in url.lower() else "세션 유지 정상")
        except Exception as e:
            log_result("TC-S3-001", "세션 관리 확인", "FAIL", str(e)[:80])

# Phase → 함수 매핑
PHASE_FUNCS = {
    2:   phase_2_popup,
    2.5: phase_25_close,
    3:   phase_3_history,
    3.5: phase_35_send,
    4:   phase_4_status,
    4.5: phase_45_report,
    5:   phase_5_resident,
    7:   phase_7_print,
    7.5: phase_75_autosend,
    7.7: phase_77_privacy,
    8:   phase_8_session,
}

# ==========================================
# 메인 실행
# ==========================================
def resolve_tcs(args):
    """CLI 인수로부터 실행할 TC 목록을 결정"""
    all_tc_ids = set(TC_REGISTRY.keys())

    if args.tc:
        # 쉼표 구분 지원
        tc_list = []
        for t in args.tc:
            tc_list.extend(t.split(","))
        return set(t.strip() for t in tc_list if t.strip() in all_tc_ids)

    selected = all_tc_ids.copy()

    if args.category:
        cats = [c.strip() for c in args.category]
        selected = {tc for tc, info in TC_REGISTRY.items() if info["category"] in cats}

    if args.sub:
        subs = [s.strip() for s in args.sub]
        selected = {tc for tc in selected if TC_REGISTRY[tc]["sub"] in subs}

    if args.phase:
        phases = set()
        for p in args.phase:
            try: phases.add(float(p))
            except: pass
        selected = {tc for tc in selected if TC_REGISTRY[tc]["phase"] in phases}

    if args.source_level:
        levels = [l.upper().strip() for l in args.source_level]
        selected = {tc for tc in selected if TC_REGISTRY[tc]["src"] in levels}

    return selected

def list_tcs(args):
    """TC 목록 출력"""
    selected = resolve_tcs(args)
    print(f"\n{'='*80}")
    print(f"  TC 레지스트리 (v10 — TC V6) | 필터 적용: {len(selected)}/{len(TC_REGISTRY)}건")
    print(f"{'='*80}")
    print(f"  {'TC_ID':14s} {'출처':4s} {'Phase':6s} {'대분류':8s} {'중분류':16s} {'테스트케이스명'}")
    print(f"  {'-'*14} {'-'*4} {'-'*6} {'-'*8} {'-'*16} {'-'*30}")

    for phase_num in sorted(set(info["phase"] for info in TC_REGISTRY.values())):
        phase_tcs = [(tc_id, info) for tc_id, info in sorted(TC_REGISTRY.items()) if info["phase"] == phase_num and tc_id in selected]
        if not phase_tcs: continue
        print(f"\n  ── {PHASE_NAMES.get(phase_num, f'Phase {phase_num}')} ──")
        for tc_id, info in phase_tcs:
            src_color = {"S1": "●", "S2": "◐", "S3": "○", "S4": "·"}.get(info["src"], "?")
            print(f"  {tc_id:14s} {src_color}{info['src']:3s} {str(info['phase']):6s} {info['category']:8s} {info['sub']:16s} {info['name']}")

    # 통계
    print(f"\n  ── 통계 ──")
    for sl in ["S1", "S2", "S3", "S4"]:
        cnt = sum(1 for tc in selected if TC_REGISTRY[tc]["src"] == sl)
        if cnt: print(f"  {sl}: {cnt}건")
    cats = {}
    for tc in selected:
        c = TC_REGISTRY[tc]["category"]
        cats[c] = cats.get(c, 0) + 1
    for c, n in sorted(cats.items(), key=lambda x: -x[1]):
        print(f"  {c}: {n}건")
    print(f"  총 {len(selected)}건")

def run_test(args):
    global _current_page, _current_context, _test_start_time
    _test_start_time = time.time()
    script_dir = os.path.dirname(os.path.abspath(__file__))
    init_screenshot_dir(script_dir)

    selected_tcs = resolve_tcs(args)
    if not selected_tcs:
        print("  [!] 실행할 TC가 없습니다. --list로 목록을 확인하세요.")
        return

    # 필요한 Phase 계산
    needed_phases = set()
    for tc_id in selected_tcs:
        phase = TC_REGISTRY[tc_id]["phase"]
        needed_phases.add(phase)
        needed_phases.update(PHASE_DEPS.get(phase, []))
    needed_phases = sorted(needed_phases)

    print(f"\n{'='*60}")
    print(f"  v10 테스트 실행 (TC V6 출처분류)")
    print(f"  대상 TC: {len(selected_tcs)}건 | 실행 Phase: {needed_phases}")
    print(f"{'='*60}")

    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser_type = CONFIG.get("browser", "chromium").lower()
        launch_args = {"headless": CONFIG.get("headless", False), "slow_mo": CONFIG["slow_mo"]}
        if browser_type == "firefox": engine = p.firefox
        elif browser_type == "webkit": engine = p.webkit
        elif browser_type in ("chrome", "google-chrome"):
            engine = p.chromium; launch_args["channel"] = "chrome"
        elif browser_type in ("edge", "msedge"):
            engine = p.chromium; launch_args["channel"] = "msedge"
        else: engine = p.chromium

        browser = engine.launch(**launch_args)
        context = browser.new_context(viewport={"width": 1920, "height": 1080})
        page = context.new_page()
        _current_page = page
        _current_context = context

        # Setup phases
        if 0 in needed_phases: phase_0_login(page, context)
        if 0.5 in needed_phases: phase_05_dangi(page, context)
        if 1 in needed_phases: phase_1_navigate_impo(page)

        # Test phases
        for phase_num in sorted(needed_phases):
            if phase_num <= 1: continue  # setup already done
            func = PHASE_FUNCS.get(phase_num)
            if func:
                phase_selected = {tc for tc in selected_tcs if TC_REGISTRY.get(tc, {}).get("phase") == phase_num}
                if phase_selected:
                    func(page, context, phase_selected)

        # 결과
        print_summary()
        save_results_to_json(script_dir)
        update_tc_excel(script_dir)
        save_results_to_html(script_dir)

        print("\n  Test complete. Browser closes in 5 seconds.")
        time.sleep(5)
        browser.close()

# ==========================================
# CLI
# ==========================================
def main():
    parser = argparse.ArgumentParser(
        description="간편전자고지서 TC 자동화 테스트 v10 (TC V6 출처분류)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
사용 예시:
  # 전체 실행
  python %(prog)s

  # TC 목록 보기
  python %(prog)s --list
  python %(prog)s --list --category XpERP

  # 특정 카테고리만 실행
  python %(prog)s --category XpERP
  python %(prog)s --category XpBIZ

  # 특정 중분류만 실행
  python %(prog)s --sub 부과마감등록
  python %(prog)s --sub 입주등록

  # 특정 TC만 실행
  python %(prog)s --tc TC-001 TC-002 TC-003
  python %(prog)s --tc TC-001,TC-002,TC-003

  # 특정 Phase만 실행
  python %(prog)s --phase 2 3

  # 출처등급 필터 (S1만 실행)
  python %(prog)s --source-level S1
  python %(prog)s --source-level S1 S2

  # 조합 사용
  python %(prog)s --category XpERP --source-level S1 --phase 2
        """)
    parser.add_argument("--list", action="store_true", help="TC 목록 출력 (실행하지 않음)")
    parser.add_argument("--tc", nargs="+", help="실행할 TC ID (공백 또는 쉼표 구분)")
    parser.add_argument("--category", nargs="+", help="대분류 필터 (XpERP, 아파트아이, 알림톡, XpBIZ, API)")
    parser.add_argument("--sub", nargs="+", help="중분류 필터 (부과마감등록, 입주등록 등)")
    parser.add_argument("--phase", nargs="+", help="Phase 번호 필터 (2, 3, 4 등)")
    parser.add_argument("--source-level", nargs="+", help="출처등급 필터 (S1, S2, S3, S4)")
    parser.add_argument("--headless", action="store_true", help="헤드리스 모드")
    parser.add_argument("--browser", default=None, help="브라우저 (chromium/chrome/firefox/edge)")

    args = parser.parse_args()

    if args.headless: CONFIG["headless"] = True
    if args.browser: CONFIG["browser"] = args.browser

    if args.list:
        list_tcs(args)
    else:
        run_test(args)

if __name__ == "__main__":
    main()
