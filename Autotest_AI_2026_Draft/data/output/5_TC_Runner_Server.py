"""
TC Runner 웹서버 — subprocess 기반 경량 HTTP 서버
Python 내장 모듈만 사용 (추가 의존성 없음)

실행: python 5_TC_Runner_Server.py
브라우저: http://localhost:8089
"""
import http.server
import json
import os
import re
import signal
import subprocess
import sys
import threading
import time
from datetime import datetime
from urllib.parse import parse_qs

# ==========================================
# 설정
# ==========================================
PORT = 8089
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SCRIPT = "3_Run_XpERP_TC_Draft_Test_v10.py"
RESULT_BASE_DIR = os.path.join(SCRIPT_DIR, "TestResult")


def _latest_result_dir():
    """TestResult/ 내 가장 최신 타임스탬프 폴더 반환"""
    if not os.path.isdir(RESULT_BASE_DIR):
        return None
    dirs = sorted([d for d in os.listdir(RESULT_BASE_DIR)
                   if os.path.isdir(os.path.join(RESULT_BASE_DIR, d))], reverse=True)
    return os.path.join(RESULT_BASE_DIR, dirs[0]) if dirs else None


def _result_json_path():
    d = _latest_result_dir()
    return os.path.join(d, "TC_Draft_Test_Result.json") if d else None


def _report_html_path():
    d = _latest_result_dir()
    return os.path.join(d, "TC_Draft_Test_Result.html") if d else None
UI_HTML = os.path.join(SCRIPT_DIR, "4_TC_Runner_UI.html")


def get_available_scripts():
    """output 디렉토리에서 실행 가능한 TC 스크립트 목록 반환"""
    import glob
    pattern = os.path.join(SCRIPT_DIR, "3_Run*TC*Test*.py")
    scripts = []
    for filepath in sorted(glob.glob(pattern)):
        name = os.path.basename(filepath)
        scripts.append({"filename": name, "path": filepath})
    # 기본 스크립트를 맨 앞으로
    scripts.sort(key=lambda s: (0 if s["filename"] == DEFAULT_SCRIPT else 1, s["filename"]))
    return scripts


def get_available_files():
    """output 디렉토리에서 매핑 탭에 필요한 파일 목록 반환 (json/pdf, xlsx, py)"""
    import glob
    files = []
    # UID 문서 (JSON 메뉴트리 설정 또는 PDF)
    for filepath in sorted(glob.glob(os.path.join(SCRIPT_DIR, "uid_menu_tree*.json"))):
        name = os.path.basename(filepath)
        files.append({"filename": name, "type": "uid"})
    # input_docs 폴더의 PDF도 포함
    input_docs = os.path.join(os.path.dirname(SCRIPT_DIR), "input_docs")
    if os.path.isdir(input_docs):
        for filepath in sorted(glob.glob(os.path.join(input_docs, "*.pdf"))):
            name = os.path.basename(filepath)
            files.append({"filename": "input_docs/" + name, "type": "uid"})
    # Excel 파일 (TC 문서) — 임시파일(~$) 제외
    for ext in ("*.xlsx", "*.xls"):
        for filepath in sorted(glob.glob(os.path.join(SCRIPT_DIR, ext))):
            name = os.path.basename(filepath)
            if name.startswith("~$"):
                continue
            files.append({"filename": name, "type": "excel"})
    # Python 스크립트 파일
    for filepath in sorted(glob.glob(os.path.join(SCRIPT_DIR, "*.py"))):
        name = os.path.basename(filepath)
        if name.startswith("3_Run") and "TC" in name and "Test" in name:
            files.append({"filename": name, "type": "script"})
    return files

# ==========================================
# 프로세스 관리
# ==========================================
class ProcessManager:
    """테스트 프로세스 관리"""
    def __init__(self):
        self.process = None
        self.log_lines = []
        self.is_running = False
        self.started_at = None
        self.lock = threading.Lock()

    def start(self, config=None, script=None):
        """테스트 스크립트를 subprocess로 실행"""
        with self.lock:
            if self.is_running:
                return {"ok": False, "error": "이미 실행 중입니다."}

            self.log_lines = []
            self.is_running = True
            self.started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # 실행할 스크립트 결정
        if script:
            target_script = os.path.join(SCRIPT_DIR, script)
            if not os.path.exists(target_script):
                with self.lock:
                    self.is_running = False
                return {"ok": False, "error": f"스크립트를 찾을 수 없습니다: {script}"}
        else:
            target_script = os.path.join(SCRIPT_DIR, DEFAULT_SCRIPT)

        self.current_script = os.path.basename(target_script)

        # 설정값을 환경변수로 전달 (스크립트 수정 불필요)
        env = os.environ.copy()
        if config:
            env["TC_URL"] = config.get("url", "")
            env["TC_USER_ID"] = config.get("user_id", "")
            env["TC_USER_PW"] = config.get("user_pw", "")
            env["TC_DANGI_CODE"] = config.get("dangi_code", "")
            env["TC_SLOW_MO"] = str(config.get("slow_mo", 300))
            env["TC_BROWSER"] = config.get("browser", "chromium")
            env["TC_HEADLESS"] = "1" if config.get("headless") else "0"
            env["TC_SCREENSHOT"] = "1" if config.get("screenshot", True) else "0"

        def _run():
            try:
                self.process = subprocess.Popen(
                    [sys.executable, target_script],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    bufsize=1,
                    cwd=SCRIPT_DIR,
                    env=env,
                )
                # 실시간 로그 수집
                for line in self.process.stdout:
                    with self.lock:
                        self.log_lines.append(line.rstrip("\n"))
                        # 최대 2000줄 유지
                        if len(self.log_lines) > 2000:
                            self.log_lines = self.log_lines[-1500:]

                self.process.wait()
            except Exception as e:
                with self.lock:
                    self.log_lines.append(f"[ERROR] {e}")
            finally:
                with self.lock:
                    self.is_running = False
                    self.process = None

        thread = threading.Thread(target=_run, daemon=True)
        thread.start()
        return {"ok": True, "message": "테스트 시작됨"}

    def stop(self):
        """실행 중인 테스트 중지"""
        with self.lock:
            if not self.is_running or not self.process:
                return {"ok": False, "error": "실행 중인 테스트가 없습니다."}
            try:
                self.process.terminate()
                # 3초 후에도 안 죽으면 강제 종료
                try:
                    self.process.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    self.process.kill()
                self.log_lines.append("[SYSTEM] 테스트가 사용자에 의해 중지되었습니다.")
                self.is_running = False
                return {"ok": True, "message": "테스트 중지됨"}
            except Exception as e:
                return {"ok": False, "error": str(e)}

    def get_status(self):
        """현재 상태 반환"""
        with self.lock:
            current_tc = None
            if self.is_running:
                # 로그를 역순 탐색하여 가장 최근 TC_ID 추출
                for line in reversed(self.log_lines):
                    m = re.search(r'\[(TC-\d{3}(?:-\d+)?)\]', line)
                    if m:
                        current_tc = m.group(1)
                        break
            return {
                "is_running": self.is_running,
                "started_at": self.started_at,
                "log_count": len(self.log_lines),
                "current_script": getattr(self, 'current_script', None),
                "current_tc": current_tc,
            }

    def get_logs(self, since=0):
        """since 이후의 로그 반환"""
        with self.lock:
            return self.log_lines[since:]

    def get_results(self):
        """결과 JSON 파일 읽기 (최신 TestResult 폴더)"""
        path = _result_json_path()
        if not path or not os.path.exists(path):
            return None
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            return None

    def reset(self):
        """TC Runner UI 화면 초기화 (파일은 유지, 메모리만 클리어)"""
        with self.lock:
            if self.is_running:
                return {"ok": False, "error": "테스트 실행 중에는 초기화할 수 없습니다."}

            # 메모리 로그만 클리어 (파일은 유지)
            self.log_lines = []
            self.started_at = None

            return {"ok": True, "message": "화면 초기화 완료"}


pm = ProcessManager()


# ==========================================
# 메뉴트리 매핑 분석
# ==========================================
def analyze_mapping(data):
    """UID 문서(JSON) + TC Excel + Script 파일로 UID 메뉴트리 기반 TC 매핑 생성"""
    uid_file = data.get("uid_file", "")
    tc_file = data.get("tc_file", "")
    script_file = data.get("script_file", "")

    result = {"ok": False, "systems": [], "tc_list": [], "script_tcs": [], "stats": {}}

    # 1) UID 메뉴트리 JSON 로드
    uid_tree = None
    if uid_file and uid_file.endswith(".json"):
        uid_path = os.path.join(SCRIPT_DIR, uid_file)
        if os.path.exists(uid_path):
            try:
                with open(uid_path, "r", encoding="utf-8") as f:
                    uid_tree = json.load(f)
            except Exception as e:
                result["error"] = f"UID JSON 파싱 오류: {e}"
                return result

    if not uid_tree:
        result["error"] = "UID 문서를 선택해 주세요. (uid_menu_tree.json)"
        return result

    # 2) TC Excel 파싱
    tc_list = []
    if tc_file:
        tc_path = os.path.join(SCRIPT_DIR, tc_file)
        if os.path.exists(tc_path):
            try:
                from openpyxl import load_workbook
                wb = load_workbook(tc_path, data_only=True)
                ws = wb.worksheets[0]
                for r in range(5, ws.max_row + 1):
                    tc_id = ws.cell(row=r, column=2).value
                    if not tc_id or not str(tc_id).startswith("TC-"):
                        continue
                    tc_list.append({
                        "tc_id": str(tc_id),
                        "system": str(ws.cell(row=r, column=3).value or ""),
                        "category": str(ws.cell(row=r, column=4).value or ""),
                        "sub_category": str(ws.cell(row=r, column=5).value or ""),
                        "tc_name": str(ws.cell(row=r, column=6).value or ""),
                        "auto": str(ws.cell(row=r, column=11).value or "N"),
                    })
                wb.close()
            except Exception as e:
                result["error"] = f"Excel 파싱 오류: {e}"
                return result

    # 3) Script 파싱 — log_result 호출에서 TC ID 추출
    script_tcs = []
    if script_file:
        script_path = os.path.join(SCRIPT_DIR, script_file)
        if os.path.exists(script_path):
            try:
                import re
                with open(script_path, "r", encoding="utf-8") as f:
                    content = f.read()
                pattern = r'log_result\(\s*["\']([^"\']+)["\']'
                matches = re.findall(pattern, content)
                script_tcs = sorted(set(matches))
            except Exception as e:
                result["error"] = f"스크립트 파싱 오류: {e}"

    # 4) TC를 시스템별로 그룹핑
    tc_by_system = {}
    for tc in tc_list:
        sys_name = tc["system"] or "기타"
        tc_by_system.setdefault(sys_name, []).append(tc)

    # 5) UID 트리에 TC 매핑 (sub_category / category 기반 정확 매칭)
    def match_tcs_to_node(menu, sys_tcs, script_set, matched_ids):
        """TC를 sub_category 또는 category로 정확 매칭"""
        matched = []
        # tc_match: sub_category 값과 매칭
        sub_matches = menu.get("tc_match", [])
        # tc_match_category: category 값과 매칭
        cat_match = menu.get("tc_match_category", "")

        for tc in sys_tcs:
            if tc["tc_id"] in matched_ids:
                continue  # 이미 매핑된 TC 스킵
            sub = tc["sub_category"].strip()
            cat = tc["category"].strip()
            hit = False
            if sub_matches and sub in sub_matches:
                hit = True
            elif cat_match and cat == cat_match:
                hit = True
            if hit:
                matched.append(tc)
                matched_ids.add(tc["tc_id"])

        return [{
            "tc_id": t["tc_id"],
            "tc_name": t["tc_name"],
            "auto": t["auto"],
            "in_script": t["tc_id"] in script_set,
        } for t in matched]

    def build_node(menu, sys_tcs, script_set, matched_ids):
        """재귀적으로 UID 트리 노드를 빌드하며 TC 매핑"""
        node = {
            "name": menu.get("name", ""),
            "label": menu.get("label", ""),
            "icon": menu.get("icon", "📄"),
            "uid": menu.get("uid", ""),
            "type": menu.get("type", ""),
            "tcs": [],
            "children": [],
            "tc_count": 0,
        }

        # 이 노드 자체에 tc_match/tc_match_category가 있으면 매핑
        if menu.get("tc_match") or menu.get("tc_match_category"):
            node["tcs"] = match_tcs_to_node(menu, sys_tcs, script_set, matched_ids)

        # 재귀: children
        for child in menu.get("children", []):
            child_node = build_node(child, sys_tcs, script_set, matched_ids)
            node["children"].append(child_node)

        # 재귀: menus
        for child in menu.get("menus", []):
            child_node = build_node(child, sys_tcs, script_set, matched_ids)
            node["children"].append(child_node)

        # tc_count 합산
        node["tc_count"] = len(node["tcs"])
        for ch in node["children"]:
            node["tc_count"] += ch["tc_count"]

        return node

    script_set = set(script_tcs)
    systems = []
    all_matched_ids = set()

    for sys_def in uid_tree.get("systems", []):
        sys_name = sys_def["name"]
        sys_tcs = tc_by_system.get(sys_name, [])
        matched_ids = set()

        sys_node = {
            "name": sys_name,
            "label": sys_def.get("label", ""),
            "icon": sys_def.get("icon", "🏢"),
            "badge_class": sys_def.get("badge_class", ""),
            "children": [],
            "tc_count": 0,
        }

        for menu in sys_def.get("menus", []):
            child = build_node(menu, sys_tcs, script_set, matched_ids)
            sys_node["children"].append(child)
            sys_node["tc_count"] += child["tc_count"]

        # 미매핑 TC 처리 — UID 트리에 매핑 안 된 TC들
        unmatched = [tc for tc in sys_tcs if tc["tc_id"] not in matched_ids]
        if unmatched:
            unmatched_node = {
                "name": "미매핑 TC",
                "icon": "❓",
                "type": "unmatched",
                "uid": "",
                "label": "",
                "tcs": [{"tc_id": t["tc_id"], "tc_name": t["tc_name"], "auto": t["auto"],
                         "in_script": t["tc_id"] in script_set} for t in unmatched],
                "children": [],
                "tc_count": len(unmatched),
            }
            sys_node["children"].append(unmatched_node)
            sys_node["tc_count"] += len(unmatched)

        all_matched_ids.update(matched_ids)
        systems.append(sys_node)

    # UID 트리에 없는 시스템의 TC 처리
    uid_sys_names = {s["name"] for s in uid_tree.get("systems", [])}
    for sys_name, tcs in tc_by_system.items():
        if sys_name not in uid_sys_names:
            sys_node = {
                "name": sys_name,
                "label": "(UID 미정의)",
                "icon": "📦",
                "badge_class": "",
                "children": [{
                    "name": "전체 TC",
                    "icon": "📋",
                    "type": "unmatched",
                    "uid": "",
                    "label": "",
                    "tcs": [{"tc_id": t["tc_id"], "tc_name": t["tc_name"], "auto": t["auto"],
                             "in_script": t["tc_id"] in script_set} for t in tcs],
                    "children": [],
                    "tc_count": len(tcs),
                }],
                "tc_count": len(tcs),
            }
            systems.append(sys_node)

    # 6) 통계
    total = len(tc_list)
    auto_y = sum(1 for t in tc_list if t["auto"].upper() == "Y")
    in_script = sum(1 for t in tc_list if t["tc_id"] in script_set)
    script_only = [tid for tid in script_tcs if tid not in {t["tc_id"] for t in tc_list}]

    result.update({
        "ok": True,
        "uid_title": uid_tree.get("title", ""),
        "systems": systems,
        "tc_list": tc_list,
        "script_tcs": script_tcs,
        "script_only_tcs": script_only,
        "stats": {
            "total_tc": total,
            "auto_y": auto_y,
            "auto_n": total - auto_y,
            "in_script": in_script,
            "not_in_script": total - in_script,
            "script_tc_count": len(script_tcs),
            "script_only": len(script_only),
            "systems_count": len(systems),
            "uid_screens": _count_uids(uid_tree),
        }
    })
    return result


def _count_uids(uid_tree):
    """UID 트리에서 UID가 있는 화면 수를 카운트"""
    count = 0
    def _walk(node):
        nonlocal count
        if node.get("uid"):
            count += 1
        for child in node.get("children", []):
            _walk(child)
        for child in node.get("menus", []):
            _walk(child)
        for child in node.get("features", []):
            _walk(child)
    for sys_def in uid_tree.get("systems", []):
        for menu in sys_def.get("menus", []):
            _walk(menu)
    return count


# ==========================================
# HTTP 핸들러
# ==========================================
class TCRunnerHandler(http.server.BaseHTTPRequestHandler):

    def log_message(self, format, *args):
        """서버 로그를 간결하게"""
        if "/api/" in str(args[0]):
            return  # API 폴링 로그 생략
        super().log_message(format, *args)

    def _json_response(self, data, status=200):
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(data, ensure_ascii=False).encode("utf-8"))

    def _serve_file(self, filepath, content_type):
        if not os.path.exists(filepath):
            self.send_error(404)
            return
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.end_headers()
        with open(filepath, "rb") as f:
            self.wfile.write(f.read())

    def do_GET(self):
        path = self.path.split("?")[0]

        # 메인 UI
        if path in ("/", "/index.html"):
            self._serve_file(UI_HTML, "text/html; charset=utf-8")

        # API: 스크립트 목록
        elif path == "/api/scripts":
            scripts = get_available_scripts()
            self._json_response({"scripts": scripts, "default": DEFAULT_SCRIPT})

        # API: 매핑용 파일 목록 (xlsx + py)
        elif path == "/api/files":
            files = get_available_files()
            self._json_response({"files": files})

        # API: 상태
        elif path == "/api/status":
            status = pm.get_status()
            results = pm.get_results()
            status["has_results"] = results is not None
            if results:
                status["result_date"] = results.get("test_date", "")
                summary = results.get("summary", {})
                status["summary"] = summary
            self._json_response(status)

        # API: 로그 (since 파라미터로 새 로그만)
        elif path == "/api/logs":
            qs = parse_qs(self.path.split("?")[1]) if "?" in self.path else {}
            since = int(qs.get("since", [0])[0])
            logs = pm.get_logs(since)
            self._json_response({"logs": logs, "total": pm.get_status()["log_count"]})

        # API: 결과
        elif path == "/api/results":
            results = pm.get_results()
            if results:
                self._json_response(results)
            else:
                self._json_response({"error": "결과 파일 없음"}, 404)

        # HTML 리포트
        elif path == "/report":
            path = _report_html_path()
            if path:
                self._serve_file(path, "text/html; charset=utf-8")
            else:
                self.send_error(404, "리포트 파일 없음")

        # 스크린샷 파일 서빙 (한글 폴더명 URL 디코딩)
        elif path.startswith("/screenshots/"):
            from urllib.parse import unquote
            decoded_path = unquote(path)
            filepath = os.path.join(SCRIPT_DIR, decoded_path.lstrip("/"))
            self._serve_file(filepath, "image/png")

        else:
            self.send_error(404)

    def do_POST(self):
        path = self.path.split("?")[0]
        content_len = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(content_len).decode("utf-8") if content_len > 0 else "{}"

        try:
            data = json.loads(body) if body.strip() else {}
        except:
            data = {}

        # API: 테스트 실행
        if path == "/api/run":
            result = pm.start(config=data.get("config"), script=data.get("script"))
            self._json_response(result)

        # API: 테스트 중지
        elif path == "/api/stop":
            result = pm.stop()
            self._json_response(result)

        # API: 데이터 초기화
        elif path == "/api/reset":
            result = pm.reset()
            self._json_response(result)

        # API: 메뉴트리 매핑 분석
        elif path == "/api/analyze-mapping":
            result = analyze_mapping(data)
            self._json_response(result)

        else:
            self.send_error(404)

    def do_OPTIONS(self):
        """CORS preflight"""
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()


# ==========================================
# 서버 시작
# ==========================================
def main():
    server = http.server.HTTPServer(("0.0.0.0", PORT), TCRunnerHandler)
    print(f"""
╔══════════════════════════════════════════╗
║   XpERP TC Runner Server v1.0            ║
║──────────────────────────────────────────║
║   http://localhost:{PORT}                  ║
║                                          ║
║   API:                                   ║
║     GET  /              → UI 페이지       ║
║     GET  /api/status    → 실행 상태       ║
║     GET  /api/logs      → 실행 로그       ║
║     GET  /api/results   → 테스트 결과     ║
║     GET  /report        → HTML 리포트     ║
║     GET  /api/files     → 파일 목록       ║
║     POST /api/run       → 테스트 시작     ║
║     POST /api/stop      → 테스트 중지     ║
║     POST /api/reset     → 데이터 초기화   ║
║     POST /api/analyze   → 매핑 분석       ║
║                                          ║
║   Ctrl+C 로 서버를 종료합니다             ║
╚══════════════════════════════════════════╝
""")

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n서버 종료 중...")
        pm.stop()
        server.shutdown()
        print("서버가 종료되었습니다.")


if __name__ == "__main__":
    main()
