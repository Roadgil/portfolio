# -*- coding: utf-8 -*-
"""FSE PO(받은편지함 > FSE PO 폴더) 신규 Parts Order 자동 처리.

Order Type = "Shipping Only" 인 건만 대상으로 한다 - "Billable Parts Order"는
기존 pick_release_watcher(Sales Order 기반)가 별도로 처리하는 영역이라 여기서
건드리지 않는다(2026-09-01 사용자가 실제로 중단시킨 뒤 확정된 규칙).

대상 건에 대해:
  1. SF Parts Order 링크에서 Oracle Order Number / Parts Order Line / Message
     For Shipper 확인
  2. (2026-10-06 순서 변경) 오라클에서 Transfer order로 SP release, backorder가 있으면
     FG 1회 추가, 그래도 backorder가 남으면 Manage Shipment Lines에서 빠진 품목 확인
     - fse_po_oracle_release.py를 pdf_updater 콘다 환경 subprocess로 호출
  3. 오라클 처리가 끝난 뒤 물류담당1님/물류담당2님(물류사) TO + 원발신자 CC로 출고요청 메일을
     원본 알림 메일에 회신(품목은 줄바꿈으로, 세미콜론 연결 금지 - 2026-09-01 사용자
     지정). 백오더 품목은 메일에 명시

state 파일(fse_po_release_state.json)로 중복 처리를 막는다. 삭제·수정은 사용자
명시적 요청 때만.

사용법:
  python fse_po_release.py scan              FSE PO 폴더에서 신규 메일 스캔·처리
  python fse_po_release.py direct <PO_NO>    메일이 아직 안 왔을 때 ServiceMax에서
                                             PO 번호로 직접 검색해 처리(수동 트리거)
  python fse_po_release.py cutoff            지금 이후에 온 메일만 처리하도록 기준시각 설정
  python fse_po_release.py cutoff <YYYY-MM-DD HH:MM:SS>
"""
import json
import os
import re
import sys
import subprocess
import threading
import time
from concurrent.futures import ThreadPoolExecutor

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
STATE_PATH = os.path.join(SCRIPT_DIR, "fse_po_release_state.json")
# 2026-12-01: 오라클 릴리즈를 Playwright판으로 전환. 전환기 안전장치로, Playwright판이 실패했고
# 오라클에도 릴리즈가 안 된 것으로 확인되면 같은 회차에 Selenium판으로 한 번 더 시도한다
# (ORACLE_RELEASE_FALLBACK_SCRIPT, 며칠 안정 확인 후 None으로 바꾸고 Selenium판 정리).
ORACLE_RELEASE_SCRIPT = os.path.join(SCRIPT_DIR, "fse_po_oracle_release_playwright.py")
# 2026-12-01 17시 실제 FSE PO 2건(00386929/00299918)이 Playwright로 정상 릴리즈 -> 폴백 끔, Selenium판은 백업\.
ORACLE_RELEASE_FALLBACK_SCRIPT = None
# 하위 오라클 release 한 건의 최대 시간. 워밍업 락 대기(최대 600초, 보통 로그인 몇 분)+
# 콜드스타트+재시도를 다 담도록 넉넉히(2026-11-05 600 -> 1500).
ORACLE_RELEASE_TIMEOUT_SEC = 1500
PART_ORDER_BACKUP_DIR = next(
    (d for d in (os.environ.get("PART_ORDER_DIR"),
                 os.path.join(os.path.dirname(SCRIPT_DIR), "part_order_backup"),
                 r"<INTERNAL_PATH>\part_order_backup") if d and os.path.isdir(d)),
    r"<INTERNAL_PATH>\part_order_backup")
sys.path.insert(0, PART_ORDER_BACKUP_DIR)
import paths                # 사용자마다 다른 경로를 이 PC 기준으로 풀어준다  # noqa: E402

PDF_UPDATER_PY = paths.PDF_UPDATER_PY

DEBUG_PORT = 9222
SF_BASE = "https://example.my.salesforce.com"
TPL_TO = "물류담당1 <3pl.contact1@example-3pl.com>; 물류담당2 <3pl.contact2@example-3pl.com>"

# 세일즈포스 조회/메일발송은 2건까지 동시에, 오라클 릴리즈는 한 번에 하나씩만
# (릴리즈는 singleton lock 때문에 진짜 동시실행이 안 됨 - part_order_app의
# RELEASE_LOCK과 같은 패턴, po_finish/release_one과 별개 프로세스라 락 객체는
# 공유 못하지만 이 스크립트 안에서 도는 워커끼리만 줄을 세우면 된다).
MAX_PARALLEL_FSE = 2
# 2026-11-05 사용자 요청 "2건 병렬로": 오라클 릴리즈도 2건 동시에. 하위 fse_po_oracle_release.py가
# 로그인은 로그인 락으로 한 번에 하나, Create Pick Wave~Release Now는 슬롯 락 2개로 탭 2개 동시 처리.
MAX_PARALLEL_RELEASE = 2
RELEASE_LOCK = threading.Semaphore(MAX_PARALLEL_RELEASE)
STATE_LOCK = threading.Lock()
URGENT_LOCK = threading.Lock()


def _save_state_locked(state):
    with STATE_LOCK:
        save_state(state)

# 메일이 아직 안 온 건(ServiceMax 직접 검색)에서 발신자 이메일을 못 구할 때 쓰는
# 폴백 맵. 이름 토큰을 정렬해 키로 쓰므로 "Engineer 08"/"08 Engineer"처럼
# SF 필드 표기 순서가 달라도 동일하게 매칭된다. 2026-09-01 FSE PO 폴더 발신자
# 전수조사(최근 3000건) 기준.
_SENDER_TABLE = [
    ("Engineer 01", "fse01@example.com"),
    ("Engineer 02", "fse02@example.com"),
    ("Engineer 03", "fse03@example.com"),
    ("Engineer 04", "fse04@example.com"),
    ("Engineer 05", "fse05@example.com"),
    ("Engineer 06", "fse06@example.com"),
    ("Engineer 07", "fse07@example.com"),
    ("Engineer 08", "fse08@example.com"),
    ("Engineer 09", "fse09@example.com"),
    ("Engineer 10", "fse10@example.com"),
    ("Engineer 11", "fse11@example.com"),
    ("Engineer 12", "fse12@example.com"),
    ("Engineer 13", "fse13@example.com"),
]


def _norm_name(name: str) -> str:
    return " ".join(sorted(name.lower().split()))


SENDER_MAP = {_norm_name(n): (n, e) for n, e in _SENDER_TABLE}

# 출고요청 메일 첫 줄에 "누구 파트오더인지"를 밝히기 위한 한글 표기.
# GAL에는 영문 이름과 영문 직책(Field Service Engineer 등)만 있어서 한글 직급은
# 자동으로 못 가져온다 - 2026-09-03 사용자 확인분을 그대로 적었다.
# 직급이 빈 사람은 이름 + 님까지만 쓴다(틀린 직급을 붙이는 것보다 낫다).
_SENDER_KO = {
    "Engineer 01":        ("엔지니어01", "대리"),
    "Engineer 02":   ("엔지니어02", "과장"),
    "Engineer 03": ("엔지니어03", "차장"),
    "Engineer 04":  ("엔지니어04", "이사"),
    "Engineer 10":    ("엔지니어10", "대리"),
    "Engineer 05":    ("엔지니어05", "과장"),
    "Engineer 06":   ("엔지니어06", "대리"),
    "Engineer 07":   ("엔지니어07", "차장"),
    "Engineer 08": ("엔지니어08", "차장"),
    "Engineer 09":    ("엔지니어09", "대리"),   # 현재 근무 중(2026-10-07 사용자 확인). 다른 이름 아님, 직급 대리
    # 아래 3명은 퇴사(2026-09-03 사용자 확인). 새 파트오더는 안 오지만, 예전
    # 메일을 direct 모드로 다시 돌릴 때를 위해 이름은 남겨둔다.
    "Engineer 12":   ("엔지니어12", ""),
    "Engineer 11":    ("엔지니어11", ""),
    "Engineer 13":      ("엔지니어13", ""),
}
_SENDER_KO_NORM = {_norm_name(k): v for k, v in _SENDER_KO.items()}


def sender_honorific(name: str) -> str:
    """'엔지니어01 대리님'처럼 부를 이름을 만든다.

    표에 없으면 받은 이름 그대로 '님'만 붙인다(영문이라 어색할 뿐 틀리지는 않는다).
    직급을 모르면 이름 + 님까지만 쓴다.
    """
    raw = (name or "").strip()
    if not raw:
        return ""
    ko = _SENDER_KO_NORM.get(_norm_name(raw))
    if not ko:
        return raw if raw.endswith("님") else raw + "님"
    ko_name, rank = ko
    return f"{ko_name} {rank}님" if rank else f"{ko_name}님"


def lookup_sender_email(name: str):
    return SENDER_MAP.get(_norm_name(name))


LOG_PATH = os.path.join(SCRIPT_DIR, "fse_po_release.log")
ERR_LOG_PATH = os.path.join(SCRIPT_DIR, "fse_po_release_err.log")
_LOG_LOCK = threading.Lock()
_RUN_BUFFER = []            # 이번 회차 로그(콘솔 창을 늦게 열 때 처음부터 보여주려고)
_CONSOLE_OPENED = False
_HAD_PROBLEM = False        # 이번 회차에 실패/예외/경고 줄이 있었는지(있으면 창을 오래 열어둔다)
_PROBLEM_KEYS = ("실패", "예외", "오류", "경고", "Error", "Exception", "Traceback", "사람 확인")


def log(msg: str):
    """로그 파일에는 항상, 화면(CMD창)에는 콘솔이 있을 때 같이 남긴다(2026-10-07)."""
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    global _HAD_PROBLEM
    if any(k in msg for k in _PROBLEM_KEYS):
        _HAD_PROBLEM = True
    with _LOG_LOCK:
        _RUN_BUFFER.append(line)
        try:
            print(line, flush=True)
        except Exception:
            pass
        # 로그 창(PowerShell Get-Content -Wait)이 파일을 읽는 순간 쓰기가 잠깐 막힐 수 있다
        # (2026-10-08 시험에서 줄이 통째로 사라짐) - 버리지 말고 짧게 재시도한다.
        for _try in range(30):
            try:
                with open(LOG_PATH, "a", encoding="utf-8") as f:
                    f.write(line + chr(10))
                break
            except Exception:
                time.sleep(0.1)


def init_headless_if_needed():
    """pythonw(창 없는 실행, 스케줄러용)로 돌면 sys.stdout/stderr가 None이라 print와
    traceback이 죽는다 - 화면 출력은 버리고 오류만 별도 파일에 남긴다."""
    global _HEADLESS
    if sys.stdout is None:
        _HEADLESS = True
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
        sys.stderr = open(ERR_LOG_PATH, "a", encoding="utf-8", buffering=1)


_TAIL_STARTED = False
_HEADLESS = False           # pythonw(창 없는 실행)라 stdout을 NUL로 바꾼 경우


def show_console():
    """창 없이 돌다가 **처리할 건이 생겼을 때만** 로그 창을 연다(2026-10-07 사용자 요청: "로그가
    떠야 의미 있지, 없으면 안 띄우는 게 낫다"). 2026-10-08: pythonw는 표준 입출력 핸들이 없어서
    그걸 물려받은 자식 PowerShell이 뜨자마자 죽었다(CMD창이 바로 꺼짐) - cmd의 start로 핸들과
    무관하게 새 콘솔 창에서 fse_po_tail.ps1을 띄운다. 창은 로그의 '--- 완료 … N초 뒤' 줄을
    보고 스스로 닫힌다."""
    global _CONSOLE_OPENED, _TAIL_STARTED
    if _CONSOLE_OPENED or os.environ.get("FSE_PO_NO_CONSOLE"):
        return
    # 주의: 창 없는 실행에서 출력을 버리려고 연결한 NUL 장치도 isatty()가 True라서(2026-10-08
    # 실측) isatty만 보면 '이미 터미널'로 오판해 창을 안 연다 - _HEADLESS로 먼저 구분한다.
    if (not _HEADLESS and sys.stdout is not None
            and getattr(sys.stdout, "isatty", lambda: False)()):
        _CONSOLE_OPENED = True              # 이미 터미널에서 돌고 있음 - 화면에 바로 나온다
        return
    tail_py = os.path.join(SCRIPT_DIR, "fse_po_tail.py")
    py_exe = os.path.join(os.path.dirname(sys.executable), "python.exe")   # pythonw가 아닌 콘솔용
    if not (os.path.exists(tail_py) and os.path.exists(py_exe)):
        return
    try:
        with _LOG_LOCK:
            n = max(len(_RUN_BUFFER), 1)
            since = _RUN_BUFFER[0][1:20] if _RUN_BUFFER else time.strftime("%Y-%m-%d %H:%M:%S")
        # 2026-10-08 사용자 요청: 일이 있을 때 Miniconda(python) 콘솔 창 하나만 뜨게 한다.
        cmdline = f'cmd.exe /c start "" "{py_exe}" "{tail_py}" "{LOG_PATH}" {n} "{since}"'
        subprocess.Popen(cmdline, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=0x08750304)   # CREATE_NO_WINDOW(cmd만)
        _CONSOLE_OPENED = _TAIL_STARTED = True
        log("  (로그 창 열림)")
    except Exception as e:
        log(f"  [경고] 로그 창을 못 열었음(무시): {type(e).__name__}: {e}")


def finish_console(ok_wait_sec=2, problem_wait_sec=45):
    """로그 창을 우리가 열었다면 닫도록 신호한다. 오류 없이 끝났으면 2초 뒤 바로 닫고(2026-10-08
    사용자 요청), 실패/예외/경고가 있었으면 읽을 시간을 충분히 준다. 창은 로그의 완료 줄을 보고
    스스로 닫힌다."""
    global _TAIL_STARTED
    if not _TAIL_STARTED:
        return
    wait = problem_wait_sec if _HAD_PROBLEM else ok_wait_sec
    log(f"--- 완료{' (오류/경고 있음 - 확인하세요)' if _HAD_PROBLEM else ''}. {wait}초 뒤 이 창이 닫힙니다 ---")
    time.sleep(wait + 1)
    _TAIL_STARTED = False


def load_state() -> dict:
    if os.path.exists(STATE_PATH):
        try:
            with open(STATE_PATH, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            log("[경고] state 파일 파싱 실패 - 빈 상태로 시작(파일은 덮어쓰지 않고 다음 저장 때 갱신)")
            return {}
    return {}


def save_state(state: dict):
    # 2026-11-11: 2건 병렬 처리 중 다른 워커가 state[po]=...로 키를 추가하는 순간 json.dump가
    # "dictionary changed size during iteration"으로 죽어 스캔 전체가 멈췄다(로그 창만 남음).
    # 먼저 문자열로 직렬화하고, 동시 수정에 걸리면 잠깐 쉬었다 재시도한다.
    text = None
    for i in range(10):
        try:
            text = json.dumps(state, ensure_ascii=False, indent=2)
            break
        except RuntimeError:
            time.sleep(0.05 * (i + 1))
    if text is None:
        text = json.dumps(dict(state), ensure_ascii=False, indent=2)
    tmp = STATE_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    os.replace(tmp, STATE_PATH)


# ------------------------------------------------------------- Outlook (win32com)
SETTINGS_KEY = "_settings"


def get_fse_po_folder():
    """FSE PO 알림이 쌓이는 폴더.

    2026-09-02부터 본인 받은편지함 아래 'FSE PO' 폴더로 온다. 그 전에는
    담당자A과장님 공유메일함(Coworker A > FSE PO)이었고, 예전 메일을 봐야 할 때가
    있으니 새 폴더가 없으면 옛 위치로 넘어간다.
    """
    import win32com.client
    import local_config
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

    try:
        mailbox = local_config.load()["outlook_mailbox"]
        inbox = ns.Folders[mailbox].Folders["받은 편지함"]
        for f in inbox.Folders:
            if f.Name == "FSE PO":
                return f
    except Exception as e:
        log(f"  받은편지함 FSE PO 폴더 확인 실패({e}) - 공유메일함으로 넘어감")

    for f in ns.Folders:                      # 예전 위치(공유메일함)
        if f.Name == "Coworker A":
            return f.Folders["FSE PO"]
    raise RuntimeError(
        "FSE PO 폴더를 찾지 못함 - 받은편지함 아래 'FSE PO' 폴더나 "
        "'Coworker A' 공유메일함이 있어야 합니다")


def get_only_after(state):
    """이 시각 이후에 온 메일만 처리한다(없으면 제한 없음)."""
    v = (state.get(SETTINGS_KEY) or {}).get("only_after")
    if not v:
        return None
    from datetime import datetime as _dt
    try:
        return _dt.strptime(v, "%Y-%m-%d %H:%M:%S")
    except ValueError:
        log(f"  [경고] only_after 형식이 이상합니다: {v!r}")
        return None


def set_only_after(state, when):
    """컷오프 시각을 상태파일에 박아둔다."""
    state.setdefault(SETTINGS_KEY, {})["only_after"] = when.strftime("%Y-%m-%d %H:%M:%S")
    return state


LINK_RE = re.compile(r"Link to Parts Order:\s*\r?\n?\s*(https://\S+)")
PO_NO_RE = re.compile(r"New Parts Order#\s*(\d+)")
# "New Parts Order#  00512667, WO-00607492, Expected ..." 처럼 PO번호 뒤에 WO가 붙은 제목
WO_SUBJECT_RE = re.compile(r"New Parts Order#\s*\d+\s*,\s*WO", re.I)


def scan_new_mails(max_scan=300, max_age_hours=120, only_after=None):
    """FSE PO 폴더 최신순으로 훑어 아직 처리 안 한 PO만 뽑는다.

    2026-09-01 실측: state 파일에 없는 과거 이력이 훨씬 많아서(2700+건 중
    처리 기록 30여 건뿐) max_scan만 믿으면 매번 수백 건의 옛날 메일까지
    SF에서 다시 조회하려 든다(건당 10초 이상 - 스캔 한 번에 30분+ 걸림).
    폴더가 최신순 정렬이므로, 받은 지 max_age_hours 넘은 메일을 만나는 즉시
    스캔을 끝낸다(그 뒤는 더 오래된 메일뿐이라 볼 필요 없음).

    2026-10-19: 48h -> 120h. PC가 꺼지는 금요일 저녁~월요일 아침 메일이 월요일
    첫 스캔 때 48h 밖이라 영영 누락됐다. 이미 처리/스킵된 건은 state로 걸러지고
    보낸편지함 중복 확인(already_sent)이 있어 넓혀도 중복 발송 위험은 없다."""
    from datetime import datetime, timedelta
    folder = get_fse_po_folder()
    items = folder.Items
    items.Sort("[ReceivedTime]", True)
    cutoff = datetime.now() - timedelta(hours=max_age_hours)
    if only_after is not None and only_after > cutoff:
        cutoff = only_after            # 지정 시각 이전 메일은 아예 안 본다
        log(f"  {cutoff:%Y-%m-%d %H:%M} 이후에 온 메일만 처리합니다")

    found = []
    count = 0
    for item in items:
        count += 1
        if count > max_scan:
            break
        try:
            recv = item.ReceivedTime.replace(tzinfo=None)
        except Exception:
            recv = None
        if recv is not None and recv < cutoff:
            break
        subj = str(getattr(item, "Subject", "") or "")
        m = PO_NO_RE.search(subj)
        if not m:
            continue
        po_no = m.group(1)
        if WO_SUBJECT_RE.search(subj):
            continue       # 2026-10-19 사용자 지시: 제목에 WO-xxxx가 붙은 건은 이 자동화 대상 아님
        body = str(getattr(item, "Body", "") or "")
        link_m = LINK_RE.search(body)
        found.append({
            "po_no": po_no,
            "subject": subj,
            "sender_name": str(getattr(item, "SenderName", "") or ""),
            "sender_email": str(getattr(item, "SenderEmailAddress", "") or ""),
            "po_link": link_m.group(1).strip() if link_m else None,
            "entry_id": item.EntryID,
        })
    return found


def known_billable_po_numbers() -> set:
    """파트오더앱(엔지니어10대리님 건)이 만든 Parts Order 번호 집합.

    그 건들은 전부 Billable Parts Order라 FSE 플로우 대상이 아니다. 파트오더앱
    쪽에서 이미 release/완료메일까지 끝난 것도 있어서, 여기서 또 건드리면
    물류사에 중복 출고요청이 나간다.
    """
    path = os.path.join(PART_ORDER_BACKUP_DIR, "batch_result.json")
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception as e:
        log(f"  [경고] 파트오더앱 기록을 못 읽음({e}) - 번호 선차단 생략")
        return set()
    return {str(c["parts_order_number"]) for c in data.get("created", [])
            if c.get("parts_order_number")}


def already_sent(po_no: str, days=14) -> bool:
    """state 파일은 이 앱이 직접 처리한 것만 기억한다 - 사용자가 수동으로 보냈거나
    다른 프로세스가 이미 처리한 PO는 state에 없을 수 있다(2026-09-01 실제로 이걸
    놓쳐서 이미 처리된 5건에 중복 메일을 보낸 사고 발생, 사용자가 회수함).
    그래서 state 확인과 별개로 **발송 직전 반드시 보낸편지함에서 같은 PO 번호가
    포함된 제목이 있었는지 확인**한다 - 있으면 절대 보내지 않는다."""
    import win32com.client
    from datetime import timedelta, datetime
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    sent = ns.GetDefaultFolder(5)
    items = sent.Items
    items.Sort("[SentOn]", True)
    cutoff = datetime.now() - timedelta(days=days)
    for it in items:
        try:
            if it.Class != 43:
                continue
            son = it.SentOn.replace(tzinfo=None)
        except Exception:
            continue
        if son < cutoff:
            break
        subj = str(getattr(it, "Subject", "") or "")
        if po_no in subj:
            return True
    return False


# Manage Shipment Lines의 Line Status 중 "이미 뽑혀 출고 흐름에 들어간" 상태.
# 이 외(Backordered / Ready to release 등)는 아직 안 뽑힌 라인 = 백오더로 본다.
_RELEASED_STATUS_KEYS = ("released to warehouse", "staged", "shipped", "closed", "interfaced")


def _to_int(v):
    try:
        return int(float(str(v).strip()))
    except (ValueError, TypeError):
        return 0


def backordered_items(lines, release_result):
    """백오더로 빠진 품목을 [(품번, 부족수량, 요청수량, 출고수량)]로 돌려준다.
    없으면 [], Manage Shipment Lines를 못 읽었으면 None. 판정 기준은 위 설명 참고."""
    if not (release_result or {}).get("final_backordered_lines"):
        return []
    ship_lines = (release_result or {}).get("shipment_lines")
    if not ship_lines:
        return None
    # SF 품목명(설명)과 오라클 품번이 달라 하나도 매칭 안 되면 판정 불가로 본다 - 안 그러면 전부 백오더로 오판(2026-10-12 00176597)
    if not any(r.get("item") == code for _n, code, _q in lines for r in ship_lines):
        return None
    out = []
    for _name, part, qty in lines:      # lines = (품명, 품번, 수량) - 오라클과는 품번으로 대조
        want = _to_int(qty)
        got = 0
        for row in ship_lines:
            if row.get("item") != part:
                continue
            status = str(row.get("line_status", "")).lower()
            r = str(row.get("requested", "")).strip()
            if any(k in status for k in _RELEASED_STATUS_KEYS):
                got += _to_int(r)
        if got == 0:
            out.append((part, want, want, 0))
        elif want and got < want:
            out.append((part, want - got, want, got))
    return out


def compute_backordered(lines, release_result):
    """메일에 넣을 백오더 품목 문자열 목록(없으면 [], 못 읽었으면 None)."""
    items = backordered_items(lines, release_result)
    if items is None:
        return None
    names = {code: name for name, code, _q in lines}
    return [(f"{names.get(p, p)}({p}) x{miss} (전량 백오더)" if got == 0
             else f"{names.get(p, p)}({p}) x{miss} (요청 {want} 중 {got}만 출고, 나머지 백오더)")
            for p, miss, want, got in items]


def sender_ko_name(name):
    """Urgent Item 요청자 칸에 쓸 한글 이름(표에 없으면 받은 이름 그대로)."""
    raw = (name or "").strip()
    if not raw:
        return "(요청자 확인필요)"
    ko = _SENDER_KO_NORM.get(_norm_name(raw))
    return ko[0] if ko else raw


def write_urgent_items(po_no, oracle_no, requester_name, items):
    """백오더 품목을 IR/Intransit 통합파일 Urgent Item 시트에 기입(2026-10-07 사용자 요청:
    "백오더 나는 품목은 요청자 이름이랑 해서 urgent item에 기입"). 성공하면 True,
    파일이 잠겨 있는 등 실패하면 예외 - 호출부가 state에 남겨 다음 스캔에서 재시도."""
    from urgent_item_writer import add_urgent_rows
    rows = [{"pn": p, "qty": miss, "requester": sender_ko_name(requester_name),
             "remark": f"FSE PO {po_no} 백오더 (오라클 {oracle_no})",
             "tag": f"FSE PO {po_no}"} for p, miss, _w, _g in items]
    with URGENT_LOCK:          # 2건 동시 처리 중 같은 엑셀 파일을 동시에 저장하지 않게
        add_urgent_rows(rows)
    return True


def retry_pending_urgent(state):
    """이전 회차에 Urgent Item 기입이 실패한 PO를 다시 시도한다(중복은 Remarks 태그로 방지)."""
    for po_no, st in list(state.items()):
        pend = isinstance(st, dict) and st.get("urgent_pending")
        if not pend:
            continue
        try:
            write_urgent_items(po_no, st.get("oracle_no", ""), pend["requester"],
                               [tuple(x) for x in pend["items"]])
            st.pop("urgent_pending", None)
            st["urgent_written"] = True
            log(f"PO {po_no}: 보류돼 있던 Urgent Item 기입 완료")
        except Exception as e:
            log(f"PO {po_no}: Urgent Item 기입 재시도 실패({type(e).__name__}: {e}) - 다음 스캔에서 다시")
    save_state(state)


def send_release_mail(subject, oracle_no, lines, msg_shipper, cc_name, cc_email, entry_id=None,
                      backordered=None):
    """물류사 앞 출고요청 메일 발송.

    2026-09-03부터 새 메일 대신 원본 알림 메일에 **전체회신**한다(사용자 요청) -
    원본 발신자/수신자가 스레드에 그대로 남고, 물류담당1님/물류담당2님(TPL_TO)을 CC에
    추가한다. entry_id가 없으면(direct 모드처럼 원본 알림 메일이 없는 경우) 예전
    방식대로 새 메일을 만든다.

    2026-10-06: 오라클 release가 끝난 **뒤에** 보낸다(사용자 지정 순서). backordered는
    compute_backordered 결과(리스트, 없으면 []). 전 품목 백오더여도 같은 형식으로
    물류사에 보낸다(사용자 지시, 그런 경우는 없을 거라고 함)."""
    import win32com.client
    lines_block = "\n".join(f"- {p}({c}) x{q}" for p, c, q in lines) or "(품목 정보 없음)"
    greeting = sender_honorific(cc_name)
    bo_block = ""
    if backordered:
        bo_block = ("\n※ 아래 품목은 재고 부족(백오더)으로 이번 출고에서 제외됩니다:\n"
                    + "\n".join(f"- {b}" for b in backordered) + "\n")
    body = (
        (f"안녕하세요, {greeting} 파트오더입니다.\n\n" if greeting else "")
        + "물류담당1님 물류담당2님\n\n"
        "출고 부탁드립니다\n\n"
        f"Oracle Order Number : {oracle_no}\n"
        f"Parts Order Line :\n{lines_block}\n"
        + bo_block + "\n"
        f"Message for Shipper : {msg_shipper}\n"
    )
    outlook = win32com.client.Dispatch("Outlook.Application")

    mail = None
    if entry_id:
        try:
            original = outlook.GetNamespace("MAPI").GetItemFromID(entry_id)
            mail = original.ReplyAll()
        except Exception as e:
            log(f"  [경고] 원본 메일 전체회신 준비 실패({e}) - 새 메일로 대체 발송")
            mail = None

    if mail is None:
        mail = outlook.CreateItem(0)
        mail.Subject = subject
        mail.To = TPL_TO
        mail.CC = f"{cc_name} <{cc_email}>" if cc_email else ""
        mail.Body = body
        mail.Send()
        log(f"  메일 발송 완료 - 새 메일 (CC={cc_email or '없음'})")
        return

    existing_cc = (mail.CC or "").strip()
    mail.CC = f"{existing_cc}; {TPL_TO}" if existing_cc else TPL_TO
    # 원본이 HTML 형식(대부분 그렇다 - 서명/링크 포함)이면 .Body(순수 텍스트)에
    # 쓰면 안 된다 - 인용문 서식이 깨지고 줄바꿈도 뭉개진다(2026-09-03 사용자
    # 지적, 실제 발송 메일에서 확인). BodyFormat으로 원본 형식을 보고 HTML이면
    # HTMLBody 위에 붙인다.
    if getattr(mail, "BodyFormat", 1) == 2:   # olFormatHTML
        html_block = body.replace("\n", "<br>\n")
        mail.HTMLBody = (
            "<div style=\"font-family:'맑은 고딕',sans-serif;font-size:10pt;\">"
            + html_block + "</div><br>" + (mail.HTMLBody or "")
        )
    else:
        mail.Body = body + "\n" + (mail.Body or "")
    # Send() 후에 mail 속성을 읽으면 "item has been moved or deleted" COM 오류로
    # 죽는다(2026-09-03 00970733 건 실제 재현 - 발송은 됐는데 이 로그 줄 때문에
    # 뒤의 release 단계가 통째로 못 돎). 반드시 Send() 전에 값을 잡아둘 것.
    to_snapshot, cc_snapshot = mail.To, mail.CC
    mail.Send()
    log(f"  메일 발송 완료 - 전체회신 (To={to_snapshot} / CC={cc_snapshot})")


# ------------------------------------------------------------- Salesforce (Playwright)
def _ensure_sf_login(page, wait_sec=40) -> bool:
    """Salesforce 대신 Microsoft 로그인(계정 선택) 화면이 떠 있으면 내 계정 타일을 눌러 넘어간다.
    (2026-10-08: 세션이 풀리면 이 화면이 떠서 Order Type 등을 못 읽고 빈 값 -> 영구 스킵됐다.
    사용자 확인: '<display name>' 부분을 누르면 된다.) 로그인 화면이었으면 True(눌렀든 못 눌렀든),
    아니면 False. 끝내 로그인 화면이면 RuntimeError - 호출부가 error로 기록하고 재시도한다."""
    if "login.microsoftonline.com" not in page.url:
        return False
    import local_config
    hint = (local_config.load().get("sso_hint") or "").strip()
    local = hint.split("@")[0]
    # 타일에 이메일이 아니라 표시 이름('<display name>')만 보일 수 있어 둘 다 시도한다
    candidates = [t for t in (hint, local.replace(".", " "), local) if t]
    # 2026-12-01 (17:00 회차): 두 건이 같은 순간 이 화면을 만나 동시에 타일을 눌렀고, 그중 00299918
    # 쪽 조회가 끝나지 않고 멈춰 스캔 전체가 8분 넘게 묶였다. 타일 클릭~SF 복귀는 한 번에 한 건만.
    if not SF_LOGIN_LOCK.acquire(timeout=wait_sec + 60):
        raise RuntimeError("다른 건의 Salesforce 로그인이 끝나지 않음(락 대기 초과)")
    try:
        if "login.microsoftonline.com" not in page.url:
            log("  다른 건이 먼저 Salesforce 로그인을 끝냄 - 이 탭은 그대로 진행")
            return True
        return _click_sf_account_tile(page, candidates, wait_sec)
    finally:
        SF_LOGIN_LOCK.release()


SF_LOGIN_LOCK = threading.Lock()


def _click_sf_account_tile(page, candidates, wait_sec) -> bool:
    log(f"  Salesforce 대신 로그인 화면({page.url[:60]}...) - 계정 타일 클릭 시도")
    for text in candidates:
        try:
            tile = page.get_by_text(text, exact=False)
            if tile.count():
                tile.first.click()
                break
        except Exception:
            continue
    else:
        raise RuntimeError("로그인 화면에서 내 계정 타일을 못 찾음(직접 로그인 필요)")
    deadline = time.time() + wait_sec
    while time.time() < deadline:
        page.wait_for_timeout(1500)
        if "salesforce.com" in page.url:
            log("  SSO 계정 선택 완료 - Salesforce로 복귀")
            return True
    raise RuntimeError(f"계정 타일을 눌렀지만 Salesforce로 못 넘어옴(현재: {page.url[:80]})")


HOME_TAB_LOCK = threading.Lock()


def _sf_page(browser, need_home=False):
    """처리에 쓸 Salesforce 탭을 돌려준다. (page, reused) 튜플.

    2026-10-08 사용자 요청("1창에서 다 해결할 수 있잖아"): 예전엔 건마다 새 탭을 열고 먼저 홈을
    불러온 뒤 PO 페이지로 가서 탭이 3개(작업 탭 + 홈 + about:blank)까지 늘었다. 이제 첫 작업자는
    이미 떠 있는 홈 탭을 그대로 쓰고(끝나면 홈으로 되돌림), 동시에 처리하는 두 번째 작업자만 새
    탭을 연다. 새 탭도 PO 링크가 있으면 홈을 거치지 않고 바로 간다(need_home=False).
    need_home=True는 PO 번호로 검색해야 할 때(direct 모드)만."""
    sys.path.insert(0, PART_ORDER_BACKUP_DIR)
    from sf_actions import get_sf_page
    ctx = browser.contexts[0]
    get_sf_page(ctx)              # 로그인된 탭이 있는지 확인만 한다
    if HOME_TAB_LOCK.acquire(blocking=False):
        home = None
        for pg in ctx.pages:
            try:
                if pg.url.rstrip("/").endswith("/home/home.jsp") or pg.url.rstrip("/") == SF_BASE:
                    home = pg
                    break
            except Exception:
                continue
        if home is not None:
            if need_home:
                home.goto(SF_BASE, wait_until="domcontentloaded", timeout=40000)
            return home, True
        HOME_TAB_LOCK.release()
    got = CDP_CONNECT_LOCK.acquire(timeout=60)      # 2026-12-07: 새 탭 열기도 붙기와 겹치지 않게
    try:
        page = ctx.new_page()
        time.sleep(0.5)
    finally:
        if got:
            CDP_CONNECT_LOCK.release()
    if need_home:
        # search_po_url()이 현재 화면에서 'Search...' 를 찾으므로 Salesforce 화면을 띄워 넘긴다
        page.goto(SF_BASE, wait_until="domcontentloaded", timeout=40000)
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        page.wait_for_timeout(1500)
        _ensure_sf_login(page)
    return page, False


def _release_sf_page(page, reused):
    """처리가 끝난 탭 정리: 재사용한 홈 탭은 닫지 않고 홈으로 되돌리고, 새로 연 탭은 닫는다."""
    try:
        if reused:
            try:
                page.goto(SF_BASE + "/home/home.jsp", wait_until="domcontentloaded", timeout=30000)
            finally:
                HOME_TAB_LOCK.release()
        elif page:
            page.close()
    except Exception:
        pass


# 2026-12-07 (00337731): 워커 2개+탭정리가 같은 SF 브라우저에 동시에 connect_over_cdp/new_page를 하다
# Playwright 드라이버(node)가 'FrameManager.frameAttached Assertion error'로 죽었고, 파이썬 쪽은 그걸
# 모른 채 240초를 기다렸다. 붙기/새 탭 열기는 한 번에 하나씩만(락이 안 풀려도 60초 뒤엔 그냥 진행).
CDP_CONNECT_LOCK = threading.Lock()


def _driver_pid(p):
    """Playwright 드라이버(node) 프로세스 PID - 죽었는지 감시용. 못 구하면 None."""
    try:
        return p._impl_obj._connection._transport._proc.pid
    except Exception:
        return None


def _driver_dead(pid):
    if not pid:
        return False
    try:
        import psutil
        pr = psutil.Process(pid)
        return pr.status() == psutil.STATUS_ZOMBIE
    except Exception:           # NoSuchProcess 등 = 이미 죽음
        return True


def _connect_sf():
    from playwright.sync_api import sync_playwright
    p = sync_playwright().start()
    got = CDP_CONNECT_LOCK.acquire(timeout=60)
    try:
        browser = p.chromium.connect_over_cdp(f"http://127.0.0.1:{DEBUG_PORT}")
        time.sleep(0.5)         # 붙은 직후 프레임 등록이 끝날 틈
    except Exception:
        if got:
            CDP_CONNECT_LOCK.release()
            got = False
        p.stop()
        raise RuntimeError(
            "SF 브라우저(포트 9222)에 연결 못함 - part_order_backup\\open_browser.py를 "
            "먼저 백그라운드로 띄워야 함")
    finally:
        if got:
            CDP_CONNECT_LOCK.release()
    return p, browser


def ensure_sf_browser(wait_sec=90):
    """SF 브라우저(9222)가 안 떠 있으면 part_order_backup/open_browser.py를 분리 프로세스로
    띄우고 포트가 열릴 때까지 기다린다(2026-10-07, 스케줄러 등록용 안전장치 - 재부팅/
    브라우저 종료 후에도 스캔이 멈추지 않게). 이미 떠 있으면 아무것도 안 한다."""
    import socket

    def _open():
        try:
            with socket.create_connection(("127.0.0.1", DEBUG_PORT), timeout=2):
                return True
        except OSError:
            return False

    def _alive():
        # 2026-11-23: 포트만 열려 있고 응답 없는 Edge(멈춘 찌꺼기)에 붙으면 스캔이 10분 넘게 멈췄다 -
        # 소켓 연결만 보지 말고 CDP가 실제로 응답하는지 본다.
        import urllib.request
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{DEBUG_PORT}/json/version", timeout=5):
                return True
        except Exception:
            return False

    def _kill_orphans():
        # 2026-11-23 사고: 주말 Edge 157->158 자동 업데이트 직후 첫 기동에서 페이지가 죽고(Page crashed),
        # 남은 Edge가 SF 프로필을 붙잡아 이후 기동이 전부 실패 -> 09:02~09:25 스캔 3회 연속 실패.
        # CDP가 응답 안 할 때만, SF 프로필(part_order_backup\browser_profile)을 쓰는 Edge만 종료한다.
        try:
            subprocess.run(
                ["powershell", "-NoProfile", "-Command",
                 # 큰따옴표를 쓰면 Windows 인자 전달 중 깨져 아무것도 안 잡힌다(실측) - 작은따옴표만 사용
                 "Get-CimInstance Win32_Process | "
                 "? { $_.Name -eq 'msedge.exe' -and $_.CommandLine -match 'part_order_backup\\\\browser_profile' "
                 "-and $_.CommandLine -notmatch '--type=' } | "
                 "% { taskkill /F /T /PID $_.ProcessId | Out-Null }"],
                creationflags=0x08750304, timeout=30,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(3)
        except Exception as e:
            log(f"  [경고] 남은 SF Edge 정리 실패(무시): {type(e).__name__}: {e}")

    if _open() and _alive():
        return True
    script = os.path.join(PART_ORDER_BACKUP_DIR, "open_browser.py")
    for attempt in (1, 2):
        _kill_orphans()
        log(f"SF 브라우저(포트 {DEBUG_PORT})가 꺼져 있거나 응답 없음 - 남은 SF Edge 정리 후 "
            f"open_browser.py를 띄움({attempt}/2)")
        subprocess.Popen([sys.executable, script], cwd=PART_ORDER_BACKUP_DIR,
                         creationflags=0x00718265 | 0x00722243,     # DETACHED | NEW_PROCESS_GROUP
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        deadline = time.time() + wait_sec
        while time.time() < deadline:
            time.sleep(3)
            if _open() and _alive():
                time.sleep(5)       # 로그인/초기 화면 안정화
                return True
        log(f"[경고] {wait_sec}초 안에 SF 브라우저가 안 열림({attempt}/2)")
    return False


def cleanup_stale_tabs(state):
    """이미 처리가 끝난 PO의 Salesforce 탭과 빈 탭을 닫는다(2026-10-07 사용자 요청: "처리한 창을
    그대로 냅두는데 닫아줘"). 정상 종료한 건은 process_candidate가 닫지만, 프로세스가 강제
    종료된 회차(크래시)는 finally까지 못 가서 탭이 쌓였다. 제목이 'Parts Order: {PO번호}'이고 그
    PO가 상태 파일에서 끝난 상태(DONE_STATUSES)인 탭만 닫는다 - 처리 중이거나 아직 안 한 PO,
    로그인용 홈 탭은 건드리지 않는다."""
    import socket
    try:
        with socket.create_connection(("127.0.0.1", DEBUG_PORT), timeout=2):
            pass
    except OSError:
        return 0                    # 브라우저가 없으면 닫을 것도 없다
    closed = 0
    p = None
    try:
        p, browser = _connect_sf()
        for ctx in browser.contexts:
            for page in list(ctx.pages):
                try:
                    url, title = page.url, (page.title() or "")
                    m = re.match(r"Parts Order:\s*(\d{6,})", title)
                    stale_po = bool(m) and (state.get(m.group(1)) or {}).get("status") in DONE_STATUSES
                    if stale_po or (url == "about:blank" and len(ctx.pages) > 1):
                        sf_left = [pg for pg in ctx.pages if pg is not page and "salesforce.com" in pg.url]
                        if stale_po and not sf_left:
                            # 마지막 Salesforce 탭은 로그인 유지/재사용용이라 닫지 않고 홈으로 되돌린다
                            page.goto(SF_BASE + "/home/home.jsp", wait_until="domcontentloaded", timeout=30000)
                        else:
                            page.close()
                        closed += 1
                except Exception:
                    continue
    except Exception as e:
        log(f"  [경고] 남은 탭 정리 실패(무시): {type(e).__name__}: {e}")
    finally:
        if p:
            try:
                p.stop()
            except Exception:
                pass
    if closed:
        log(f"처리 끝난 PO/빈 탭 {closed}개를 닫음")
    return closed


def search_po_url(page, po_no: str):
    """메일 링크가 없을 때 SF 전역검색으로 Parts Order 레코드 URL을 찾는다."""
    search_box = page.get_by_placeholder("Search...")
    search_box.click()
    search_box.fill(po_no)
    page.get_by_role("button", name="Search", exact=True).click()
    page.wait_for_load_state("networkidle", timeout=15000)
    page.wait_for_timeout(1200)
    links = page.locator(f"a:has-text('{po_no}')")
    if links.count() == 0:
        return None
    href = links.first.get_attribute("href")
    if href and href.startswith("/"):
        return SF_BASE + href
    return href


LINE_RE = re.compile(r"Edit\t(LN-\S+)\t([^\t]+)\t([^\t]+)\t([\d.]+)")
WANT_LABELS = {"Order Type", "Order Status", "Interface To Oracle", "Oracle Order Number",
               "Message For Shipper", "Account", "Case"}


def fetch_po_details(page, po_url: str, retries=4, wait_sec=3):
    page.goto(po_url, wait_until="domcontentloaded", timeout=30000)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    page.wait_for_timeout(wait_sec * 1000)
    if _ensure_sf_login(page):                  # 로그인 화면이었다면 레코드 페이지를 다시 연다
        page.goto(po_url, wait_until="domcontentloaded", timeout=30000)
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except Exception:
            pass
        page.wait_for_timeout(wait_sec * 1000)

    def _read():
        fields = {}
        labels = page.locator("td.labelCol")
        for i in range(labels.count()):
            try:
                lab = labels.nth(i).inner_text().strip()
                if lab in WANT_LABELS:
                    fields[lab] = labels.nth(i).locator(
                        "xpath=following-sibling::td[1]").first.inner_text().strip()
            except Exception:
                continue
        return fields

    fields = _read()
    for attempt in range(retries):
        order_type = fields.get("Order Type")
        if fields.get("Oracle Order Number"):
            break
        # 페이지 로딩이 덜 끝나 Order Type이 아직 빈 값으로 읽히는 경우가 있다
        # (2026-09-04 00383720 실측 - 실제로는 Shipping Only인데 빈 값으로 읽혀
        # skipped_billable로 영구 확정돼버렸다). 빈 값은 "아직 안 뜬 것"으로 보고
        # 반드시 재시도한다 - Billable 등 확정된 값이 나온 뒤에만 스킵 판단을 내린다.
        if order_type in (None, ""):
            page.wait_for_timeout(wait_sec * 1000)
            fields = _read()
            continue
        # Interface Success인데 Oracle Order Number가 아직 안 읽혔으면 재시도
        if order_type == "Shipping Only":
            page.wait_for_timeout(wait_sec * 1000)
            fields = _read()
        else:
            break

    lines = []
    # 2026-10-19: 품목 목록은 SF가 비동기로 채우는 영역이라 'Loading...'일 때 읽으면 0건이 된다
    # (00668611). 고정 sleep 대신 Playwright가 '목록 로딩이 끝날 때까지' 최대 40초 기다리게 한다.
    try:
        page.wait_for_function(
            """() => { for (const d of document.querySelectorAll('div.bRelatedList')) {
                 const t = d.innerText || '';
                 if (t.includes('Parts Order Lines')) return !t.includes('Loading'); }
               return false; }""", timeout=40000)
    except Exception:
        pass            # 아래 기존 읽기/재시도 로직이 그대로 이어받는다
    # 2026-10-16: 페이지 전체에서 'Go to list'를 찾으면 라인이 5개 이하인 PO(라인 목록엔 링크
    # 없음)에서 Parts Order History의 링크를 눌러 이력 페이지로 튄다(00751757/18 - 재전송으로
    # 이력이 생긴 건). 반드시 Parts Order Lines 목록 안의 링크만 본다.
    go_to_list = page.locator("div.bRelatedList:has-text('Parts Order Lines')").locator(
        "a:has-text('Go to list')")
    if go_to_list.count() > 0:
        href = go_to_list.first.get_attribute("href")
        full = (SF_BASE + href) if href and href.startswith("/") else href
        page.goto(full, wait_until="domcontentloaded", timeout=30000)
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except Exception:
            pass
        page.wait_for_timeout(1500)
        body_text = page.locator("body").inner_text()
    else:
        body = page.locator("div.bRelatedList")
        body_text = ""
        for i in range(body.count()):
            try:
                bt = body.nth(i).inner_text()
            except Exception:
                continue
            if "Parts Order Lines" in bt:
                body_text = bt
                break

    for m in LINE_RE.finditer(body_text):
        lines.append((m.group(2).strip(), m.group(3).strip(), m.group(4).strip()))

    # 2026-09-01 실측: Order Type/Oracle Order Number는 다 읽혔는데 관련목록
    # 렌더링이 아직 안 끝나 lines가 0건으로 잡히는 레이스가 있었다(00509872).
    # 품목 0건인 채로 메일을 보내면 안 되므로 몇 초 더 기다려 재확인한다.
    # 2026-10-19 진단으로 확인: SF가 느릴 때 Parts Order Lines 목록이 'Loading...' 상태로 남아
    # 12초(3초x4회) 안에 못 뜨는 경우가 있었다(00668611/00949787). 'Loading'이 보이는 동안은
    # 최대 36초(3초x12회)까지 기다린다. 진짜 빈 목록('No records')이면 기존 횟수만 기다린다.
    line_retry = 0
    while not lines and line_retry < max(retries, 12):
        if line_retry >= retries and "Loading" not in body_text:
            break
        page.wait_for_timeout(wait_sec * 1000)
        body = page.locator("div.bRelatedList")
        body_text = ""
        for i in range(body.count()):
            try:
                bt = body.nth(i).inner_text()
            except Exception:
                continue
            if "Parts Order Lines" in bt:
                body_text = bt
                break
        for m in LINE_RE.finditer(body_text):
            lines.append((m.group(2).strip(), m.group(3).strip(), m.group(4).strip()))
        line_retry += 1

    if not lines:
        # 2026-10-19 진단: 00949787/00668611은 단독으로 읽으면 정상(2라인)인데 스캔에서만
        # "하나도 못 읽음"이 반복됐다. 원인을 잡으려고 실패 순간의 화면 상태를 남긴다.
        try:
            lists = page.locator("div.bRelatedList")
            heads = []
            for i in range(lists.count()):
                try:
                    heads.append(lists.nth(i).inner_text()[:30].replace("\n", " ").replace("\t", " "))
                except Exception:
                    heads.append("?")
            log(f"  [라인 진단] url={page.url[-40:]} title={(page.title() or '')[:30]!r} "
                f"visible={page.evaluate('document.visibilityState')} "
                f"relatedLists={len(heads)} {heads[:8]} body_len={len(body_text)} "
                f"body_head={body_text[:200]!r}")
        except Exception as e:
            log(f"  [라인 진단] 실패: {type(e).__name__}: {e}")

    return fields, lines


# ------------------------------------------------------------- Oracle release
def run_oracle_release(oracle_no: str, verify: bool = False, script: str | None = None) -> dict:
    import tempfile
    fd, out_path = tempfile.mkstemp(suffix=".json", prefix="fse_release_")
    os.close(fd)
    if getattr(sys, "frozen", False):
        # exe로 묶여 돌면 콘다 환경이 없다 - 자기 자신을 릴리즈 모드로 다시 부른다
        cmd = [sys.executable, "--fse-release", oracle_no, out_path]
    else:
        cmd = [PDF_UPDATER_PY, script or ORACLE_RELEASE_SCRIPT, oracle_no, out_path]
    if verify:
        cmd.append("--verify")
    # PYTHONUNBUFFERED: 하위 프로세스가 강제 종료돼도 그때까지의 출력이 남게 한다(2026-10-07,
    # 7973226 크래시 때 출력이 통째로 사라져 원인을 못 봤다)
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    # 2026-11-05(00593547/7985018): capture_output(파이프)로 받다가 600초 타임아웃이 나자
    # subprocess.run이 하위 프로세스를 죽인 뒤에도 그 하위가 띄운 Edge(9342)가 파이프 핸들을
    # 물려받아 쥐고 있어서 스캔 자체가 영원히 멈췄다(스캔 락도 안 풀려 다음 회차들까지 busy).
    # 출력을 임시 파일로 받으면 Edge가 핸들을 쥐어도 기다릴 일이 없고, 타임아웃이어도
    # 그때까지의 출력을 로그에 남길 수 있다(원인 추적용).
    # 타임아웃 600 -> 1200초: 콘다 Edge 콜드스타트+로그인만 ~8분 걸린 날 재시도 중에 잘렸다.
    fo = tempfile.NamedTemporaryFile(prefix="fse_release_out_", suffix=".log", delete=False)
    fe = tempfile.NamedTemporaryFile(prefix="fse_release_err_", suffix=".log", delete=False)
    timed_out = False
    try:
        p = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=fo, stderr=fe,
                             creationflags=0x08750304, env=env)   # CREATE_NO_WINDOW
        try:
            p.wait(timeout=ORACLE_RELEASE_TIMEOUT_SEC)
        except subprocess.TimeoutExpired:
            timed_out = True
            p.kill()
            try:
                p.wait(timeout=30)
            except Exception:
                pass
    finally:
        fo.close()
        fe.close()

    def _read(path):
        try:
            with open(path, encoding="utf-8", errors="replace") as f:
                return f.read()
        except Exception:
            return ""
    stdout, stderr = _read(fo.name), _read(fe.name)
    for path in (fo.name, fe.name):
        try:
            os.remove(path)
        except Exception:
            pass                       # Edge가 핸들을 쥐고 있으면 못 지움 - 임시폴더라 무시
    for line in stdout.splitlines():
        if line.strip():
            log("   " + line.rstrip()[:200])
    if timed_out:
        log(f"   [타임아웃] 오라클 release가 {ORACLE_RELEASE_TIMEOUT_SEC}초 안에 안 끝나 강제 종료"
            + (f" / stderr 끝: {stderr.strip()[-300:]}" if stderr.strip() else ""))
        try:
            os.remove(out_path)
        except Exception:
            pass
        return {"status": "timeout"}
    try:
        with open(out_path, encoding="utf-8") as f:
            res = json.load(f)
    except Exception:
        res = {"status": "no_result", "stderr": stderr[-800:]}
    finally:
        try:
            os.remove(out_path)
        except Exception:
            pass
    return res


def start_oracle_warmup():
    """2026-11-05: FSE PO 우선 처리. 처리할 새 FSE PO가 보이는 즉시 오라클 전용 Edge(9342)
    기동+로그인을 백그라운드로 먼저 시작한다(SF 조회와 병렬). 실제 release는
    fse_po_oracle_release.py가 이 워밍업의 락이 풀리길 기다렸다가 바로 Create Pick Wave로 간다.
    이미 다른 FSE 릴리즈가 돌고 있으면 워밍업 쪽이 알아서 생략한다. 실패해도 본 처리엔 영향 없음."""
    try:
        if getattr(sys, "frozen", False):
            cmd = [sys.executable, "--fse-release", "--warmup", os.devnull]
        else:
            cmd = [PDF_UPDATER_PY, ORACLE_RELEASE_SCRIPT, "--warmup", os.devnull]
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=0x08750304, env=env)
        log("오라클 워밍업 시작(FSE PO 전용 Edge 기동+로그인을 SF 조회와 동시에 진행)")
    except Exception as e:
        log(f"[경고] 오라클 워밍업 시작 실패(무시하고 진행): {type(e).__name__}: {e}")


KEEPALIVE_STAMP = os.path.join(SCRIPT_DIR, "_fse_po_keepalive_last.txt")
KEEPALIVE_INTERVAL_SEC = 9 * 60   # 스캔(10분 간격)마다 - 약간의 시각 오차를 감안해 9분
KEEPALIVE_HOURS = (7, 19)   # 07:00~18:59에만


def maybe_oracle_keepalive():
    """2026-12-02: 오라클 세션이 30~40분 무활동이면 끊겨, 그 뒤 첫 FSE PO가 SSO 재로그인(30초)을
    물었다. 처리 대상이 없는 스캔 회차마다(10분 간격) `--keepalive`(백그라운드 탭으로 홈 열고
    로그인 확인 후 닫기, 끊겼으면 재로그인)를 띄워 세션을 유지한다. FSE Edge가 꺼져 있으면 하위가
    알아서 생략하고, 다른 FSE 릴리즈가 로그인 중이면 락으로 생략된다. 실패해도 스캔엔 영향 없음."""
    try:
        from datetime import datetime
        now = datetime.now()
        if not (KEEPALIVE_HOURS[0] <= now.hour < KEEPALIVE_HOURS[1]) or now.weekday() >= 5:
            return
        try:
            last = os.path.getmtime(KEEPALIVE_STAMP)
        except OSError:
            last = 0
        if time.time() - last < KEEPALIVE_INTERVAL_SEC:
            return
        with open(KEEPALIVE_STAMP, "w", encoding="utf-8") as f:
            f.write(now.strftime("%Y-%m-%d %H:%M:%S"))
        if getattr(sys, "frozen", False):
            cmd = [sys.executable, "--fse-release", "--keepalive", os.devnull]
        else:
            cmd = [PDF_UPDATER_PY, ORACLE_RELEASE_SCRIPT, "--keepalive", os.devnull]
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=0x08750304, env=env)
        log("오라클 세션 유지(keepalive) 시작 - 백그라운드 탭")
    except Exception as e:
        log(f"[경고] 오라클 세션 유지 시작 실패(무시): {type(e).__name__}: {e}")


# ------------------------------------------------------------- 공통 처리
DONE_STATUSES = ("released", "skipped_billable", "skipped_closed",
                  "skipped_already_sent", "mail_sent_release_pending",
                  "release_failed_final", "shipline_failed_final", "order_type_blank_final",
                  "held")  # held = 사용자 수동 보류(2026-11-30~). 풀려면 state에서 status를 "error"로 바꾸면 다음 스캔이 재처리
# 2026-11-20 사용자: "FSE PO는 항상 묶어서 진행해야해"(릴리즈했으면 회신 메일까지) -
# shipline_failed는 더 이상 종결이 아니다. 다음 스캔이 Manage Shipment Lines만 읽기 전용으로
# 다시 읽어(재릴리즈 없음) 메일까지 보낸다. 3회 연속 못 읽으면 shipline_failed_final.
# 2026-10-06: release -> 메일 순서로 바뀌며 새 상태가 생겼다.
#   release_failed        release 실패라 메일 미발송 -> 스캔이 재시도(최대 3회, RETRY)
#   released_mail_failed  release는 끝났고 메일만 실패 -> 재시도 시 release 건너뜀(RETRY)
#   release_failed_final  3회 실패 -> 사람 확인
#   shipline_failed       백오더 품목을 못 읽음 -> 메일 미발송, 사람 확인
# mail_sent_release_pending은 옛 순서(메일 먼저)로 처리된 과거 건의 상태라 유지.

# mail_sent_release_pending은 "메일은 나갔는데 release가 아직 안 됨"을 뜻한다.
# 이 상태를 DONE_STATUSES에 넣어 스캔에서 자동으로 다시 안 건드리게 한 이유는
# 2026-09-01 실제로 이미 처리된 5건에 중복 메일을 보낸 사고가 있었기 때문 -
# 재시도를 자동화하면 already_sent() 판정에만 의존하게 되는데, 그 판정이
# 놓치는 경우(예: 보낸편지함 검색 범위 밖)가 또 사고로 이어질 수 있다.
# release만 남았으면 fse_po_oracle_release.py를 오라클 오더번호로 직접
# 수동 실행할 것(오라클 release 자체는 재실행해도 안전 - 이미 release된 라인은
# 오라클이 다시 뽑지 않고, 안 뽑힌 라인만 released_lines로 잡힘).


def process_one(page, po_no, subject, sender_name, sender_email, po_link, state, entry_id=None):
    if po_no in state and state[po_no].get("status") in DONE_STATUSES:
        log(f"PO {po_no}: 이미 처리됨({state[po_no]['status']}) - 건너뜀")
        return

    if po_link:
        url = po_link
    else:
        url = search_po_url(page, po_no)
        if url is None:
            log(f"PO {po_no}: ServiceMax 검색 결과 없음 - 건너뜀")
            state[po_no] = {"status": "not_found"}
            return

    fields, lines = fetch_po_details(page, url)
    order_type = fields.get("Order Type", "")
    order_status = fields.get("Order Status", "")

    if order_type == "":
        # 2026-10-08 00494550/00412862: 페이지 로딩이 덜 끝나 Order Type이 빈 값으로 읽힌 걸
        # "Shipping Only 아님"으로 영구 스킵해버렸다(2026-09-04에 한 번 고친 같은 버그의
        # 다른 경로). 빈 값은 '아직 못 읽음'이므로 스킵하지 않고 다음 스캔에서 다시 읽는다.
        n = int((state.get(po_no) or {}).get("blank_attempts", 0)) + 1
        state[po_no] = {"status": "pending_order_type" if n < 6 else "order_type_blank_final",
                        "blank_attempts": n}
        log(f"PO {po_no}: Order Type이 빈 값으로 읽힘({n}회) - 스킵하지 않고 "
            + ("다음 스캔에서 다시 읽음" if n < 6 else "6회 연속 빈 값 - 사람 확인 필요"))
        return

    if order_type != "Shipping Only":
        log(f"PO {po_no}: Order Type={order_type!r} - Shipping Only 아님, 건너뜀"
            f"(Billable Parts Order 등은 이 자동화 대상 아님)")
        state[po_no] = {"status": "skipped_billable", "order_type": order_type}
        return

    # 2026-09-01 실측: 알림 메일은 남아있어도 그 사이 이미 다른 경로로
    # 완료(Closed)/취소(Shipment Complete 등)된 건일 수 있다(00509872 사고) -
    # 그런 건 절대 다시 건드리지 않는다. 다만 "Partial"(라인 일부만 backorder로
    # 남은 건)은 예외 - 사용자 확인(2026-09-01, "남은 backorder도 release
    # 시도"): 메일은 이미 나갔을 것이므로 다시 보내지 않되, 오라클 release만
    # 다시 시도해 남은 라인을 마저 뽑아본다.
    if order_status not in ("Open", "Partial"):
        log(f"PO {po_no}: Order Status={order_status!r} - 완료/취소된 건으로 보임, 건너뜀")
        state[po_no] = {"status": "skipped_closed", "order_type": order_type,
                        "order_status": order_status}
        return

    oracle_no = fields.get("Oracle Order Number", "").strip()
    if not oracle_no:
        log(f"PO {po_no}: Oracle Order Number 아직 없음(인터페이스 미완료) - "
            f"다음 스캔에서 재시도")
        state[po_no] = {"status": "pending_interface", "order_type": order_type}
        return

    # 2026-11-20 (00993168): 우리 릴리즈로 백오더가 생기면 SF가 곧바로 Partial이 된다. 그런데
    # 메일을 아직 못 보낸 건(백오더 판독 실패/메일 실패)까지 아래 'Partial=메일 이미 나감' 분기로
    # 빠져 회신이 영영 안 나갔다. 그런 건은 이 분기를 건너뛰고 정상 흐름(재릴리즈 없이 메일)으로.
    _prev_st = (state.get(po_no) or {}).get("status")
    if order_status == "Partial" and _prev_st not in ("shipline_failed", "released_mail_failed"):
        log(f"PO {po_no}: Order Status=Partial(일부 라인 backorder 남음), "
            f"Oracle#{oracle_no} - 메일 재발송 없이 release만 재시도")
        with RELEASE_LOCK:
            release_result = run_oracle_release(oracle_no)
        release_ok = any(
            (r or {}).get("released_lines")
            for r in (release_result.get("rules") or {}).values()
        )
        state[po_no] = {
            "status": "partial_release_retried",
            "order_type": order_type,
            "order_status": order_status,
            "oracle_no": oracle_no,
            "release": release_result,
            "processed_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        }
        log(f"PO {po_no}: Partial release 재시도 완료"
            f"({'추가로 뽑힘' if release_ok else '더 안 뽑힘 - 재고부족 지속 추정'})")
        return

    if not lines:
        log(f"PO {po_no}: 품목(Parts Order Line)을 하나도 못 읽음 - 정보 누락 상태로 "
            f"메일 보내면 안 되므로 건너뜀(다음 스캔에서 재시도)")
        state[po_no] = {"status": "pending_lines", "order_type": order_type,
                        "oracle_no": oracle_no}
        return

    if not sender_email:
        hit = lookup_sender_email(sender_name)
        if hit:
            sender_name, sender_email = hit
        else:
            log(f"PO {po_no}: 발신자 이메일을 못 구함({sender_name!r}) - CC 없이 발송")

    if not subject:
        subject = f"[External] New Parts Order#  {po_no}, , Expected Receive Date - (직접조회)"

    # 2026-09-01 사고 재발 방지: state 파일은 이 앱이 직접 처리한 것만 기억하므로,
    # 사용자가 수동으로 보냈거나 다른 프로세스가 이미 보낸 건은 state에 없을 수
    # 있다. 발송 직전 반드시 보낸편지함을 실제로 확인한다.
    if already_sent(po_no):
        log(f"PO {po_no}: 보낸편지함에 이미 같은 PO번호로 발송된 메일이 있음 - "
            f"중복 발송 방지를 위해 건너뜀(오라클 release도 이미 끝났을 가능성이 "
            f"높으니 건드리지 않음)")
        state[po_no] = {"status": "skipped_already_sent", "order_type": order_type,
                        "oracle_no": oracle_no}
        return

    msg_shipper = fields.get("Message For Shipper", "").strip()

    # 2026-10-06 사용자 지정 순서로 변경(예전엔 메일 -> release):
    #   1. SF에서 품목 확인(위) -> 2. 오라클 SP/FG release
    #   3. backorder가 남으면 Manage Shipment Lines에서 빠진 품목 확인
    #   4. 오라클 transaction이 끝난 뒤에 메일 회신(백오더 품목 명시)
    # release를 먼저 하므로 release가 실패하면 메일이 안 나가고, release는 재실행해도
    # 안전하다(이미 뽑힌 라인은 오라클이 다시 안 뽑음). 메일 발송만 실패한 경우는
    # 재시도 때 release를 건너뛴다.
    prev = state.get(po_no) or {}
    _set_phase(po_no, "oracle")   # SF 조회 끝 - 여기부터는 오라클 release(자체 타임아웃 있음)
    log(f"PO {po_no}: Order Type=Shipping Only, Oracle#{oracle_no}, "
        f"품목 {len(lines)}건 - 오라클 release 먼저 진행 (다른 건과 겹치면 대기)")
    if prev.get("status") == "released_mail_failed" and prev.get("release"):
        release_result = prev["release"]
        log(f"PO {po_no}: 이전에 release 완료, 메일만 실패한 건 - release 건너뛰고 메일만 재시도")
    elif prev.get("status") == "shipline_failed" and prev.get("release"):
        # 릴리즈는 끝났고 백오더 품목만 못 읽은 건 - 재릴리즈 없이 라인만 다시 읽는다
        release_result = dict(prev["release"])
        log(f"PO {po_no}: 이전에 release 완료, 백오더 품목 판독만 실패한 건 - "
            f"Manage Shipment Lines만 다시 읽고 메일 진행")
        with RELEASE_LOCK:
            v = run_oracle_release(oracle_no, verify=True)
        if v.get("shipment_lines"):
            release_result["shipment_lines"] = v["shipment_lines"]
            release_result.pop("shipline_error", None)
        else:
            release_result["shipline_error"] = v.get("error") or "재판독 실패"
    else:
        with RELEASE_LOCK:
            release_result = None
            if prev.get("status") == "release_failed":
                # 이전 회차에 하위 프로세스가 릴리즈 직후 죽었을 수 있다(2026-10-07
                # 7973226). 재릴리즈 전에 오라클 실제 상태를 먼저 본다.
                v = run_oracle_release(oracle_no, verify=True)
                if (v.get("rules") or {}).get("VERIFY", {}).get("released_lines"):
                    log(f"PO {po_no}: 이미 릴리즈돼 있음(Manage Shipment Lines 확인) - 재릴리즈 없이 진행")
                    release_result = v
            if release_result is None:
                release_result = run_oracle_release(oracle_no)
                _rl = release_result.get("rules") or {}
                if (release_result.get("status") != "done" or (_rl.get("KRP_Pick_Release_SP") or {}).get("error"))                         and not sum(int((r or {}).get("released_lines") or 0) for r in _rl.values()):
                    # 이번 회차에서 하위 프로세스가 실패/크래시 - 실제로는 릴리즈됐을 수 있다
                    v = run_oracle_release(oracle_no, verify=True)
                    if (v.get("rules") or {}).get("VERIFY", {}).get("released_lines"):
                        log(f"PO {po_no}: 릴리즈 단계 실패로 보였지만 오라클에는 이미 릴리즈돼 있음 - 그대로 진행")
                        release_result = v
                    elif (ORACLE_RELEASE_FALLBACK_SCRIPT and os.path.exists(ORACLE_RELEASE_FALLBACK_SCRIPT)
                          and not any((r or {}).get("released_clicked") for r in _rl.values())):
                        # 2026-12-01 전환기 안전장치: Playwright판 실패 + 오라클 미반영(Release Now도 안 누름)
                        # -> Selenium판으로 한 번 더. 결과 JSON 형식이 같아 아래 처리는 그대로.
                        log(f"PO {po_no}: Playwright 릴리즈 실패({release_result.get('status')} / "
                            f"{release_result.get('error') or (_rl.get('KRP_Pick_Release_SP') or {}).get('error')}) "
                            f"- Selenium판으로 한 번 더 시도")
                        release_result = run_oracle_release(oracle_no, script=ORACLE_RELEASE_FALLBACK_SCRIPT)
                        release_result["engine"] = "selenium_fallback"

    rules = release_result.get("rules") or {}
    released_total = sum(int((r or {}).get("released_lines") or 0) for r in rules.values())
    sp_failed = release_result.get("status") != "done" or bool(
        (rules.get("KRP_Pick_Release_SP") or {}).get("error"))
    attempts = int(prev.get("release_attempts", 0)) + (0 if prev.get("release") == release_result else 1)
    base = {
        "order_type": order_type,
        "oracle_no": oracle_no,
        "subject": subject,
        "cc_email": sender_email,
        "release": release_result,
        "release_attempts": attempts,
        "processed_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }

    if sp_failed and released_total == 0:
        # 아무것도 못 뽑았고 기술적으로 실패 - 메일은 보내지 않는다. 다음 스캔에서
        # 재시도(최대 3회), 그 뒤엔 사람이 확인.
        state[po_no] = dict(base, status="release_failed" if attempts < 3 else "release_failed_final")
        log(f"PO {po_no}: 오라클 release 실패({release_result.get('status')}) - 메일 미발송, "
            + ("다음 스캔에서 재시도" if attempts < 3 else "3회 실패 - 사람 확인 필요"))
        return

    backordered = compute_backordered(lines, release_result)
    if backordered is None:
        # 사용자 말로는 "조회 실패는 없다" - 그래도 품목을 모른 채 물류사에 보내면 안 되므로
        # 메일 없이 멈추고 사람이 본다(조용히 틀린 메일이 나가는 것보다 낫다).
        n_sl = int(prev.get("shipline_attempts", 0)) + 1
        final = n_sl >= 3
        state[po_no] = dict(base, status="shipline_failed_final" if final else "shipline_failed",
                            shipline_attempts=n_sl)
        log(f"PO {po_no}: 백오더가 남았는데 Manage Shipment Lines에서 품목을 못 읽음 "
            f"({release_result.get('shipline_error', '라인 없음')}, {n_sl}회) - 메일 미발송, "
            + ("3회 실패 - 사람 확인 필요" if final else "다음 스캔에서 라인만 다시 읽고 메일 재시도"))
        return
    if backordered:
        log(f"PO {po_no}: 백오더 품목 - " + "; ".join(backordered))

    try:
        send_release_mail(subject, oracle_no, lines, msg_shipper, sender_name, sender_email,
                          entry_id, backordered=backordered)
    except Exception as e:
        state[po_no] = dict(base, status="released_mail_failed", error=f"{type(e).__name__}: {e}")
        raise
    state[po_no] = dict(base, status="released", backordered=backordered)
    bo_items = backordered_items(lines, release_result) or []
    if bo_items:
        try:
            write_urgent_items(po_no, oracle_no, sender_name, bo_items)
            state[po_no]["urgent_written"] = True
        except Exception as e:
            log(f"PO {po_no}: Urgent Item 기입 실패({type(e).__name__}: {e}) - 보류, 다음 스캔에서 재시도")
            state[po_no]["urgent_pending"] = {"requester": sender_name,
                                              "items": [list(x) for x in bo_items]}
    log(f"PO {po_no}: 처리 완료(release {released_total}라인, 메일 발송"
        + (f", 백오더 {len(backordered)}품목 표기" if backordered else "")
        + ")")


# 2026-12-01: 건별 진행 단계(스캔 본체가 SF 조회 단계에서 멈춘 건을 골라내는 데 씀)
_PHASE = {}
_PHASE_LOCK = threading.Lock()
SF_STAGE_TIMEOUT_SEC = 240   # SF 조회(로그인 포함) 단계 한도 - 평소 10~60초
_DRIVER_PID = {}             # 2026-12-07: PO별 Playwright 드라이버 PID(죽으면 240초 기다리지 않고 바로 판정)
MAX_STUCK_RESPAWN = 2        # 멈춘 건 때문에 스캔을 끝낼 때 바로 새 스캔을 띄우는 연속 횟수 한도
CLEANUP_TIMEOUT_SEC = 20     # 2026-12-08: 탭 정리/p.stop() 한도 - 드라이버가 죽으면 이 호출이 영원히 안 돌아옴
SCAN_HARD_LIMIT_SEC = 60 * 60  # 2026-12-08: 스캔 프로세스 전체 한도(오라클 release 25분 한도보다 넉넉히, 최후 안전장치)


def _run_with_timeout(fn, timeout, label):
    """fn을 데몬 스레드에서 돌리고 timeout초 넘으면 버리고 넘어간다(데몬이라 프로세스 종료를 막지 않음)."""
    def _body():
        try:
            fn()
        except Exception:
            pass
    t = threading.Thread(target=_body, daemon=True)
    t.start()
    t.join(timeout)
    if t.is_alive():
        log(f"  ({label} {timeout}초 넘게 안 끝남 - 드라이버가 죽은 것으로 보고 건너뜀)")
        return False
    return True


def _spawn_rescan(reason):
    """멈춤/연결끊김으로 처리 못 한 건이 있으면 다음 정기 회차(최대 10분)를 기다리지 않고 새 스캔을 띄운다.
    새 프로세스는 이 프로세스가 끝나 락이 풀릴 때까지 기다렸다 시작(--respawn). 연속 MAX_STUCK_RESPAWN회 한도."""
    n = _respawn_count()
    if n >= MAX_STUCK_RESPAWN:
        log(f"{reason} - 연속 재시도 {MAX_STUCK_RESPAWN}회 소진, 다음 정기 회차에서 재시도")
        return
    try:
        subprocess.Popen([sys.executable, os.path.abspath(__file__), "scan",
                          "--respawn", str(n + 1)], cwd=SCRIPT_DIR,
                         creationflags=0x00718265 | 0x00722243,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        log(f"{reason} - 새 스캔을 바로 띄웁니다({n + 1}/{MAX_STUCK_RESPAWN})")
    except Exception as e:
        log(f"{reason} - 새 스캔 띄우기 실패({e}), 다음 정기 회차에서 재시도")


def _start_hard_watchdog():
    """2026-12-08 (00670793): 드라이버 크래시 뒤 워커 정리(p.stop 등)나 인터프리터 종료 시 스레드 join에서
    프로세스가 끝나지 않아 스케줄러가 이후 회차를 전부 '이미 실행 중'으로 건너뛰었다. 전체 한도를 넘으면 강제 종료."""
    def _wd():
        time.sleep(SCAN_HARD_LIMIT_SEC)
        try:
            log(f"스캔 프로세스가 {SCAN_HARD_LIMIT_SEC // 60}분 넘게 안 끝남 - 강제 종료(다음 회차 막힘 방지)")
            _diag("hard watchdog os._exit")
        finally:
            os._exit(3)
    threading.Thread(target=_wd, daemon=True).start()


def _set_phase(po_no, phase):
    with _PHASE_LOCK:
        _PHASE[po_no] = (phase, time.time())


def process_candidate(c, state, stop_event):
    """워커 스레드 1건 처리 - 자기 전용 Playwright 연결/탭을 새로 열고 끝나면 정리.

    part_order_app.py의 병렬처리(2026-09-02)와 같은 패턴: 워커마다 sync_playwright()
    인스턴스를 따로 띄운다(연결 객체를 스레드끼리 공유하면 충돌). Outlook COM은
    새 스레드마다 CoInitialize가 필요하다([[selenium-stability-hardening]]과 동일 원인).
    """
    po_no = c["po_no"]
    _set_phase(po_no, "sf")
    if stop_event.is_set():
        log(f"PO {po_no}: 브라우저 연결 문제로 이번 회차는 건너뜀 - 다음 스캔에서 재시도")
        return
    import pythoncom
    pythoncom.CoInitialize()
    p = browser = page = None
    reused = False
    try:
        p, browser = _connect_sf()
        with _PHASE_LOCK:
            _DRIVER_PID[po_no] = _driver_pid(p)
        page, reused = _sf_page(browser, need_home=not c["po_link"])
        process_one(page, po_no, c["subject"], c["sender_name"],
                    c["sender_email"], c["po_link"], state, c.get("entry_id"))
    except Exception as e:
        import traceback
        traceback.print_exc()
        msg = str(e)
        log(f"PO {po_no}: 처리 중 예외 - {type(e).__name__}: {msg}")
        # 브라우저가 죽은 거면 남은 건을 계속 돌려봐야 전부 실패한다.
        # 그대로 두면 실패 기록만 잔뜩 쌓이므로 나머지 대기 건은 건너뛴다.
        if "has been closed" in msg or "Target page" in msg or "연결 못함" in msg:
            log("  브라우저 연결이 끊겼습니다 - 남은 대기 건은 스킵합니다. "
                "[브라우저 열기] 후 다시 실행하세요.")
            stop_event.set()
        else:
            with STATE_LOCK:
                state[po_no] = {"status": "error", "error": msg}
    finally:
        # 2026-12-08: 드라이버가 죽은 뒤엔 page.goto/close·p.stop()이 영원히 안 돌아올 수 있다 -> 시간 제한
        _save_state_locked(state)
        if page:
            ok = _run_with_timeout(lambda: _release_sf_page(page, reused), CLEANUP_TIMEOUT_SEC,
                                   f"PO {po_no} 탭 정리")
            if not ok and reused:      # 정리가 멈췄으면 홈 탭 락을 대신 풀어 다른 건이 안 막히게
                try:
                    HOME_TAB_LOCK.release()
                except Exception:
                    pass
        if p:
            _run_with_timeout(lambda: p.stop(), CLEANUP_TIMEOUT_SEC, f"PO {po_no} Playwright 종료")
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


LOCK_PATH = os.path.join(SCRIPT_DIR, "fse_po_release.lock")


def _respawn_count():
    """'scan --respawn N'으로 띄워진 회차면 N, 아니면 0."""
    try:
        i = sys.argv.index("--respawn")
        return int(sys.argv[i + 1])
    except (ValueError, IndexError):
        return 0


def acquire_single_instance():
    """scan/direct가 동시에 둘 이상 돌지 않게 하는 잠금(2026-10-06 추가).

    주기 실행(작업 스케줄러)에서 앞 회차가 아직 오라클 release 중인데 다음 회차가
    시작하면 같은 PO를 동시에 처리해 release/메일이 중복될 수 있다. 파일 바이트 잠금은
    프로세스가 죽으면 OS가 알아서 풀어주므로 stale 잠금이 남지 않는다.
    잠금을 잡은 파일 핸들을 반환(프로세스 종료까지 유지), 이미 실행 중이면 None."""
    import msvcrt
    f = open(LOCK_PATH, "a+")
    try:
        f.seek(0)
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


_DIAG_TRACE_PATH = os.path.join(SCRIPT_DIR, "_diag_fse_scan_trace.log")


def _diag(stage):
    """2026-10-27 진단용: 매시 :20 회차가 '후보 N건' 줄도 못 쓰고 1초 만에 사라지는
    원인(시작 직후 Playwright EPIPE만 남음)을 잡으려고 단계별 도달 기록을 남긴다.
    원인 확정 후 제거 예정."""
    try:
        with open(_DIAG_TRACE_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] pid={os.getpid()} ppid={os.getppid()} {stage}\n")
    except Exception:
        pass


def main():
    mode = sys.argv[1] if len(sys.argv) > 1 else "scan"
    _diag(f"start mode={mode}")
    import atexit, faulthandler
    atexit.register(_diag, "exit(정상 종료 경로)")
    init_headless_if_needed()
    try:
        faulthandler.enable(file=sys.stderr)
    except Exception:
        pass
    if mode in ("scan", "direct"):
        _lock = acquire_single_instance()      # 프로세스 끝날 때까지 참조 유지
        if _lock is None and _respawn_count():
            # 2026-12-07: 멈춘 회차가 띄운 재시도 스캔 - 앞 프로세스가 끝나 락이 풀릴 때까지 최대 90초 대기
            for _ in range(45):
                time.sleep(2)
                _lock = acquire_single_instance()
                if _lock is not None:
                    break
        if _lock is None:
            _diag("lock busy - skip")
            log("이미 다른 fse_po_release가 실행 중 - 이번 회차는 건너뜀")
            return
        if mode == "scan":
            _start_hard_watchdog()
    _diag("lock ok")
    state = load_state()

    if mode == "cutoff":
        # 기준시각 설정은 Salesforce에 붙을 필요가 없다
        from datetime import datetime as _dt
        when = (_dt.strptime(sys.argv[2], "%Y-%m-%d %H:%M:%S")
                if len(sys.argv) > 2 else _dt.now())
        save_state(set_only_after(state, when))
        log(f"이 시각 이후에 온 메일만 처리합니다: {when:%Y-%m-%d %H:%M:%S}")
        return

    if mode == "scan":
        retry_pending_urgent(state)
        _diag("cleanup_stale_tabs 시작")
        cleanup_stale_tabs(state)
        _diag("cleanup_stale_tabs 끝 / scan_new_mails 시작")
        candidates = scan_new_mails(only_after=get_only_after(state))
        _diag(f"scan_new_mails 끝 ({len(candidates)}건)")
        # error도 다시 시도한다. 예전엔 한 번 error가 박히면 영영 건너뛰어서
        # 브라우저가 잠깐 닫힌 것만으로 그 주문이 조용히 누락됐다
        # (2026-09-02: 브라우저가 닫히며 5건이 줄줄이 error로 기록됨).
        # 메일 재발송은 already_sent()가 보낸편지함으로 막으므로 안전하다.
        # pending_lines도 여기 없으면 영원히 안 건드려진다(2026-09-03 00970733로
        # 실제 발견 - 스캔 순간 관련목록 렌더링이 안 끝나 lines=0으로 한 번 걸리면
        # DONE_STATUSES에도 없고 RETRY에도 없어서 다음 스캔부터 그냥 통째로 무시됨).
        RETRY = ("pending_interface", "pending_lines", "error",
                 "release_failed", "released_mail_failed", "pending_order_type",
                 "shipline_failed")
        pending = [c for c in candidates if c["po_no"] not in state
                   or state[c["po_no"]].get("status") in RETRY]

        # 파트오더앱(엔지니어10대리님 건)이 만든 Billable Parts Order는 FSE 플로우
        # 대상이 아니다. 그 알림 메일도 FSE PO 폴더로 같이 들어오는데, SF를
        # 조회해서 Order Type으로 거르기 전에 번호만으로 먼저 쳐낸다 -
        # 조회 자체를 안 하면 잘못 읽어 물류사에 중복 출고요청이 나갈 여지가 없다
        # (2026-09-02 사용자 지시: "billable은 무시해야해").
        own = known_billable_po_numbers()
        skipped_own = [c for c in pending if c["po_no"] in own]
        for c in skipped_own:
            state[c["po_no"]] = {"status": "skipped_billable",
                                 "reason": "파트오더앱이 만든 Billable 건",
                                 "processed_at": time.strftime("%Y-%m-%d %H:%M:%S")}
            log(f"PO {c['po_no']}: 파트오더앱(Billable) 건 - 건너뜀")
        if skipped_own:
            save_state(state)
        pending = [c for c in pending if c["po_no"] not in own]

        if pending:
            show_console()
        log(f"FSE PO 폴더 스캔: 후보 {len(candidates)}건 중 처리 대상 {len(pending)}건 "
            f"(최대 {MAX_PARALLEL_FSE}건 동시 처리, 오라클 릴리즈도 {MAX_PARALLEL_RELEASE}건 동시)")
        if not pending:
            maybe_oracle_keepalive()           # 2026-12-02: PO 없는 회차엔 오라클 세션만 살려둠
        if pending:
            start_oracle_warmup()              # 2026-11-05: 오라클 로그인을 SF 조회와 병렬로 먼저
            ensure_sf_browser()
            cleanup_stale_tabs(state)          # 방금 띄운 브라우저의 빈 탭(about:blank) 등 정리
            stop_event = threading.Event()
            # 2026-12-01: 예전엔 ex.map으로 전부 끝날 때까지 무제한 대기 -> SF 조회 한 건이 멈추면
            # 스캔 전체가 안 끝나고 다음 회차들까지 '이미 실행 중'으로 밀렸다(00299918). 이제 SF 조회
            # 단계에서 SF_STAGE_TIMEOUT_SEC를 넘긴 건은 error로 기록(다음 스캔이 자동 재시도)하고,
            # 나머지가 끝나면 스캔을 끝낸다. 오라클 release 단계는 자체 타임아웃이 있어 기다린다.
            ex = ThreadPoolExecutor(max_workers=MAX_PARALLEL_FSE)
            futs = {ex.submit(process_candidate, c, state, stop_event): c["po_no"] for c in pending}
            stuck = []
            while True:
                running = [f for f in futs if not f.done()]
                if not running:
                    break
                for f in running:
                    po = futs[f]
                    with _PHASE_LOCK:
                        ph = _PHASE.get(po)
                        dpid = _DRIVER_PID.get(po)
                    if not ph or ph[0] != "sf" or po in stuck:
                        continue
                    # 2026-12-07: 드라이버(node)가 죽으면 파이썬 호출은 영원히 안 돌아온다 - 바로 판정
                    dead = time.time() - ph[1] > 5 and _driver_dead(dpid)
                    if dead or time.time() - ph[1] > SF_STAGE_TIMEOUT_SEC:
                        stuck.append(po)
                        why = ("Playwright 드라이버가 죽음(SF 연결 끊김)" if dead
                               else f"SF 조회 {SF_STAGE_TIMEOUT_SEC}초 초과(멈춤)")
                        log(f"PO {po}: {why} - 이번 회차는 포기하고 곧바로 새 스캔으로 재시도")
                        with STATE_LOCK:
                            state[po] = {"status": "error", "error": why,
                                         "processed_at": time.strftime("%Y-%m-%d %H:%M:%S")}
                        _save_state_locked(state)
                # 멈춘 건 말고 실제로 진행 중인 건이 없으면(남은 건은 멈춘 건이거나 그 뒤에서 대기 중) 끝낸다
                if stuck:
                    with _PHASE_LOCK:
                        active = [f for f in running if futs[f] not in stuck and futs[f] in _PHASE]
                    if not active:
                        waiting = [futs[f] for f in running if futs[f] not in stuck]
                        if waiting:
                            log(f"  대기 중이던 {waiting}는 다음 스캔에서 처리")
                        break
                time.sleep(2)
            ex.shutdown(wait=False, cancel_futures=True)
            finish_console()
            # 2026-12-07: 멈춘 건이 있으면 다음 정기 회차를 기다리지 않고 바로 새 스캔.
            # 2026-12-08 (00670793): 브라우저 연결 끊김으로 남은 건을 스킵한 경우도 바로 새 스캔
            # (예전엔 '다음 회차에서'였는데 그 프로세스가 안 끝나 다음 회차들이 전부 막혔다).
            if stuck:
                _spawn_rescan(f"멈춘 SF 조회 {stuck}")
            elif stop_event.is_set():
                _spawn_rescan("브라우저 연결 끊김으로 처리 못 한 건 있음")
            # 멈춘/죽은 Playwright 스레드가 남아 있으면 정상 return 시 인터프리터 종료가 그 스레드 join에서
            # 영원히 멈춘다(2026-12-08 10시 회차). 상태는 이미 저장됐으니 항상 바로 프로세스를 끝낸다.
            _diag("scan 끝 - os._exit")
            os._exit(0)
        return

    if mode == "direct":
        if len(sys.argv) < 3:
            print("사용법: python fse_po_release.py direct <PO_NO>")
            sys.exit(1)
        po_no = sys.argv[2]
        # 2026-10-19: 원본 알림 메일이 FSE PO 폴더에 있으면 찾아서 전체회신으로 보낸다
        # (예전엔 entry_id를 안 넘겨 항상 새 메일로 나가 엔지니어/CC가 빠졌다 - 00083600).
        d_subject, d_name, d_email, d_link, d_entry = "", "", "", None, None
        try:
            for c in scan_new_mails(max_age_hours=240):
                if c["po_no"] == po_no:
                    d_subject, d_name, d_email = c["subject"], c["sender_name"], c["sender_email"]
                    d_link, d_entry = c["po_link"], c["entry_id"]
                    log(f"PO {po_no}: 원본 알림 메일 찾음 -> 전체회신으로 발송 ({d_name})")
                    break
            else:
                log(f"PO {po_no}: 원본 알림 메일을 못 찾음 - 새 메일로 발송됨")
        except Exception as e:
            log(f"PO {po_no}: 원본 메일 조회 실패({e}) - 새 메일로 발송됨")
        ensure_sf_browser()
        p, browser = _connect_sf()
        page, reused = None, False
        try:
            page, reused = _sf_page(browser, need_home=True)
            process_one(page, po_no, d_subject or None, d_name, d_email, d_link, state, d_entry)
            save_state(state)
        finally:
            # 내가 쓴 탭만 정리하고 연결을 끊는다(재사용한 홈 탭은 홈으로 되돌림). browser.close()를
            # 하면 붙어 있는 Edge 자체를 건드려 다른 탭 작업까지 같이 죽을 수 있다.
            _release_sf_page(page, reused) if page else None
            p.stop()
        return

    print(f"알 수 없는 모드: {mode} (scan 또는 direct 사용)")
    sys.exit(1)


if __name__ == "__main__":
    main()
