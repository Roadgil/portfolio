# -*- coding: utf-8 -*-
"""
sco_cancel_watcher_playwright.py - SCO 취소 자동화 (Playwright판, 2026-12-01 sco_cancel_watcher.py에서 이관)

업무 규칙은 Selenium판 그대로(매달 마지막 영업일 10시, Open SO/TO 리포트 -> KRP/SCO/Days Open 30~90/
7로 시작하는 TO -> Manage Transfer Orders에서 라인별로: 전부 빈칸이면 Cancel Line, Shipped=Received=
Delivered면 Requested를 그 값으로 수정, 애매하면 확인 필요 -> Submit). 자세한 배경·실측 메모는
백업 폴더의 Selenium판 docstring/주석 참고.

브라우저와 무관한 부분(로그·상태·메일·말일 판정·리포트 조회/파싱·재시도 헬퍼)은 Selenium판 코드를
그대로 복사했고, 오라클 화면 조작만 Playwright로 옮겼다(선택자/대기값 동일).

실행:
  python sco_cancel_watcher_playwright.py                 # 스케줄러(말일만 실제 실행)
  python sco_cancel_watcher_playwright.py --force         # 말일 아니어도 실행
  python sco_cancel_watcher_playwright.py --dry-run --to 7985540   # 확인 전용(아무것도 안 누름)
"""

from __future__ import annotations

import os
import re
import sys
import time
from datetime import datetime, timedelta

ICBL_DIR = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\10. 수입\인천관세법인 C.I 확인"
)
sys.path.insert(0, ICBL_DIR)
from icbl_ci_watcher_playwright import (  # noqa: E402
    ensure_edge_running,
    get_oracle_driver_isolated,
    close_driver,
    is_session_dead_error,
    atomic_write_json,
    read_json_state,
    exc_detail,
    recover_oracle_login,
    ORACLE_HOME_URL,
    tasks_panel_open,
    _wait_find,
    By,
    visible,
    set_edge_owner,
)

# 전용 Edge(포트/프로필) - Selenium판과 같은 owner
set_edge_owner("sco_cancel_watcher")

# ==============================================================
# 경로/설정
# ==============================================================
ROOT = os.path.dirname(__file__)
LOG_PATH = os.path.join(ROOT, "sco_cancel_watcher.log")
STATE_PATH = os.path.join(ROOT, "_processed_lines.json")
LOCK_FILE_PATH = os.path.join(ROOT, "_watcher.lock")
REPORT_ARCHIVE_DIR = os.path.join(ROOT, "리포트_보관")

OUTLOOK_PARENT_SUBFOLDER = "Operation"
OUTLOOK_SUBFOLDER = "Transfer order report"

SHIP_FROM_ORG = "KRP"
LINE_TYPE = "SCO"
DAYS_OPEN_MIN = 30
# 2026-08-01 사용자 요청: Days Open이 90일을 넘는 건은 이 자동화 대상에서
# 제외(별도 처리가 필요해서) - 30~90일 구간만 대상으로 좁힘.
DAYS_OPEN_MAX = 90

ALERT_MAIL_TO = "yoongil.chae@candelamedical.com"


# ==============================================================
# 유틸 (다른 watcher들과 동일 패턴)
# ==============================================================
def log(msg: str):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    print(line)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def load_state() -> dict:
    """2026-08-06: 예전에는 파일이 깨져 있으면 빈 상태({})를 돌려줬는데, 그건
    "아직 아무 TO도 취소 제출 안 했다"는 뜻이라 이미 제출한 건을 다시 제출하게
    된다 - 파일이 있는데 깨졌으면 회차를 중단시킨다(파일 자체가 없는 첫 실행은
    예전처럼 {}로 정상 진행)."""
    return read_json_state(STATE_PATH, "SCO 취소 처리 이력", strict=True)


def save_state(state: dict):
    # 2026-08-06: open("w")는 파일을 먼저 비우므로 쓰는 도중 죽으면 이력이
    # 깨진다 - 임시 파일에 쓰고 바꿔치기하는 원자적 저장으로 변경.
    atomic_write_json(STATE_PATH, state)


def _acquire_singleton_lock():
    import msvcrt
    f = open(LOCK_FILE_PATH, "a+")
    try:
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


def _release_singleton_lock(f):
    import msvcrt
    try:
        f.seek(0)
        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
        f.close()
    except Exception as e:
        # 2026-08-06: 락이 안 풀리면 다음 회차부터 계속 "이미 실행 중"으로
        # 스킵돼 자동화가 멈추는데 원인이 로그에 안 남았다. 동작은 그대로 두고
        # 흔적만 남긴다.
        log(f"[경고] 실행 락 해제 실패({type(e).__name__}: {e}) - 다음 회차가 "
            f"'이미 실행 중'으로 스킵되면 {os.path.basename(LOCK_FILE_PATH)}를 확인하세요")


# 2026-08-10 사용자 요청: 자동 발송/초안 메일 글꼴을 굴림 -> 맑은 고딕으로 통일.
# 평문(.Body)으로 만들던 메일은 Outlook의 평문 기본 글꼴을 따라가므로,
# HTML 본문으로 만들어 글꼴을 명시한다.
MAIL_FONT_CSS = "font-family:'맑은 고딕',Malgun Gothic,sans-serif;font-size:10.0pt"


def mail_text_to_html(text: str) -> str:
    """평문 본문을 맑은 고딕 HTML로 감싼다.
    HTML은 연속 공백을 하나로 줄이므로 들여쓰기가 뭉개지지 않도록 2칸 이상
    연속 공백은 &nbsp;로 보존한다."""
    import html as html_module
    esc = html_module.escape(str(text or ""))
    esc = esc.replace("\r\n", "\n").replace("\r", "\n")
    esc = re.sub(r"  +", lambda mm: "&nbsp;" * len(mm.group()), esc)
    esc = esc.replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
    return f'<div style="{MAIL_FONT_CSS}">' + esc.replace("\n", "<br>") + "</div>"


def send_alert(subject: str, body: str):
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = ALERT_MAIL_TO
    mail.Subject = subject
    mail.HTMLBody = mail_text_to_html(body)
    mail.Save()
    log(f"알림 메일 초안 저장: {subject}")



def is_last_business_day_of_month(d: datetime) -> bool:
    """d가 그 달의 마지막 영업일(평일)인지 확인. 한국 공휴일은 고려하지 않음
    (주말만 제외) - 필요하면 나중에 공휴일 리스트를 추가할 것."""
    # 2026-10-30: 예전엔 "내일이 같은 달이면 False"로 먼저 빠져서 말일(31일)이
    # 주말인 달(예: 10/31 토)엔 금요일에도 안 돌았다. 그 조건을 제거.
    # 이 달의 마지막 날짜부터 거꾸로 평일(월~금)을 찾는다
    last_day = d.replace(day=1) + timedelta(days=32)
    last_day = last_day.replace(day=1) - timedelta(days=1)
    while last_day.weekday() >= 5:  # 5=토, 6=일
        last_day -= timedelta(days=1)
    return d.date() == last_day.date()


# ==============================================================
# 1) Outlook에서 최신 리포트 첨부 가져오기
# ==============================================================
def fetch_latest_report() -> str:
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    root = None
    for acc in outlook.Folders:
        try:
            inbox = acc.Folders["받은 편지함"]
        except Exception:
            continue
        try:
            op = inbox.Folders[OUTLOOK_PARENT_SUBFOLDER]
            target = op.Folders[OUTLOOK_SUBFOLDER]
            root = target
            break
        except Exception:
            continue

    if root is None:
        raise RuntimeError(
            f"Outlook 폴더를 못 찾음: 받은 편지함 > {OUTLOOK_PARENT_SUBFOLDER} > {OUTLOOK_SUBFOLDER}"
        )

    items = root.Items
    items.Sort("[ReceivedTime]", True)
    latest = items[0]

    if latest.Attachments.Count == 0:
        raise RuntimeError(f"최신 리포트 메일에 첨부가 없음: {latest.Subject} ({latest.ReceivedTime})")

    os.makedirs(REPORT_ARCHIVE_DIR, exist_ok=True)
    att = latest.Attachments(1)
    stamp = datetime.now().strftime("%Y%m%d")
    save_path = os.path.join(REPORT_ARCHIVE_DIR, f"TransferOrderReport_{stamp}.xls")
    att.SaveAsFile(save_path)
    log(f"리포트 저장: {save_path} (메일 수신: {latest.ReceivedTime})")
    return save_path


# ==============================================================
# 2) 리포트 파싱 -> 대상 TO별 라인 목록
# ==============================================================
def parse_candidates(xls_path: str) -> dict:
    import pandas as pd

    df = pd.read_excel(xls_path, sheet_name=0, header=13)
    cols = df.columns

    def find_col(name):
        for c in cols:
            if isinstance(c, str) and c.strip() == name:
                return c
        raise RuntimeError(f"리포트에서 컬럼을 못 찾음: {name}")

    c_ship_from = find_col("Ship From Org(U)")
    c_line_type = find_col("Line Type(U)")
    c_so_num = find_col("So Number(U)")
    c_days_open = find_col("Days Open")
    c_item = find_col("Item(U)")

    df[c_so_num] = df[c_so_num].astype(str)
    days_open_num = pd.to_numeric(df[c_days_open], errors="coerce")
    sub = df[
        (df[c_ship_from] == SHIP_FROM_ORG)
        & (df[c_line_type] == LINE_TYPE)
        & (days_open_num >= DAYS_OPEN_MIN)
        & (days_open_num <= DAYS_OPEN_MAX)
        & (df[c_so_num].str.startswith("7"))
    ]

    result = {}
    for _, row in sub.iterrows():
        to_num = row[c_so_num]
        result.setdefault(to_num, []).append({
            "item": row[c_item],
            "days_open": row[c_days_open],
        })
    return result



# ==============================================================
# 3) 오라클 Manage Transfer Orders (Playwright) - 2026-12-01 Selenium판에서 이관
#    선택자/판정/대기시간은 Selenium판 실측값 그대로. driver = Playwright Page.
# ==============================================================
_JS_CLICK_BY_TEXTCONTENT = """
    ([text, tags]) => {
        var els = document.querySelectorAll(tags.split(',').map(function(s){return s.trim();}).join(','));
        for (var i=0;i<els.length;i++){
            var t = (els[i].textContent || '').replace(/\\s+/g, ' ').trim();
            if (t === text) {
                var rect = els[i].getBoundingClientRect();
                if (rect.width>0 && rect.height>0){
                    els[i].scrollIntoView(true);
                    els[i].click();
                    return true;
                }
            }
        }
        return false;
    }
"""


def _body_text(driver) -> str:
    try:
        return driver.inner_text("body")
    except Exception:
        return ""


def _select_task_category(driver, category: str) -> bool:
    """Tasks 패널 카테고리 드롭다운을 category로 바꾼다(Selenium판 설명 참고 - 다른 자동화가
    'Shipments'를 골라둔 상태를 물려받으면 'Manage Transfer Orders' 링크가 영영 안 보임).
    실제로 바꿨으면 True."""
    try:
        sels = visible(driver.locator("xpath=//select[option[normalize-space(text())='Inventory']]"))
        if sels.count() == 0:
            return False
        sel = sels.first
        current = (sel.evaluate("s => (s.options[s.selectedIndex] || {}).text || ''") or "").strip()
        if current == category:
            return False
        sel.select_option(label=category)
        log(f"  Tasks 패널 카테고리 변경: {current!r} -> {category!r}")
        return True
    except Exception as e:
        log(f"  [경고] Tasks 패널 카테고리 선택 실패(무시하고 계속): {type(e).__name__}: {e}")
        return False


def _click_by_textcontent(driver, text: str, tags: str = "button, a, span", timeout: float = 8.0) -> bool:
    """accesskey 밑줄로 텍스트가 쪼개진 ADF 버튼을 textContent 완전일치로 찾아 클릭."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        if driver.evaluate(_JS_CLICK_BY_TEXTCONTENT, [text, tags]):
            return True
        time.sleep(0.5)
    return False


def _click_containing_text_ancestor_link(driver, text: str) -> bool:
    """텍스트 노드가 정확히 text인 요소 -> 가장 가까운 클릭 가능한 조상 클릭."""
    return bool(driver.evaluate(r"""
        (text) => {
            var walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
            var node;
            while ((node = walker.nextNode())) {
                if (node.nodeValue.trim() === text) {
                    var el = node.parentElement, target = el, cur = el;
                    for (var i=0; i<6 && cur; i++) {
                        if (cur.tagName === 'A' || cur.tagName === 'BUTTON' ||
                            cur.hasAttribute('onclick') || cur.getAttribute('role') === 'button' ||
                            cur.getAttribute('role') === 'link') { target = cur; break; }
                        cur = cur.parentElement;
                    }
                    var rect = target.getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0) {
                        target.scrollIntoView(true); target.click(); return true;
                    }
                }
            }
            return false;
        }""", text))


def _click_link_containing(driver, text: str) -> bool:
    """<a> 중 textContent에 text가 포함된 것을 클릭('Inventory Management (Classic)' 타일)."""
    return bool(driver.evaluate(r"""
        (text) => {
            var links = document.querySelectorAll("a");
            for (var i=0;i<links.length;i++){
                var t = (links[i].textContent || "").replace(/\s+/g, " ").trim();
                if (t.indexOf(text) !== -1) {
                    var rect = links[i].getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0) {
                        links[i].scrollIntoView(true); links[i].click(); return true;
                    }
                }
            }
            return false;
        }""", text))


def navigate_to_manage_transfer_orders(driver):
    """Home -> Supply Chain Execution -> Inventory Management (Classic) -> Tasks(Inventory 카테고리)
    -> Manage Transfer Orders. 재시도 5회(2회차부터 20초 쉼), 대기/폴링 간격은 Selenium판 실측값."""
    last_err = None
    for attempt in range(5):
        try:
            if attempt > 0:
                time.sleep(20)
            driver.goto(ORACLE_HOME_URL, wait_until="commit", timeout=60_000)
            time.sleep(6)
            _click_containing_text_ancestor_link(driver, "Supply Chain Execution")
            time.sleep(3)

            im_ok = False
            for _ in range(2):
                _click_link_containing(driver, "Inventory Management (Classic)")
                deadline = time.time() + 20
                while time.time() < deadline:
                    time.sleep(1)
                    if "Inventory Organization" in _body_text(driver):
                        im_ok = True
                        break
                if im_ok:
                    break
            if not im_ok:
                raise RuntimeError("Inventory Management 화면으로 못 넘어감")
            time.sleep(8)   # 텍스트가 보인 뒤 이벤트 핸들러가 붙기까지 여유(실측)

            ok = False
            for tasks_attempt in range(2):
                tasks_icon = _wait_find(driver, By.XPATH, "//img[@title='Tasks']", timeout=25)
                if not tasks_panel_open(driver):   # 토글 - 열려 있으면 누르지 않음
                    tasks_icon.evaluate("e => e.click()")
                deadline = time.time() + 28
                while time.time() < deadline:
                    time.sleep(4)   # 촘촘한 폴링이 패널 렌더를 방해한 실측 -> 4초 간격
                    if _select_task_category(driver, "Inventory"):
                        continue
                    ok = bool(driver.evaluate("""() => {
                        var links = document.querySelectorAll("a");
                        for (var i=0;i<links.length;i++){
                            if ((links[i].textContent||"").trim() === "Manage Transfer Orders"){
                                links[i].scrollIntoView(true); links[i].click(); return true;
                            }
                        }
                        return false;
                    }"""))
                    if ok:
                        break
                if ok:
                    break
                log(f"[경고] Tasks 패널이 안 열림(시도 {tasks_attempt + 1}/2) - 재클릭")
            if not ok:
                try:
                    driver.screenshot(path=os.path.join(ROOT, f"_debug_fail_attempt{attempt + 1}.png"))
                except Exception:
                    pass
                raise RuntimeError("'Manage Transfer Orders' 링크를 못 찾음")
            time.sleep(6)
            return
        except Exception as e:
            last_err = e
            log(f"[경고] Manage Transfer Orders 네비게이션 실패(시도 {attempt + 1}/5): {e}")
    raise last_err


# 2026-12-01 실측(TO 7986703, 이미 전부 취소된 TO): 검색이 정상으로 됐는데 결과가 없으면 오라클은
# "No data to display"가 아니라 "No results found."를 보여준다(Line Status=Open 조건). 예전엔 이
# 문구를 몰라 '판정 불가' 에러로 떨어졌다(Selenium판도 동일) - 둘 다 '진짜 없음'으로 본다.
_NO_RESULT_TEXTS = ("No data to display", "No results found.")


def _no_result(text: str) -> bool:
    return any(t in text for t in _NO_RESULT_TEXTS)


def search_transfer_order(driver, to_number: str) -> bool:
    """검색 후 Edit Transfer Order 화면이면 True, 'No data to display'(진짜 없음)면 False,
    'No search conducted'에 끝내 머물면 예외(판정 불가 - 2026-08-31 Selenium판 규칙 그대로)."""
    def _find_to_input():
        idx = driver.evaluate("""() => {
            var els = document.querySelectorAll("input[type='text']");
            for (var i=0;i<els.length;i++){
                var r = els[i].getBoundingClientRect();
                if ((els[i].getAttribute('aria-label')||'').trim() === 'Transfer Order' && r.width>0 && r.height>0)
                    return els[i].id || ('__idx__' + i);
            }
            return null;
        }""")
        if not idx:
            return None
        if idx.startswith("__idx__"):
            return driver.locator("input[type='text']").nth(int(idx[7:]))
        return driver.locator(f"[id='{idx}']").first

    deadline0 = time.time() + 15
    while time.time() < deadline0 and _find_to_input() is None:
        time.sleep(1)

    typed_ok = False
    for _ in range(6):
        to_input = _find_to_input()
        if to_input is None:
            time.sleep(1)
            continue
        try:
            to_input.click()
            to_input.press("Control+a")
            to_input.press("Backspace")
            to_input.press_sequentially(to_number, delay=40)
        except Exception:
            pass
        time.sleep(0.8)
        to_input2 = _find_to_input()
        if to_input2 is not None and to_input2.input_value() == to_number:
            typed_ok = True
            break
        if to_input2 is not None:   # 키 입력이 씹혔으면 JS로 값 + input/change 이벤트
            to_input2.evaluate("""(el, val) => {
                var s = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
                s.call(el, val);
                el.dispatchEvent(new Event('input', {bubbles: true}));
                el.dispatchEvent(new Event('change', {bubbles: true}));
            }""", to_number)
            time.sleep(0.8)
            to_input3 = _find_to_input()
            if to_input3 is not None and to_input3.input_value() == to_number:
                typed_ok = True
                break
        time.sleep(1)
    if not typed_ok:
        raise RuntimeError(f"Transfer Order 검색창에 값 입력 실패: {to_number}")

    def _click_search():
        btns = visible(driver.locator("xpath=//*[normalize-space(text())='Search']"))
        if btns.count() == 0:
            return False
        try:
            btns.first.click(timeout=5_000)
        except Exception:
            btns.first.evaluate("e => e.click()")
        return True

    def _search_already_resolved():
        t = _body_text(driver)
        return f"Edit Transfer Order: {to_number}" in t or _no_result(t)

    to_input_final = _find_to_input()
    if to_input_final is not None:   # Enter가 ADF 검색폼에서 더 안정적(실측)
        to_input_final.press("Enter")
        time.sleep(2)

    def _try_open_from_results_list() -> bool:
        return bool(driver.evaluate("""(to) => {
            var links = document.querySelectorAll("a");
            for (var i=0;i<links.length;i++){
                if ((links[i].textContent||"").trim() === to) {
                    var r = links[i].getBoundingClientRect();
                    if (r.width > 0 && r.height > 0) { links[i].scrollIntoView(true); links[i].click(); return true; }
                }
            }
            return false;
        }""", to_number))

    if not _search_already_resolved():
        _click_search()
    tried_list_click = False
    for search_attempt in range(3):
        deadline = time.time() + 15
        while time.time() < deadline:
            time.sleep(2)
            body_text = _body_text(driver)
            if f"Edit Transfer Order: {to_number}" in body_text:
                return True
            if _no_result(body_text):
                return False
            if not tried_list_click and "Search Results" in body_text and to_number in body_text:
                tried_list_click = True
                if _try_open_from_results_list():
                    time.sleep(3)
        body_text = _body_text(driver)
        if "No search conducted" in body_text and search_attempt < 2:
            log(f"[경고] Search 클릭이 안 먹은 것으로 보임(시도 {search_attempt + 1}/3) - 재클릭")
            _click_search()
            continue
        if _no_result(body_text):
            return False
        if "No search conducted" in body_text:
            raise RuntimeError(
                f"TO {to_number}: Search 클릭이 반영되지 않아 검색 자체가 안 됨"
                f"(3회 재시도 후에도 'No search conducted') - 진짜 없는지 판정 불가")
    raise RuntimeError(f"TO {to_number}: 검색 결과 화면 상태를 판정할 수 없음(예상 밖 상태) - 수동 확인 필요")


def read_open_lines(driver) -> list:
    """propReqQty input이 있는(=Open) 라인들 - Requested td 기준 상대 오프셋으로
    Shipped/Received/Delivered를 읽는다(날짜피커 빈 td 함정, Selenium판 실측)."""
    raw = driver.evaluate(r"""() => {
        var inputs = document.querySelectorAll("input[id*='propReqQty']");
        var out = [];
        for (var i=0;i<inputs.length;i++){
            var inp = inputs[i];
            var tr = inp.closest('tr');
            if (!tr) continue;
            var reqTd = inp.closest('td');
            var tds = Array.prototype.slice.call(tr.children);
            var reqIdx = tds.indexOf(reqTd);
            var cell = function(k){ return reqIdx >= 0 && tds[reqIdx+k] ? tds[reqIdx+k].innerText.replace(/\n/g,' ').trim() : null; };
            out.push({id: inp.id, value: inp.value, reqIdx: reqIdx, totalTds: tds.length,
                      lineStatus: tds.length > 0 ? tds[0].innerText.replace(/\n/g,' ').trim() : '',
                      shipped: cell(1), received: cell(2), delivered: cell(3)});
        }
        return out;
    }""")
    results = []
    for r in raw:
        if r["reqIdx"] < 0 or r["shipped"] is None or r["received"] is None or r["delivered"] is None:
            log(f"[경고] Requested 입력칸 기준 행 구조를 못 읽음 - 건너뜀: {r}")
            continue
        results.append({
            "requested_input_id": r["id"],
            "line_status": r["lineStatus"],
            "requested": r["value"],
            "shipped": r["shipped"],
            "received": r["received"],
            "delivered": r["delivered"],
        })
    return results


def _select_row_by_input_id(driver, input_id: str):
    driver.evaluate("""(id) => { var inp = document.getElementById(id);
        var tr = inp && inp.closest('tr'); if (tr) tr.click(); }""", input_id)
    time.sleep(1)


def cancel_line(driver, input_id: str) -> bool:
    """행 선택 -> 툴바 'Cancel Line' -> 확인 다이얼로그 'Yes'(빼먹으면 조용히 무시됨, 실측)."""
    _select_row_by_input_id(driver, input_id)
    if not _click_by_textcontent(driver, "Cancel Line", timeout=6):
        return False
    time.sleep(1.5)
    if not _click_by_textcontent(driver, "Yes", tags="button, a", timeout=6):
        raise RuntimeError("Cancel Line 확인 다이얼로그의 'Yes' 버튼을 못 찾음")
    time.sleep(1)
    return True


def set_requested_quantity(driver, input_id: str, value: str):
    _select_row_by_input_id(driver, input_id)
    inp = driver.locator(f"[id='{input_id}']").first
    inp.click()
    inp.evaluate("e => e.select()")
    inp.press_sequentially(str(value), delay=40)
    time.sleep(0.3)
    inp.press("Tab")   # 탭아웃해서 값 반영
    time.sleep(1)


def submit_transfer_order(driver) -> str:
    if not _click_by_textcontent(driver, "Submit", timeout=6):
        raise RuntimeError("Submit 버튼을 못 찾음")
    time.sleep(4)
    _click_by_textcontent(driver, "OK", tags="button, a", timeout=3)
    time.sleep(2)
    return _body_text(driver)


# ==============================================================
# 오라클 화면 조작 공통 재시도 (2026-08-05 추가)
# ==============================================================
# 2026-08-05 사용자 요청으로 오라클을 쓰는 자동화 5종에 동일하게 넣은 헬퍼.
# 배경: pick_release_watcher 실측(2026-08-05 18:00 회차)에서 SSO 재로그인 직후
# "no such element: //img[@title='Tasks']"(화면 진입 실패)가 연달아 났는데,
# 자체 재시도 레이어가 있던 경로는 살아남고 없던 경로는 그대로 실패했다 -
# 같은 실행 안에서 짧게 쉬었다 다시 시도하게 한다.
# 2026-08-05 사용자 확인: 오라클 트랜잭션은 애초에 한 번밖에 안 먹는다(이미
# 처리된 건은 검색/재처리가 안 됨). Cancel Line/Submit도 재시도가 중복 제출을
# 만들 수 없고, 재시도 시 TO를 다시 검색하면 이미 취소된 라인은 Open이 아니라
# 안 잡히므로 자연스럽게 already_closed로 정리된다 - 그래서 TO 처리 전체에
# 재시도를 붙였다.
ORACLE_RETRY_ATTEMPTS = 3        # 최초 1회 + 재시도 2회
ORACLE_RETRY_WAIT_SEC = (5, 15)  # 재시도 전 대기(점증)


def run_with_oracle_retry(label: str, fn, *, attempts: int = ORACLE_RETRY_ATTEMPTS,
                          no_retry_exceptions: tuple = (), before_retry=None,
                          should_retry=None):
    """fn()이 일시적 오류로 실패하면 잠깐 쉬었다 다시 시도한다.
    no_retry_exceptions: 재시도해도 결론이 같은 '확정' 예외(그대로 올려보냄).
    before_retry: 재시도 직전 화면을 원위치시키는 콜백(실패해도 무시하고 진행).
    should_retry: 예외를 받아 "지금 재시도해도 되는가"를 판단하는 콜백(False면
    즉시 중단). 이미 커밋된 트랜잭션 뒤라 재시도가 의미 없을 때 쓴다.
    모든 시도가 실패하면 마지막 예외를 그대로 올려 호출부의 기존 처리를 탄다."""
    last_exc = None
    for attempt in range(attempts):
        try:
            return fn()
        except no_retry_exceptions:
            raise
        except Exception as e:
            last_exc = e
            # 2026-08-06: 브라우저 세션 자체가 끊긴 경우엔 같은 driver로 다시
            # 해봐야 결과가 100% 같다(is_session_dead_error 설명 참고).
            if is_session_dead_error(e):
                log(f"  [재시도] {label}: 브라우저 세션이 끊김({type(e).__name__}) "
                    f"- 같은 세션으로는 재시도해도 결과가 같아 여기서 중단")
                raise
            if should_retry is not None and not should_retry(e):
                log(f"  [재시도] {label}: 재시도 조건이 아니라 여기서 중단")
                raise
            if attempt == attempts - 1:
                break
            wait = ORACLE_RETRY_WAIT_SEC[min(attempt, len(ORACLE_RETRY_WAIT_SEC) - 1)]
            log(f"  [재시도] {label}: 오라클 처리 실패({type(e).__name__}) - "
                f"{wait}초 후 {attempt + 2}/{attempts}번째 시도")
            time.sleep(wait)
            if before_retry is not None:
                try:
                    before_retry()
                except Exception as e2:
                    log(f"  [재시도] {label}: 재시도 전 화면 복구 실패(무시하고 진행): {e2}")
    raise last_exc


def process_transfer_order(driver, to_number: str, expected_items: list, dry_run: bool = False) -> dict:
    """판정 규칙은 Selenium판 그대로. dry_run이면 라인을 읽고 '할 일'만 기록 - 아무것도 안 누른다."""
    def _search_and_read():
        found = search_transfer_order(driver, to_number)
        if not found:
            return False, []
        return True, read_open_lines(driver)

    ok, lines = run_with_oracle_retry(
        f"TO {to_number} 검색/라인조회",
        _search_and_read,
        before_retry=lambda: navigate_to_manage_transfer_orders(driver),
    )
    if not ok:
        return {"status": "not_found"}
    if not lines:
        log(f"  TO {to_number}: Open 라인 없음(이미 전부 Closed) - 건너뜀")
        return {"status": "already_closed"}

    log(f"  TO {to_number}: Open 라인 {len(lines)}건 발견")
    actions = []
    needs_review = False
    tag = "[DRY-RUN] " if dry_run else ""
    for ln in lines:
        shipped, received, delivered = ln["shipped"], ln["received"], ln["delivered"]
        all_blank = not shipped and not received and not delivered
        all_equal_and_present = (
            shipped and received and delivered and shipped == received == delivered
        )
        if all_blank:
            success = None if dry_run else cancel_line(driver, ln["requested_input_id"])
            actions.append({"action": "cancel_line", "requested": ln["requested"], "clicked": success})
            log(f"    {tag}Cancel Line 처리 (Requested={ln['requested']}) -> 클릭 성공: {success}")
        elif all_equal_and_present:
            if not dry_run:
                set_requested_quantity(driver, ln["requested_input_id"], shipped)
            actions.append({"action": "set_requested", "from": ln["requested"], "to": shipped})
            log(f"    {tag}Requested {ln['requested']} -> {shipped} 로 수정")
        else:
            needs_review = True
            actions.append({"action": "needs_review", "line": ln})
            log(f"[경고] TO {to_number}: Shipped/Received/Delivered가 서로 다르거나 애매함"
                f" (shipped={shipped}, received={received}, delivered={delivered}) - 자동 처리 건너뜀")

    if needs_review:
        return {"status": "needs_review", "actions": actions}
    if dry_run:
        log(f"    {tag}Submit 생략(확인 전용)")
        return {"status": "dry_run", "actions": actions}
    result_text = submit_transfer_order(driver)
    return {"status": "submitted", "actions": actions, "result_text_snippet": result_text[:500]}


# ==============================================================
# main
# ==============================================================
def main(force: bool = False, dry_run: bool = False, only_tos: list | None = None):
    lock = _acquire_singleton_lock()
    if lock is None:
        log("이미 다른 인스턴스가 실행 중 - 종료")
        return
    driver = None
    try:
        log(f"===== sco_cancel_watcher(Playwright) 시작{' [DRY-RUN: 취소/Submit/상태저장/메일 없음]' if dry_run else ''} =====")

        if only_tos:
            candidates = {t: [] for t in only_tos}
            log(f"--to 지정: 리포트 없이 {only_tos}만 처리")
        else:
            if not force and not is_last_business_day_of_month(datetime.now()):
                log("오늘은 이번 달의 마지막 영업일이 아님 - 종료")
                return
            try:
                report_path = fetch_latest_report()
                candidates = parse_candidates(report_path)
            except Exception as e:
                log(f"[에러] 리포트 조회/파싱 실패: {exc_detail(e)}")
                if not dry_run:
                    send_alert("[SCO 취소 자동화] 리포트 조회 실패", str(e))
                return

        log(f"대상 Transfer Order {len(candidates)}건 발견")
        if not candidates:
            log("대상 없음 - 종료")
            return

        state = load_state()

        ensure_edge_running()
        driver = get_oracle_driver_isolated()
        driver.goto(ORACLE_HOME_URL, wait_until="commit", timeout=60_000)
        time.sleep(4)
        ok, driver = recover_oracle_login(driver, log)
        if not ok:
            log("[경고] 자동 복구 실패 -> 사람이 재로그인 필요, 이번 회차 전체 스킵")
            if not dry_run:
                send_alert(
                    "[오라클 재로그인 필요] SCO 취소 자동화",
                    f"오라클 Fusion 세션이 끊겨서 자동 처리를 못했습니다. Edge에서 한 번 로그인해주세요.\n"
                    f"대상 TO {len(candidates)}건: {', '.join(list(candidates.keys())[:20])}")
            return

        run_with_oracle_retry("Manage Transfer Orders 최초 진입",
                              lambda: navigate_to_manage_transfer_orders(driver))

        summary = {"submitted": [], "already_closed": [], "not_found": [], "needs_review": [],
                   "error": [], "dry_run": []}
        for to_number, items in candidates.items():
            try:
                r = run_with_oracle_retry(
                    f"TO {to_number} 처리",
                    lambda t=to_number, i=items: process_transfer_order(driver, t, i, dry_run=dry_run),
                    before_retry=lambda: navigate_to_manage_transfer_orders(driver),
                )
                if not dry_run:
                    state[to_number] = {"processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "result": r}
                    save_state(state)
                summary[r["status"]].append(to_number)
            except Exception as e:
                log(f"[에러] TO {to_number} 처리 실패: {exc_detail(e)}")
                summary["error"].append(to_number)
                if not dry_run:
                    state[to_number] = {"processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "result": {"status": "error", "error": str(e)}}
                    save_state(state)
            try:
                run_with_oracle_retry("다음 TO 목록 화면 복귀",
                                      lambda: navigate_to_manage_transfer_orders(driver))
            except Exception as e:
                log(f"[에러] 다음 TO 처리를 위한 재네비게이션 실패(재시도 포함): {exc_detail(e)}"
                    f" - 남은 TO는 다음 실행으로 넘김")
                break

        close_driver(driver)
        driver = None

        body = (
            f"제출 완료: {len(summary['submitted'])}건\n{summary['submitted']}\n\n"
            f"이미 Closed(건드릴 것 없음): {len(summary['already_closed'])}건\n\n"
            f"오라클에서 못 찾음: {len(summary['not_found'])}건\n{summary['not_found']}\n\n"
            f"확인 필요(Shipped/Received/Delivered 불일치 등): {len(summary['needs_review'])}건\n{summary['needs_review']}\n\n"
            f"에러: {len(summary['error'])}건\n{summary['error']}\n"
            + (f"\n[DRY-RUN] 할 일만 확인: {len(summary['dry_run'])}건\n{summary['dry_run']}\n" if dry_run else "")
        )
        log("결과 요약:\n" + body)
        if not dry_run:
            send_alert(f"[SCO 취소 자동화] {datetime.now().strftime('%Y-%m-%d')} 처리 결과", body)
        log("===== sco_cancel_watcher(Playwright) 종료 =====\n")
    finally:
        close_driver(driver)
        _release_singleton_lock(lock)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true", help="말일이 아니어도 실행")
    ap.add_argument("--dry-run", dest="dry_run", action="store_true",
                    help="확인 전용: 검색/라인 판정까지만, Cancel Line/수량수정/Submit/상태저장/메일 없음")
    ap.add_argument("--to", action="append", help="리포트 대신 이 TO만 처리(여러 번 지정 가능)")
    a = ap.parse_args()
    main(force=a.force, dry_run=a.dry_run, only_tos=a.to)
