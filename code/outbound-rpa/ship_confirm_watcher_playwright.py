# -*- coding: utf-8 -*-
"""
ship_confirm_watcher_playwright.py - 장비납품이동 쉽컨펌 자동화 (Playwright판, 2026-12-01 ship_confirm_watcher.py에서 이관)

업무 흐름은 Selenium판 그대로(Bohyun Kim 폴더의 '쉽컨펌 및 세금계산서' 메일 -> 8자리 주문번호 ->
Manage Shipment Lines에서 shipment 검색 -> 각 shipment: Change Ship Confirm Options=Candela Ship Rule ->
Ship Confirm -> 전부 성공이면 완료 답장 발송). 메일/상태/알림/재시도 코드는 Selenium판 그대로 복사,
오라클 화면 조작만 Playwright로 옮겼다(선택자/대기값 동일). 자세한 실측 메모는 백업 폴더의 Selenium판 참고.

실행:
  python ship_confirm_watcher_playwright.py                          # 스케줄러용(신규 메일 처리)
  python ship_confirm_watcher_playwright.py --dry-run --order 00237693   # 확인 전용(아무것도 안 누름/저장·답장 없음)
"""

from __future__ import annotations

import os
import re
import sys
import time
from datetime import datetime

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
    _js_click_text,
    tasks_panel_open,
    wait_or_sleep,
    text_visible,
    element_present,
    _wait_find,
    By,
    visible,
    set_edge_owner,
    goto_inventory_management_direct,
)

# 전용 Edge(포트/프로필) - Selenium판과 같은 owner
set_edge_owner("ship_confirm_watcher")

# ==============================================================
# 경로/설정
# ==============================================================
ROOT = os.path.dirname(__file__)
LOG_PATH = os.path.join(ROOT, "ship_confirm_watcher.log")
STATE_PATH = os.path.join(ROOT, "_processed_orders.json")
LOCK_FILE_PATH = os.path.join(ROOT, "_watcher.lock")

OUTLOOK_PARENT_SUBFOLDER = "Operation"
OUTLOOK_SUBFOLDER = "Bohyun Kim"
SUBJECT_KEYWORD = "쉽컨펌 및 세금계산서"

SHIP_CONFIRM_RULE = "Candela Ship Rule"

# 2026-08-06(2차) 추가: Inventory Management 화면이 다 그려질 때까지 기다리는 한도.
# pick_release_watcher.py의 같은 이름 상수와 같은 값/같은 이유다(그쪽은 08-06에
# 이미 늘렸는데 이 파일만 옛 값이 남아 실측 0/3 실패했다 - 아래
# navigate_to_manage_shipment_lines 주석 참고).
INV_PAGE_READY_TIMEOUT_SEC = 40

ALERT_MAIL_TO = "yoongil.chae@candelamedical.com"

# 이 시각 이전 메일은 절대 자동 처리하지 않음(과거분은 이미 사람이 수동으로
# 처리했음 - 자동화 도입 시점부터만 처리).
# 2026-07-20 09:40 사용자 확인: 00237693(쁘띠365의원)은 이미 처리 완료 + 답장은
# 사용자가 직접 보냄. "이 이후부터"만 자동 추적하라는 요청으로 컷오프를 이 시각으로
# 올림 - 그 이전 백로그(테스트로 조회만 해본 것들 포함)는 자동으로 건드리지 않음.
# 2026-08-07 11:25 사용자 요청으로 컷오프를 이 시각으로 올림. 이날 오전에 0건
# 오판으로 "완료" 초안만 만들어지고 실제로는 쉽컨펌이 안 된 건들(00211195,
# 00237571, 00238212)을 사용자가 전부 수동 처리했다 - 그 이전 메일은 자동으로
# 다시 건드리지 않고, 이 시각 이후에 받은 메일부터만 처리한다.
LOOKBACK_START_DATE = datetime(2026, 8, 7, 11, 25, 0)


# ==============================================================
# 유틸 (pick_release_watcher.py와 동일한 패턴)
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
    "아직 아무 주문도 쉽컨펌 안 했다"는 뜻이라 이미 처리한 주문을 다시 처리하고
    완료 답장을 다시 보내게 된다 - 파일이 있는데 깨졌으면 회차를 중단시킨다
    (첫 실행처럼 파일 자체가 없는 경우는 예전처럼 {}로 정상 진행)."""
    return read_json_state(STATE_PATH, "쉽컨펌 처리 이력", strict=True)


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
# 굴림이 나오던 이유: 답장에 끼워 넣던 <div>에 글꼴 지정이 없어 원본 메일의
# 글꼴을 그대로 물려받았고, 평문(.Body)으로 만들던 메일은 Outlook 평문
# 기본 글꼴을 따라갔다.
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



# 2026-09-11: 본문 전체(인용된 과거 메일 이력 포함)에서 주문번호를 긁으면
# 스레드에 남아있는 옛 주문번호까지 "신규"로 오인한다(00223579 요청 메일의
# 인용문에 있던 00754550/00754552가 실제 사례 - 이미 끝난 옛 건인데 매 회차
# shipment 0건으로 재시도됐다). 인용 구분선/헤더가 나오기 전, 사람이 새로
# 쓴 부분까지만 잘라서 그 안에서만 주문번호를 찾는다.
QUOTE_MARKER_RE = re.compile(
    r"_{10,}|^\s*(보낸\s*사람|From)\s*:|^-{3,}\s*(Original Message|원본 메일)\s*-{3,}",
    re.IGNORECASE | re.MULTILINE,
)


def strip_quoted_history(body: str) -> str:
    m = QUOTE_MARKER_RE.search(body)
    return body[:m.start()] if m else body


def extract_order_nos(body: str) -> list:
    """본문에서 오라클 오더번호(00으로 시작하는 8자리 숫자)를 추출한다.
    SMAX(ServiceMax) PO 번호도 같은 8자리 형식이라 섞여 나올 수 있어서,
    번호 바로 앞에 'SMAX'가 언급된 경우는 오라클 오더번호가 아니므로 제외한다
    (2026-09-22, 00559888 SMAX PO 오탐 발견 후 수정)."""
    order_nos = []
    for m in re.finditer(r"\b(00\d{6})\b", body):
        preceding = body[max(0, m.start() - 20):m.start()]
        if re.search(r"SMAX", preceding, re.IGNORECASE):
            continue
        order_nos.append(m.group(1))
    return list(dict.fromkeys(order_nos))


# ==============================================================
# 1) Outlook에서 신규 쉽컨펌 메일 찾기
# ==============================================================
def find_new_ship_confirm_mails(processed_orders: set) -> list:
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)

    op = None
    for f in inbox.Folders:
        if str(f.Name).strip() == OUTLOOK_PARENT_SUBFOLDER:
            op = f
            break
    if op is None:
        raise RuntimeError(f"Outlook 폴더를 못 찾음: 받은편지함 > {OUTLOOK_PARENT_SUBFOLDER}")

    target = None
    for f in op.Folders:
        if OUTLOOK_SUBFOLDER in str(f.Name):
            target = f
            break
    if target is None:
        raise RuntimeError(
            f"Outlook 폴더를 못 찾음: 받은편지함 > {OUTLOOK_PARENT_SUBFOLDER} > {OUTLOOK_SUBFOLDER}"
        )

    items = target.Items
    items.Sort("[ReceivedTime]", True)

    results = []
    # 2026-08-06: 예전엔 조용히 건너뛰어서 쉽컨펌 요청 메일 한 통이 통째로
    # 빠져도 흔적이 없었다. 동작은 그대로 두고 흔적만 남긴다(로그 폭주 방지로
    # 앞의 3건만).
    _item_errors = 0
    for i in range(1, min(items.Count, 100) + 1):
        try:
            mail = items.Item(i)
        except Exception as e:
            _item_errors += 1
            if _item_errors <= 3:
                log(f"[경고] Outlook 메일 항목 {i}번을 읽지 못해 건너뜀"
                    f"({type(e).__name__}: {e})")
            elif _item_errors == 4:
                log("[경고] Outlook 항목 읽기 실패가 계속됨 - 이후 같은 로그는 생략합니다")
            continue
        if getattr(mail, "Class", None) != 43:
            continue

        received_dt = datetime(
            mail.ReceivedTime.year, mail.ReceivedTime.month, mail.ReceivedTime.day,
            mail.ReceivedTime.hour, mail.ReceivedTime.minute, mail.ReceivedTime.second,
        )
        if received_dt < LOOKBACK_START_DATE:
            break  # 최신순 정렬이므로 여기부터는 더 볼 필요 없음(과거 메일)

        subject = str(mail.Subject or "")
        if SUBJECT_KEYWORD not in subject:
            continue

        body = strip_quoted_history(str(mail.Body or ""))
        order_nos = extract_order_nos(body)
        if not order_nos:
            log(f"[경고] 본문(인용 이력 제외)에서 8자리 주문번호를 못 찾음(스킵): {subject}")
            continue

        new_order_nos = [o for o in order_nos if o not in processed_orders]
        if not new_order_nos:
            continue

        results.append({
            "entry_id": mail.EntryID,
            "subject": subject,
            "order_nos": new_order_nos,
        })

    return results


# ==============================================================
# 2) 오라클 Manage Shipment Lines에서 Ship Confirm 실행 (Playwright, 2026-12-01 이관)
#    선택자/순서/대기값은 Selenium판 실측값 그대로. driver = Playwright Page.
# ==============================================================
DRY_RUN = False   # main()의 --dry-run이 켠다: Shipment 상태 확인까지만, 옵션 변경/Ship Confirm 안 누름


def _field_by_label(driver, label_text: str):
    label = _wait_find(driver, By.XPATH, f"//label[normalize-space(text())='{label_text}']")
    input_id = label.get_attribute("for")
    return driver.locator(f"[id='{input_id}']").first


def _advanced_search_field_by_label(driver, label_text: str):
    """Advanced Search 패널: label for는 연산자 select라 aria-label이 같은 text input을 찾는다."""
    return _wait_find(driver, By.XPATH,
                      f"//input[@type='text' and normalize-space(@aria-label)='{label_text}']")


def navigate_to_manage_shipment_lines(driver):
    """Home -> Supply Chain Execution -> Inventory Management -> Tasks(Shipments) -> Manage Shipment Lines."""
    last_err = None
    for attempt in range(2):
        try:
            # 2026-12-02: Inventory Management 딥링크 먼저, 실패하면 기존 메뉴 경로
            tasks_icon = goto_inventory_management_direct(driver, log) if attempt == 0 else None
            if tasks_icon is None:
                driver.goto(ORACLE_HOME_URL, wait_until="commit", timeout=60_000)
                wait_or_sleep(driver, text_visible("Supply Chain Execution"), 5)
                _js_click_text(driver, "Supply Chain Execution")
                time.sleep(3)   # 스프링보드 재배치 중 클릭 함정 - 고정 대기 유지(Selenium판 주석)
                _js_click_text(driver, "Inventory Management")
                wait_or_sleep(driver, element_present(By.XPATH, "//img[@title='Tasks']"), 5)
                tasks_icon = _wait_find(driver, By.XPATH, "//img[@title='Tasks']",
                                        timeout=INV_PAGE_READY_TIMEOUT_SEC)
            if not tasks_panel_open(driver):   # 토글 - 열려 있으면 누르지 않음
                tasks_icon.evaluate("e => e.click()")
            wait_or_sleep(driver, element_present(
                By.XPATH, "//select[option[normalize-space(text())='Shipments']]"), 2)
            sel_el = _wait_find(driver, By.XPATH, "//select[option[normalize-space(text())='Shipments']]",
                                timeout=INV_PAGE_READY_TIMEOUT_SEC)
            sel_el.select_option(label="Shipments")
            # 2026-12-01: 카테고리 선택 뒤 링크가 늦게 뜨는 일이 반복 실측 - 보일 때까지 최대 15초
            wait_or_sleep(driver, text_visible("Manage Shipment Lines"), 15)
            _js_click_text(driver, "Manage Shipment Lines")
            wait_or_sleep(driver, element_present(
                By.XPATH, "//input[normalize-space(@aria-label)='Order']"), 5)
            return
        except Exception as e:
            last_err = e
            log(f"[경고] Manage Shipment Lines 네비게이션 실패(시도 {attempt + 1}/2): {e}")
    raise last_err


_JS_CLICK_BY_TEXTCONTENT = """
    ([text, tags]) => {
        var els = document.querySelectorAll(tags.split(',').map(function(s){return s.trim();}).join(','));
        for (var i=0;i<els.length;i++){
            var t = (els[i].textContent || '').replace(/\\s+/g, ' ').trim();
            if (t === text) {
                var rect = els[i].getBoundingClientRect();
                if (rect.width>0 && rect.height>0){ els[i].scrollIntoView(true); els[i].click(); return true; }
            }
        }
        return false;
    }
"""


def _click_by_textcontent(driver, text: str, tags: str = "button, a", timeout: float = 8.0) -> bool:
    """accesskey 밑줄로 글자가 쪼개진 ADF 버튼('Save and Close', 'Ship Confirm')을 textContent로 클릭."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        if driver.evaluate(_JS_CLICK_BY_TEXTCONTENT, [text, tags]):
            return True
        time.sleep(0.5)
    return False


def _body_text(driver) -> str:
    try:
        return driver.inner_text("body")
    except Exception:
        return ""


def find_shipment_numbers_for_order(driver, order_no: str) -> list:
    """Order 검색 후 9로 시작하는 7자리 shipment 번호를 중복 없이 반환(결과가 두 번 같을 때까지 폴링)."""
    order_el = _advanced_search_field_by_label(driver, "Order")
    order_el.click()
    order_el.press("Control+a")
    order_el.press("Backspace")
    order_el.press_sequentially(order_no, delay=40)
    time.sleep(1)
    btns = visible(driver.locator("xpath=//*[normalize-space(text())='Search']"))
    if btns.count() == 0:
        raise RuntimeError("Search 버튼을 못 찾음")
    btns.first.click()

    # 2026-12-01 실측(주문 00237693): 화면 글자 전체에서 9로 시작하는 7자리를 긁으면 같은 행의
    # Inventory Details(시리얼/로트) 등 다른 열의 숫자(9066385 등)까지 shipment로 잡혀, 링크가 없는
    # 번호를 클릭하려다 재시도만 반복했다. Shipment 열은 링크(<a>)이므로 **보이는 링크 글자**만 읽는다.
    def _shipment_links():
        return driver.evaluate(r"""() => {
            var out = [];
            document.querySelectorAll('a').forEach(function(a){
                var t = (a.textContent||'').trim(), r = a.getBoundingClientRect();
                if (/^9\d{6}$/.test(t) && r.width > 0 && r.height > 0) out.push(t);
            });
            return out;
        }""") or []

    deadline = time.time() + 30
    shipment_nos, prev = [], None
    while time.time() < deadline:
        time.sleep(2)
        page_text = _body_text(driver)
        shipment_nos = sorted(set(_shipment_links()))
        if shipment_nos and shipment_nos == prev:
            break
        if not shipment_nos and ("No data to display" in page_text or "No results found." in page_text):
            break
        prev = shipment_nos
    return shipment_nos


def change_ship_confirm_rule_and_confirm(driver, shipment_no: str) -> dict:
    """shipment 하나: 링크 -> (Closed면 건너뜀) -> Actions -> Change Ship Confirm Options ->
    Candela Ship Rule -> Save and Close -> Ship Confirm -> OK. 반환 {"already_closed", "ship_confirmed"}."""
    link_loc = visible(driver.locator(f"xpath=//a[normalize-space(text())='{shipment_no}']"))
    deadline = time.time() + 20
    while time.time() < deadline and link_loc.count() == 0:
        time.sleep(0.5)
    if link_loc.count() == 0:
        shown = sorted(set(re.findall(r"\b(9\d{6})\b", _body_text(driver))))
        raise RuntimeError(f"Shipment 링크를 못 찾음: {shipment_no} (화면에 보이는 번호: {shown})")
    link_loc.first.click()
    time.sleep(4)

    status_label = _wait_find(driver, By.XPATH, "//label[normalize-space(text())='Shipment Status']", timeout=8)
    status_val = status_label.evaluate(
        "l => { var td = l.closest('td'); return td && td.nextElementSibling ? td.nextElementSibling.textContent.trim() : ''; }")
    if status_val == "Closed":
        log(f"  shipment {shipment_no}: 이미 Closed 상태 - 건너뜀")
        return {"already_closed": True, "ship_confirmed": False}

    actions_btns = visible(driver.locator("xpath=//*[normalize-space(text())='Actions']"))
    if actions_btns.count() == 0:
        raise RuntimeError("Actions 버튼을 못 찾음")
    if DRY_RUN:
        log(f"  [DRY-RUN] shipment {shipment_no}: Shipment Status={status_val!r} -> "
            f"Change Ship Confirm Options({SHIP_CONFIRM_RULE}) + Ship Confirm 예정(누르지 않음)")
        return {"already_closed": False, "ship_confirmed": False, "dry_run": True, "status": status_val}
    actions_btns.first.click()
    time.sleep(2)

    _js_click_text(driver, "Change Ship Confirm Options")
    time.sleep(3)
    rule_el = _field_by_label(driver, "Ship Confirm Rule")
    rule_el.select_option(label=SHIP_CONFIRM_RULE)
    time.sleep(1)

    if not _click_by_textcontent(driver, "Save and Close"):
        raise RuntimeError("Save and Close 버튼을 못 찾음")
    time.sleep(3)
    if not _click_by_textcontent(driver, "Ship Confirm"):
        raise RuntimeError("Ship Confirm 버튼을 못 찾음(비활성 상태일 수 있음)")
    time.sleep(4)
    _click_by_textcontent(driver, "OK", tags="button, a", timeout=6)   # "The shipment ... was confirmed."
    time.sleep(2)
    return {"already_closed": False, "ship_confirmed": True}


def _prepend_html_text(reply, text: str):
    """reply.Body(plain text)에 직접 대입하면 Outlook이 답장 전체(원본 인용부 포함)를
    서식 없는 텍스트로 재생성해버려 원본 서식이 깨진다. HTMLBody의 <body> 태그
    바로 뒤에 텍스트만 끼워 넣어 원본 서식을 보존한다. 2026-07-23 사용자 보고로 수정."""
    import html as html_module
    html_body = reply.HTMLBody or ""
    content_html = html_module.escape(text).replace("\n", "<br>")
    m = re.search(r"(<body[^>]*>)", html_body, re.IGNORECASE)
    wrapped = f'<div style="{MAIL_FONT_CSS}">{content_html}</div>'
    if m:
        insert_at = m.end()
        reply.HTMLBody = html_body[:insert_at] + wrapped + html_body[insert_at:]
    else:
        reply.HTMLBody = wrapped + html_body


def create_completion_reply(entry_id: str):
    """원본 메일에 ReplyAll로 완료 답장을 즉시 발송한다.
    2026-07-20 사용자 요청으로 추가(당시엔 초안만 저장).
    2026-09-11 사용자 요청으로 초안 저장 대신 바로 발송으로 변경."""
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    mail = ns.GetItemFromID(entry_id)
    reply = mail.ReplyAll()
    _prepend_html_text(reply, "안녕하세요 보현 과장님,\n\n쉽컨펌 완료됐습니다.\n\n")
    reply.Send()


# ==============================================================
# 오라클 화면 조작 공통 재시도 (2026-08-05 추가)
# ==============================================================
# 2026-08-05 사용자 요청으로 오라클을 쓰는 자동화 5종에 동일하게 넣은 헬퍼.
# 배경: pick_release_watcher 실측(2026-08-05 18:00 회차)에서 SSO 재로그인 직후
# "no such element: //img[@title='Tasks']"(화면 진입 실패)가 연달아 났는데,
# 자체 재시도 레이어가 있던 경로는 살아남고 없던 경로는 그대로 실패해 다음
# 예약 실행까지 밀렸다 - 같은 실행 안에서 짧게 쉬었다 다시 시도하게 한다.
# 2026-08-05 사용자 확인: Ship Confirm 같은 오라클 트랜잭션은 애초에 한 번밖에
# 안 된다(이미 처리된 건은 검색 자체가 안 됨). 즉 재시도가 중복 처리를 만들
# 수 없어서, 화면 진입/검색뿐 아니라 확정 단계에도 재시도를 붙였다.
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


def process_order(driver, order_no: str) -> dict:
    def _nav_and_find():
        navigate_to_manage_shipment_lines(driver)
        return find_shipment_numbers_for_order(driver, order_no)

    # 화면 진입/검색은 다시 해도 부작용이 없으므로 일시적 오류면 재시도한다.
    shipment_nos = run_with_oracle_retry(f"주문 {order_no} 화면 진입/검색", _nav_and_find)

    # 2026-08-07: 0건은 예외가 아니라 '정상 반환'이라 위 재시도가 안 걸렸다. 그런데
    # 실측상 0건의 상당수는 진짜 0건이 아니라 결과 표가 아직 안 그려진 것이다
    # (주문 00236830 수동 재실행: 1차 0건 -> 60초 뒤 재검색 3건 전부).
    # 화면을 새로 진입해 다시 검색해본다 - 검색은 부작용이 없어 반복해도 안전하다.
    for extra in range(2):
        if shipment_nos:
            break
        log(f"  주문 {order_no}: shipment 0건 - 화면을 새로 열어 재검색 "
            f"({extra + 2}/3번째 시도)")
        time.sleep(5)
        try:
            shipment_nos = _nav_and_find()
        except Exception as e:
            log(f"  주문 {order_no}: 재검색 실패(무시하고 진행): {exc_detail(e)}")

    log(f"  주문 {order_no}: shipment {len(shipment_nos)}건 발견 {shipment_nos}")

    results = {}
    for sn in shipment_nos:
        try:
            # 2026-08-05 사용자 확인: Ship Confirm은 오라클에서 한 번밖에 안 된다
            # (이미 확정된 건은 검색/재확정 자체가 안 됨). 게다가 이 함수는
            # 첫머리에서 Shipment Status를 읽어 "Closed"면 그냥 건너뛰므로,
            # 1차 시도가 실제로 확정까지 갔다가 화면 읽기에서 터진 경우에도
            # 재시도는 중복 확정이 아니라 already_closed로 정리된다 - 그래서
            # 여기에도 재시도를 붙였다.
            r = run_with_oracle_retry(
                f"{order_no} / {sn} Ship Confirm",
                lambda s=sn: change_ship_confirm_rule_and_confirm(driver, s),
                before_retry=_nav_and_find,
            )
            results[sn] = r
            log(f"  {order_no} / {sn}: {r}")
        except Exception as e:
            log(f"[에러] {order_no} / {sn} 처리 실패: {exc_detail(e)}")
            results[sn] = {"error": str(e)}
        # 다음 shipment 처리를 위해 검색 화면으로 다시 진입(Cancel로 돌아가면
        # 대시보드로 튈 수 있어 매번 새로 네비게이션 - pick_release_watcher.py와
        # 동일한 방식). 여기서 일시적으로 실패해도 남은 shipment을 포기하지
        # 않도록 재시도한다(2026-08-05).
        run_with_oracle_retry(f"주문 {order_no} 재네비게이션", _nav_and_find)

    return results


# ==============================================================
# main
# ==============================================================
def main(only_orders: list | None = None):
    lock = _acquire_singleton_lock()
    if lock is None:
        log("이미 다른 인스턴스가 실행 중 - 종료")
        return
    driver = None
    try:
        log("===== ship_confirm_watcher(Playwright) 시작 =====")
        state = load_state()
        processed = set(state.keys())

        if only_orders:
            new_mails = [{"entry_id": None, "subject": f"(수동 --order {', '.join(only_orders)})",
                          "order_nos": list(only_orders)}]
            log(f"--order 지정: 메일 없이 {only_orders}만 처리{' [DRY-RUN]' if DRY_RUN else ''}")
        else:
            try:
                new_mails = find_new_ship_confirm_mails(processed)
            except Exception as e:
                log(f"[에러] 메일 검색 실패: {exc_detail(e)}")
                return

        if not new_mails:
            log("신규 쉽컨펌 메일 없음. 종료.")
            return

        # 2026-09-18: 공유 Edge 락을 걸었다가(TO 7882258 실사고로 도입) 같은 날
        # stale 판정 구멍으로 다른 스크립트에서 실전 충돌이 났다 - 대신 이
        # 스크립트를 전용 Edge(포트/프로필)로 완전히 분리해 겹칠 일 자체를
        # 없앴다(set_edge_owner("ship_confirm_watcher") 참고). 락 제거.

        # 2026-09-18: 이 구간(Edge 실행~로그인 복구)에 try/except가 없어서 여기서
        # 예외가 나면 로그 한 줄도 안 남기고 파이썬이 그대로 죽었다(exit code 1) -
        # 사용자가 "시작만 찍히고 끊겼는데 왜 죽었는지 모르겠다"고 지적해서 발견.
        # 스케줄러의 30분 반복은 각 회차가 독립 실행이라 다음 회차는 정상 도는데,
        # 원인만 알 수 없었다 - 최소한 무엇 때문에 죽었는지는 로그에 남긴다.
        try:
            ensure_edge_running()
            # 2026-08-06: driver를 try 바깥에서 미리 None으로 잡아두고, 아래 처리
            # 도중 어떤 예외가 나도 finally에서 반드시 정리되도록 구조를 바꿨다.
            # (예전에는 정상 종료 경로에서만 driver.close()를 불렀기 때문에, 메일
            # 처리 루프에서 예외가 나면 탭과 msedgedriver.exe가 그대로 남았다.)
            driver = get_oracle_driver_isolated()
            driver.goto(ORACLE_HOME_URL, wait_until="commit", timeout=60_000)
            time.sleep(4)
            # 2026-08-06(2차): 복구 순서를 recover_oracle_login()의 사다리로 통일
            # (SSO -> URL 재진입 -> Edge 재시작 -> 실패). 예전에는 SSO 실패 시 곧바로
            # Edge를 강제 재시작했는데, 실측 결과 재시작은 콜드 부팅이라 로그인 페이지
            # 렌더를 더 느리게 만들어 오히려 실패 확률을 높였다(원래 실패 원인이
            # "SSO 버튼이 1.0~8.4초 늦게 뜬다"였음). 알림/스킵 처리는 예전과 동일.
            ok, driver = recover_oracle_login(driver, log)
        except Exception as e:
            log(f"[에러] Edge/오라클 시작 실패 -> 이번 회차 스킵: {exc_detail(e)}")
            return
        if not ok:
            log("[경고] 자동 복구 실패 -> 사람이 재로그인 필요, 이번 회차 전체 스킵")
            send_alert(
                "[오라클 재로그인 필요] 쉽컨펌 자동화",
                "오라클 Fusion 세션이 끊겨서 자동 처리를 못했습니다. Edge에서 한 번 로그인해주세요.\n"
                "대상 메일: " + "; ".join(m["subject"] for m in new_mails)
            )
            return  # 드라이버 정리는 아래 finally가 담당(2026-08-06)

        new_mails.reverse()  # 오래된 것부터
        for m in new_mails:
            mail_all_ok = True
            for order_no in m["order_nos"]:
                try:
                    results = process_order(driver, order_no)
                    # 2026-08-07: shipment가 0건이면 예전엔 "할 일이 없다 = 성공"으로
                    # 보고 그대로 완료 답장 초안까지 만들었다. 그런데 0건은 실제로
                    # 없는 경우보다 **검색 결과가 아직 안 그려진 경우**가 많다 -
                    # 같은 날 주문 00236830을 수동 재실행했을 때 1차 검색은 0건,
                    # 60초 뒤 재검색은 3건 전부(9934291/9934292/9962548)가 나왔다.
                    # 실제로 00211195, 00237571이 이 경로로 "0건 -> 완료 답장"까지
                    # 갔고 쉽컨펌은 안 된 상태였다(사용자가 수동 처리).
                    # -> 0건은 성공이 아니라 '확인 필요'로 처리한다. 상태에 기록하지
                    #    않으므로 다음 실행 때 자동으로 다시 시도된다.
                    if not results:
                        mail_all_ok = False
                        log(f"[경고] 주문 {order_no}: shipment 0건 - 완료 처리하지 않고 "
                            "다음 실행 때 재시도합니다")
                        send_alert(
                            f"[쉽컨펌 확인 필요] {order_no} - shipment 0건",
                            f"메일 제목: {m['subject']}\n"
                            "Manage Shipment Lines 검색 결과가 0건으로 읽혔습니다.\n"
                            "실제로 shipment가 없을 수도 있지만, 검색 결과가 늦게 그려져 "
                            "0건으로 잘못 읽히는 경우가 확인됐습니다.\n"
                            "완료 답장은 보내지 않았고, 상태에도 기록하지 않아 "
                            "다음 실행 때 자동으로 다시 시도합니다."
                        )
                        continue
                    state[order_no] = {
                        "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "subject": m["subject"],
                        "results": results,
                    }
                    if not DRY_RUN and not only_orders:
                        save_state(state)
                    failed = {sn: r["error"] for sn, r in results.items()
                              if isinstance(r, dict) and r.get("error")}
                    if failed:
                        mail_all_ok = False
                        # 2026-08-07: 일부 shipment만 실패하면 여기서 조용히 끝났다.
                        # 주문 자체는 상태에 기록돼 다음 실행 때 재시도되지 않고,
                        # 완료 답장도 안 나가서 로그를 직접 열어보기 전엔 알 수가
                        # 없었다(주문 00236830 / 9962548). 남은 건은 사람이 처리해야
                        # 하므로 알림을 보낸다.
                        send_alert(
                            f"[쉽컨펌 일부 실패] {order_no}",
                            f"메일 제목: {m['subject']}\n"
                            "아래 shipment는 자동 처리되지 않았습니다. 오라클에서 직접 Ship Confirm 해주세요.\n"
                            + "\n".join(f"  - {sn}: {err}" for sn, err in failed.items())
                            + "\n\n(주문은 처리 완료로 기록되어 다음 실행 때 자동 재시도되지 않습니다.)"
                        )
                except Exception as e:
                    mail_all_ok = False
                    log(f"[에러] 주문 {order_no} 처리 실패: {exc_detail(e)}")
                    send_alert(
                        f"[쉽컨펌 확인 필요] {order_no}",
                        f"메일 제목: {m['subject']}\n에러: {e}\n"
                        "상태에 기록하지 않아 다음 실행 때 자동 재시도됩니다."
                    )
            if mail_all_ok and m.get("entry_id") and not DRY_RUN:
                try:
                    create_completion_reply(m["entry_id"])
                    log(f"완료 답장 발송: {m['order_nos']} ({m['subject']})")
                except Exception as e:
                    log(f"[경고] 답장 발송 실패 ({m['subject']}): {e}")

        log("===== ship_confirm_watcher(Playwright) 종료 =====\n")
    finally:
        # 2026-08-06: 예전에는 이 close()가 finally 밖(정상 종료 경로)에 있어서,
        # 위 메일 처리 루프에서 예외가 나면 탭과 msedgedriver.exe가 그대로
        # 남았다 - 어떤 경로로 끝나든 반드시 정리되도록 finally로 옮김.
        close_driver(driver)
        _release_singleton_lock(lock)


def _send_alert_unless_dry(subject: str, body: str):
    if DRY_RUN:
        log(f"[DRY-RUN] 알림 생략: {subject}")
        return
    _send_alert_real(subject, body)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", dest="dry_run", action="store_true",
                    help="확인 전용: shipment 상태까지만 읽고 옵션 변경/Ship Confirm/상태저장/알림/답장 없음")
    ap.add_argument("--order", action="append", help="메일 대신 이 주문번호만 처리(여러 번 지정 가능)")
    a = ap.parse_args()
    DRY_RUN = a.dry_run
    _send_alert_real, send_alert = send_alert, _send_alert_unless_dry
    main(only_orders=a.order)
