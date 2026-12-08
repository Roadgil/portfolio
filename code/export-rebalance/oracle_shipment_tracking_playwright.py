# -*- coding: utf-8 -*-
"""
oracle_shipment_tracking_playwright.py - 오라클 Manage Shipments에 FedEx AWB 기입 (Playwright판)

2026-12-01 oracle_shipment_tracking.py(Selenium)를 옮긴 것. 흐름과 규칙은 동일:
  Manage Shipments -> Shipment 번호 검색(Edit Shipment 직행) -> Show Details 펼침 ->
  헤더 Notes 아이콘(Create Note)으로 노트를 만들어 AWB 입력 -> OK -> Save.
  - 대상: 수출신고실적 Destination이 WAY/FA LAB/Refurb Center/Purchasing인 건(미국행).
  - 재실행 안전: 노트가 이미 있고 같은 AWB면 건드리지 않는다. 다른 노트만 있으면 멈추고 예외.

Selenium판과 다른 점:
  - 오라클 탭은 호출부가 넘겨주는 브라우저(FedEx 전용 Edge 9336 - 예전 Selenium owner
    "fedex_ship_watcher"와 같은 Edge)에서 연다. 다른 자동화 Edge와 섞이지 않게 함.
  - 로그인 복구는 SSO 재로그인까지만(allow_restart=False). Edge 강제 재시작은 Playwright ICBL
    모듈의 전역 owner Edge를 건드릴 수 있어서 뺐다 - 실패하면 예외 -> 호출부가 수동 확인 알림.

실행:
  python oracle_shipment_tracking_playwright.py write <Shipment#> <Tracking#>
  python oracle_shipment_tracking_playwright.py find      # 대상 행 목록(엑셀만 읽음)
  python oracle_shipment_tracking_playwright.py backfill  # 8/15 이후 대상 일괄 기입
"""

from __future__ import annotations

import os
import re
import sys
import time
import argparse
import datetime as _dt

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
ICBL_DIR = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\10. 수입\인천관세법인 C.I 확인"
)
sys.path.insert(0, ICBL_DIR)
from icbl_ci_watcher_playwright import (  # noqa: E402
    exc_detail,
    recover_oracle_login,
    oracle_is_logged_in,
    ORACLE_HOME_URL,
    By,
    visible,
    _wait_find,
    _js_click_text,
    tasks_panel_open,
    wait_or_sleep,
    text_visible,
    element_present,
    _apply_driver_timeouts,
    goto_inventory_management_direct,
)

LOG_PATH = os.path.join(ROOT, "oracle_shipment_tracking.log")   # Selenium판과 같은 로그 파일

EXPORT_DECLARATION_PATH = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\12. 수출\수출신고실적20260126~.xlsx"
)

INV_PAGE_READY_TIMEOUT_SEC = 40
INV_NAV_CLICK_ATTEMPTS = 2

# 2026-09-11/16/11-27 (Selenium판 주석 참고): 미국행 = WAY + RMA 3종 Destination.
TARGET_DESTINATIONS = {"WAY", "FA LAB", "Refurb Center", "Purchasing"}
BACKFILL_CUTOFF = _dt.datetime(2026, 8, 15)

FEDEX_EDGE_OWNER = "fedex_ship_watcher"   # 전용 Edge 9336 (Selenium판이 쓰던 owner와 동일)


def log(msg: str):
    line = f"[{_dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    try:
        print(line)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        print(line.encode(enc, "replace").decode(enc, "replace"))
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def _save_diag(page, tag: str) -> str:
    path = os.path.join(ROOT, f"_diag_oracletrack_{tag}_{_dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    try:
        page.screenshot(path=path)
        log(f"  [진단] 화면 캡처: {os.path.basename(path)} (URL: {page.url})")
    except Exception as e:
        log(f"  [진단] 스크린샷 실패: {e}")
    return path


# ==============================================================
# 8/15 이후 미국행 추출(수출신고실적에서 SO/Delivery Number/B_L번호) - Selenium판 그대로
# ==============================================================
def find_way_shipments_since(cutoff: _dt.datetime = BACKFILL_CUTOFF) -> list[dict]:
    """수출신고실적에서 Destination=미국행, 신고일>=cutoff인 행들의
    {to_number, shipment_no, awb, date, purpose}를 (SO, Delivery Number) 단위로
    중복 없이 반환. B/L번호가 비어있거나 N/A인 행은 건너뜀(AWB 없으면 기입할 게 없음)."""
    import openpyxl

    wb = openpyxl.load_workbook(EXPORT_DECLARATION_PATH, data_only=True, read_only=True)
    ws = wb["Sheet1"]
    seen: dict[tuple, dict] = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        dest = str(r[0] or "")
        if dest not in TARGET_DESTINATIONS:
            continue
        d = r[2]
        if not isinstance(d, _dt.datetime) or d < cutoff:
            continue
        awb = str(r[3] or "").strip()
        if not awb or awb.upper() == "N/A":
            continue
        so = str(r[10] or "").strip()
        dn_raw = str(r[11] or "").strip()
        if not so or not dn_raw:
            continue
        # Delivery Number가 "9976051/9976055"처럼 여러 개일 수 있음(같은 CI, 배송 쪼개짐).
        for dn in re.split(r"[\/,]", dn_raw):
            dn = dn.strip()
            if not dn:
                continue
            key = (so, dn)
            if key not in seen:
                seen[key] = {
                    "to_number": so, "shipment_no": dn, "awb": awb,
                    "date": d.strftime("%Y-%m-%d"), "purpose": str(r[1] or ""),
                }
    wb.close()
    return sorted(seen.values(), key=lambda x: x["date"])


# ==============================================================
# 오라클 Manage Shipments 네비게이션 (rebalance_watcher_playwright의
# _pw_open_shipments_task/_pw_search_shipment와 같은 방식 - 그 모듈을 import하면
# Edge owner가 rebalance_watcher로 바뀌는 부작용이 있어 필요한 부분만 둠)
# ==============================================================
def _type(loc, text: str, delay: int = 60) -> None:
    """오라클 ADF 칸은 fill()을 못 알아듣는 경우가 있어 실제 키 입력으로 친다."""
    loc.click()
    loc.press("Control+a")
    loc.press("Backspace")
    if text:
        loc.press_sequentially(str(text), delay=delay)


def navigate_to_manage_shipments(page) -> None:
    """Home -> Supply Chain Execution -> Inventory Management -> Tasks -> Shipments
    -> Manage Shipments. Tasks 아이콘은 토글이라 이미 열려 있으면 누르지 않는다."""
    ready = "//input[normalize-space(@aria-label)='Shipment']"
    last_err = None
    for outer in range(2):
        try:
            # 2026-12-02: Inventory Management 딥링크 먼저, 실패하면 기존 메뉴 경로
            tasks_icon = goto_inventory_management_direct(page, log) if outer == 0 else None
            if tasks_icon is None:
                page.goto(ORACLE_HOME_URL, wait_until="load")
                wait_or_sleep(page, text_visible("Supply Chain Execution"), 5)
                _js_click_text(page, "Supply Chain Execution")
                time.sleep(3)
            for attempt in range(INV_NAV_CLICK_ATTEMPTS if tasks_icon is None else 0):
                _js_click_text(page, "Inventory Management")
                try:
                    tasks_icon = _wait_find(page, By.XPATH, "//img[@title='Tasks']",
                                            timeout=INV_PAGE_READY_TIMEOUT_SEC)
                    break
                except Exception:
                    if attempt == INV_NAV_CLICK_ATTEMPTS - 1:
                        raise
                    log("  Inventory Management 진입 확인 안 됨 - 홈부터 다시 시도")
                    page.goto(ORACLE_HOME_URL, wait_until="load")
                    wait_or_sleep(page, text_visible("Supply Chain Execution"), 5)
                    _js_click_text(page, "Supply Chain Execution")
                    time.sleep(3)
            if not tasks_panel_open(page):
                tasks_icon.click()
            wait_or_sleep(page, element_present(
                By.XPATH, "//select[option[normalize-space(text())='Shipments']]"), 2)
            sel_el = _wait_find(page, By.XPATH, "//select[option[normalize-space(text())='Shipments']]",
                                timeout=INV_PAGE_READY_TIMEOUT_SEC)
            sel_el.select_option(label="Shipments")
            # 2026-12-01 실측: SSO 재로그인 직후엔 카테고리 선택 뒤 링크가 2초 안에 안 떠
            # 첫 시도가 실패했다 - 보일 때까지 최대 15초 기다린다(보이면 즉시 진행).
            wait_or_sleep(page, text_visible("Manage Shipments"), 15)
            _js_click_text(page, "Manage Shipments")
            wait_or_sleep(page, element_present(By.XPATH, ready), 5)
            _wait_find(page, By.XPATH, ready, timeout=15)
            return
        except Exception as e:
            last_err = e
            log(f"[경고] Manage Shipments 네비게이션 실패(시도 {outer + 1}/2): {exc_detail(e)}")
    raise last_err


def _search_shipment(page, shipment_no: str) -> None:
    """Shipment 번호로 검색 - 정확히 일치하는 건 하나면 Enter만으로 Edit Shipment 직행
    (2026-09-11 실측). 목록이 뜨면 결과 링크를 눌러본다."""
    box = _wait_find(page, By.XPATH, "//input[normalize-space(@aria-label)='Shipment']", timeout=10)
    _type(box, shipment_no)
    box.press("Enter")

    def _on_edit_page() -> bool:
        els = visible(page.locator("xpath=//*[contains(text(),'Edit Shipment:')]"))
        for i in range(els.count()):
            try:
                if shipment_no in (els.nth(i).inner_text(timeout=2_000) or ""):
                    return True
            except Exception:
                continue
        return False

    deadline = time.time() + 30
    while time.time() < deadline and not _on_edit_page():
        links = visible(page.locator(f"xpath=//a[normalize-space(text())='{shipment_no}']"))
        if links.count() > 0:
            try:
                links.first.click(timeout=5_000)
            except Exception:
                try:
                    links.first.evaluate("e => e.click()")
                except Exception:
                    pass
        time.sleep(1)
    if not _on_edit_page():
        _save_diag(page, f"search_no_result_{shipment_no}")
        raise RuntimeError(f"Manage Shipments에서 Shipment {shipment_no}의 Edit 화면으로 못 들어감")
    log(f"[Oracle] Edit Shipment {shipment_no} 화면 진입 확인")


# ==============================================================
# Show Details -> Notes(Create Note) -> Save  (선택자/판정은 Selenium판 실측값 그대로)
# ==============================================================
_SHOW_DETAILS_JS = r"""
    (want) => {
        // 'Show Details'/'Hide Details' 텍스트를 가진 가장 안쪽 요소(accesskey 밑줄로
        // text()가 쪼개져 XPath로는 안 잡힘 - 2026-10-12 실측). 찾으면 같은 행의 토글을 누름.
        var best = null;
        document.querySelectorAll('a,span,td,div,label').forEach(function(e){
            var t = (e.textContent||'').replace(/\s+/g,' ').trim();
            var r = e.getBoundingClientRect();
            if (t === want && r.width > 0 && r.height > 0) {
                if (!best || best.contains(e)) best = e;
            }
        });
        return best;
    }
"""

# 헤더 Notes 아이콘: 노트가 없으면 'Create Note'(scap1:commandImageLink3), 있으면
# 'Note'(scap1:commandImageLink4 - 라인 표의 table1:N:commandImageLink4와 구분, 2026-10-12 실측).
_CREATE_NOTE_ICON_XPATH = "//a[contains(@id,'scap1:commandImageLink3')]"
_EXISTING_NOTE_ICON_XPATH = ("//a[contains(@id,'scap1:commandImageLink4') and "
                             "not(contains(@id,'table1'))]")
_HEADER_NOTE_ICON_XPATH = _CREATE_NOTE_ICON_XPATH + " | " + _EXISTING_NOTE_ICON_XPATH


def _vis_count(page, xpath: str) -> int:
    try:
        return visible(page.locator(f"xpath={xpath}")).count()
    except Exception:
        return 0


def _expand_show_details(page, shipment_no: str) -> None:
    """이미 펼쳐져 있으면('Hide Details' 또는 Notes 아이콘 보임) 그대로 둔다(ADF가 세션 동안 기억)."""
    def _note_icon_visible():
        return _vis_count(page, _HEADER_NOTE_ICON_XPATH) > 0

    if _note_icon_visible() or page.evaluate(f"({_SHOW_DETAILS_JS})('Hide Details') !== null"):
        return
    clicked = page.evaluate(f"""() => {{
        var el = ({_SHOW_DETAILS_JS})('Show Details');
        if (!el) return false;
        var row = el.closest('tr') || el.parentElement;
        var a = (el.tagName === 'A') ? el : (row && row.querySelector('a')) || el;
        a.click();
        return true;
    }}""")
    if not clicked:
        _save_diag(page, f"show_details_not_found_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: 'Show Details'를 못 찾음")
    deadline = time.time() + 10
    while time.time() < deadline and not _note_icon_visible():
        time.sleep(0.5)
    if not _note_icon_visible():
        _save_diag(page, f"show_details_not_expanded_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: Show Details를 펼쳤는데 Notes 아이콘이 안 보임")
    log("  [정보] Show Details 펼침 확인")


def _header_notes_text(page) -> str:
    return page.evaluate(r"""() => {
        var rows = document.querySelectorAll("tr[id*='scap1:panelLabelAndMessage']");
        for (var i=0;i<rows.length;i++){
            var lab = rows[i].querySelector('label');
            if (lab && (lab.textContent||'').trim() === 'Notes')
                return (rows[i].textContent||'').replace(/\s+/g,' ').trim();
        }
        return '';
    }""") or ""


def _add_tracking_note(page, shipment_no: str, tracking_no: str) -> bool:
    """노트를 새로 만들었으면 True, 이미 같은 AWB 노트가 있어 건너뛰었으면 False."""
    tracking_no = str(tracking_no).strip()
    _expand_show_details(page, shipment_no)

    existing = visible(page.locator(f"xpath={_EXISTING_NOTE_ICON_XPATH}"))
    if existing.count() > 0:
        existing.first.evaluate("e => e.click()")
        time.sleep(3)
        done = [b for b in [visible(page.locator("xpath=//button[contains(@id,'::cancel')]")).nth(i)
                            for i in range(visible(page.locator("xpath=//button[contains(@id,'::cancel')]")).count())]
                if (b.inner_text() or "").strip() == "Done"]
        listing = ""
        if done:
            # Notes 목록 창(Done 버튼에서 'Note Text' 헤더가 든 조상까지)의 글자만 본다.
            listing = done[0].evaluate("""b => { var p = b;
                while (p && (p.innerText||'').indexOf('Note Text') < 0) p = p.parentElement;
                return p ? p.innerText : ''; }""")
            done[0].evaluate("e => e.click()")
            time.sleep(1)
        if tracking_no in listing:
            log(f"[Oracle] Shipment {shipment_no}: Notes에 이미 {tracking_no} 있음 - 건드리지 않음")
            return False
        _save_diag(page, f"other_note_exists_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: 다른 노트가 이미 있음 - {tracking_no} 수동 확인 필요")

    icon = _wait_find(page, By.XPATH, _CREATE_NOTE_ICON_XPATH, timeout=10)
    icon.evaluate("e => e.click()")

    frame_xpath = "xpath=//iframe[contains(@id,'richText1::cont')]"
    deadline = time.time() + 15
    while time.time() < deadline and visible(page.locator(frame_xpath)).count() == 0:
        time.sleep(0.5)
    if visible(page.locator(frame_xpath)).count() == 0:
        _save_diag(page, f"create_note_dialog_not_open_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: Create Note 창이 안 열림")
    time.sleep(1)

    frame = visible(page.locator(frame_xpath)).first.content_frame
    body = frame.locator("body")
    body.click()
    body.press_sequentially(tracking_no, delay=40)
    typed = (body.inner_text() or "").strip()
    if tracking_no not in typed:
        _save_diag(page, f"note_text_not_typed_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: 노트 입력 확인 실패(입력값={typed!r})")
    log(f"[Oracle] Shipment {shipment_no}: Notes에 {tracking_no} 입력")

    ok = _wait_find(page, By.XPATH, "//button[contains(@id,'scap1:cb4')]", timeout=10)
    ok.evaluate("e => e.click()")
    deadline = time.time() + 15
    while time.time() < deadline and visible(page.locator(frame_xpath)).count() > 0:
        time.sleep(0.5)
    time.sleep(1)
    log(f"[Oracle] Shipment {shipment_no}: Create Note OK 클릭 (Notes 표시: {_header_notes_text(page)!r})")
    return True


def _click_save(page, shipment_no: str) -> None:
    """상단 Save(accesskey 밑줄로 텍스트가 쪼개질 수 있어 textContent 매칭) + 뜨는 OK 닫기."""
    clicked = page.evaluate("""() => {
        var els = document.querySelectorAll('button, a');
        for (var i=0;i<els.length;i++){
            var t = (els[i].textContent || '').replace(/\\s+/g, ' ').trim();
            if (t === 'Save') {
                var rect = els[i].getBoundingClientRect();
                if (rect.width>0 && rect.height>0 && !els[i].disabled){
                    els[i].scrollIntoView(true); els[i].click(); return true;
                }
            }
        }
        return false;
    }""")
    if not clicked:
        _save_diag(page, f"save_button_notfound_{shipment_no}")
        raise RuntimeError(f"Shipment {shipment_no}: Save 버튼을 못 찾음")
    time.sleep(3)
    oks = visible(page.locator("xpath=//*[normalize-space(text())='OK']"))
    if oks.count() > 0:
        oks.last.evaluate("e => e.click()")
        time.sleep(1)
    log(f"[Oracle] Shipment {shipment_no}: Save 클릭 완료")


# ==============================================================
# 공개 진입점
# ==============================================================
def _fedex_browser():
    import fedex_ship_watcher_playwright as fx   # FedEx 전용 Edge(9336) 연결 재사용
    return fx._fedex_browser()


def _open_oracle_page(browser=None):
    browser = browser or _fedex_browser()
    page = browser.contexts[0].new_page()
    page.set_default_timeout(30_000)
    page.goto(ORACLE_HOME_URL, wait_until="commit", timeout=30_000)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=10_000)
    except Exception:
        pass
    return _apply_driver_timeouts(page)


def write_tracking_number_to_oracle_shipment(shipment_no: str, tracking_no: str, browser=None) -> None:
    """FedEx 전용 Edge에 오라클 탭을 열어 Manage Shipments에서 이 Shipment에 AWB 노트를
    남기고 저장한 뒤 탭을 닫는다. 이미 같은 AWB 노트가 있으면 저장하지 않고 끝낸다."""
    shipment_no, tracking_no = str(shipment_no).strip(), str(tracking_no).strip()
    page = _open_oracle_page(browser)
    try:
        if not oracle_is_logged_in(page):
            ok, page = recover_oracle_login(page, log, open_driver=lambda: _open_oracle_page(browser),
                                            allow_restart=False)
            if not ok:
                raise RuntimeError("오라클 로그인 복구 실패(SSO 재로그인 안 됨) - 수동 확인 필요")
        navigate_to_manage_shipments(page)
        _search_shipment(page, shipment_no)
        if _add_tracking_note(page, shipment_no, tracking_no):
            _click_save(page, shipment_no)
    finally:
        try:
            page.close()
        except Exception:
            pass


def backfill(cutoff: _dt.datetime = BACKFILL_CUTOFF) -> None:
    rows = find_way_shipments_since(cutoff)
    log(f"[백필] 미국행, {cutoff.date()} 이후, AWB 있는 shipment {len(rows)}건")
    ok, fail = 0, 0
    for row in rows:
        try:
            write_tracking_number_to_oracle_shipment(row["shipment_no"], row["awb"])
            ok += 1
        except Exception as e:
            fail += 1
            log(f"[실패] Shipment {row['shipment_no']}: {exc_detail(e)}")
    log(f"[백필 완료] 성공 {ok}건 / 실패 {fail}건")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_write = sub.add_parser("write")
    p_write.add_argument("shipment_no")
    p_write.add_argument("tracking_no")
    sub.add_parser("backfill")
    sub.add_parser("find")
    args = parser.parse_args()
    if args.cmd == "write":
        write_tracking_number_to_oracle_shipment(args.shipment_no, args.tracking_no)
    elif args.cmd == "backfill":
        backfill()
    elif args.cmd == "find":
        for row in find_way_shipments_since():
            print(row)
