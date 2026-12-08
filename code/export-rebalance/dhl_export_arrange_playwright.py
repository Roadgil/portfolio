# -*- coding: utf-8 -*-
"""
dhl_export_arrange_playwright.py - DHL Express 수출 arrange 자동화 (Playwright판, 2026-11-10)

dhl_export_arrange.py(Selenium판)의 화면 조작 전체를 Playwright로 옮긴 것.
사용자 지시(2026-11-10): "playwright으로 할거면 playwright으로 하던가 selenium 말고".

- 화면 순서/규칙(29단계 SOP, 실측 메모)은 Selenium판 docstring이 원본이다 - 여기서는
  같은 순서를 Playwright Locator로 옮기고, 2026-11-10 TO 7998558에서 새로 확인된
  DHL 사이트 변경을 처음부터 반영했다:
    1) 로그인 직후 '업데이트된 약관 승인' 화면 -> 알림 없이 필수 체크 + '계속' (사용자 지시)
    2) 포장 화면은 '다음' 뒤에도 위 섹션이 남음 -> 다음 화면 제목('지불 방법을 선택해')으로 판정
    3) 픽업 위치 옵션 'Front Door'(대문자 D) -> 대소문자 무시
    4) 최종 '완료'가 button이 아니라 링크 모양 -> 보이는 '완료' 말단 요소를 찾아 클릭
    5) 완료 뒤 주소가 '#/print?shipmentId='(선택된 문서 출력 화면)
    6) 라벨: 인쇄 창 닫기 -> '#/complete?shipmentId=' '문서 다운로드' -> 다운로드 이벤트로 zip
       -> TransportLabel_*.pdf 저장 (사용자 지시 "창 닫고 문서 다운로드에서 transportlabel 저장")
- 입력은 fill() 대신 실제 키 입력(클릭 -> Ctrl+A -> Backspace -> 한 글자씩)으로 넣는다
  (같은 날 오라클 Playwright판에서 fill()이 화면 프레임워크에 반영 안 되는 문제를 겪은 교훈).
- 화면과 무관한 부분(로그/알림/OTP 메일/CI·제원 파싱/수출신고실적/용마 메일)은
  Selenium판 모듈의 함수를 그대로 재사용한다(중복 구현 금지 원칙).
- 같은 프로세스에 이미 Playwright가 떠 있으면(rebalance_watcher_playwright) 그 인스턴스를
  재사용한다 - 한 스레드에서 sync_playwright()를 두 번 시작하면 에러가 나기 때문.
"""

from __future__ import annotations

import os
import re
import sys
import glob
import time
import zipfile
import base64
import argparse
from datetime import datetime, timedelta

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

# 화면과 무관한 공용 부분은 dhl_common.py에서 가져온다(2026-12-01 옛 Selenium판에서 분리).
import dhl_common as _base  # noqa: E402
from dhl_common import (  # noqa: E402,F401  (rebalance_watcher가 dhl.xxx로 쓰는 것들 재노출)
    log, send_alert, _acquire_singleton_lock, _find_dhl_otp_code, _format_hs_for_dhl,
    _resolve_packages, _is_created_page,
    DHL_HOME_URL, DHL_USER_EMAIL, DHL_PASSWORD, RECIPIENT_SEARCH_NAME, DHL_CUSTOMER_NUMBER,
    ITEM_DESC_SUFFIX, PACKAGE_WEIGHT_BUFFER_KG, PICKUP_WINDOW_CLOSE_MIN, PICKUP_LOCATION,
    PICKUP_WINDOW_OPEN_MIN,
    DHL_LABEL_FOLDER, CI_FOLDER_PATH, SERVICE_CUTOFF_HOUR, FEDEX_HOLIDAYS, ORIGIN_CODE_TO_FEDEX,
    parse_yongma_dims, _find_yongma_reply_body, parse_ci_pdf_items, crosscheck_export_declaration,
    send_label_to_yongma_draft, update_export_declaration_bl,
)
from fedex_common import SHAREPOINT_STOCK_MOVEMENTS_URL  # noqa: E402  (2026-12-01 공용 부품 분리)

ICBL_DIR = (r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
            r"\10. 수입\인천관세법인 C.I 확인")
sys.path.insert(0, ICBL_DIR)
import icbl_ci_watcher_playwright as _icp  # noqa: E402

EDGE_OWNER = "dhl_export_arrange"
SHAREPOINT_SITE_PATH = "/sites/APACOperation"
SHAREPOINT_LIST_TITLE = "APAC Stock Movements"

_OWN = {"pw": None, "browser": None}


# ==============================================================
# 브라우저 연결 / 공용 헬퍼
# ==============================================================
def _playwright():
    """같은 스레드에 이미 시작된 Playwright가 있으면 재사용(rebalance_watcher_playwright 안에서
    불릴 때), 없으면 이 모듈 전용으로 시작한다."""
    pw = getattr(_icp._PW_LOCAL, "pw", None)
    if pw is not None:
        return pw
    if _OWN["pw"] is None:
        from playwright.sync_api import sync_playwright
        _OWN["pw"] = sync_playwright().start()
    return _OWN["pw"]


def _dhl_browser():
    b = _OWN["browser"]
    if b is not None:
        try:
            _ = b.contexts[0].pages
            return b
        except Exception:
            _OWN["browser"] = None
    _icp.ensure_edge_running(EDGE_OWNER)
    port, _ = _icp._resolve_edge_target(EDGE_OWNER)
    _OWN["browser"] = _playwright().chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
    return _OWN["browser"]


def get_dhl_page():
    """DHL 전용 Edge(포트 9337)에 새 탭을 연다."""
    page = _dhl_browser().contexts[0].new_page()
    page.set_default_timeout(30_000)
    return page


def _vis(page, selector: str):
    loc = page.locator(selector)
    return loc.and_(page.locator("*:visible"))


def _save_diag(page, tag: str) -> str:
    path = os.path.join(ROOT, f"_diag_dhl_{tag}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    try:
        page.screenshot(path=path)
        log(f"  [진단] 화면 캡처: {os.path.basename(path)} (URL: {page.url})")
    except Exception as e:
        log(f"  [진단] 스크린샷 실패: {e}")
    return path


def _type(loc, value: str, delay: int = 25) -> None:
    """실제 키 입력으로 넣는다(클릭 -> 전체선택 -> 지우기 -> 한 글자씩)."""
    loc.click()
    loc.press("Control+a")
    loc.press("Backspace")
    if value:
        loc.press_sequentially(str(value), delay=delay)


def _body_text(page) -> str:
    try:
        return page.inner_text("body")
    except Exception:
        return ""


def _any_visible_text(page, text: str) -> bool:
    try:
        return _vis(page, f"xpath=//*[contains(normalize-space(.),'{text}')]").count() > 0
    except Exception:
        return False


# 보이는 요소 중 텍스트가 맞는 클릭 대상 고르기. (텍스트 길이, 태그 우선순위)가 가장 작은 것 -
# '다음' 버튼을 감싼 wrapper div가 먼저 잡혀 클릭이 헛도는 함정 방지(2026-09-15 실측).
_PICK_JS = r"""(texts) => {
  const rank = t => (['BUTTON','A','INPUT'].includes(t) ? 0 : 1);
  const vis = e => !!(e.offsetParent || e.getClientRects().length) &&
                   getComputedStyle(e).visibility !== 'hidden';
  const cands = [...document.querySelectorAll('a,button,span,div,td,input,[role=button],[role=link]')]
      .filter(e => vis(e) && !e.disabled);
  for (const mode of ['exact', 'contains']) {
    let best = null, bk = null;
    for (const e of cands) {
      const t = (e.innerText || e.value || '').trim().replace(/\s+/g, ' ');
      if (!t) continue;
      const ok = mode === 'exact' ? texts.includes(t) : texts.some(x => t.includes(x));
      if (!ok) continue;
      const k = [t.length, rank(e.tagName)];
      if (!best || k[0] < bk[0] || (k[0] === bk[0] && k[1] < bk[1])) { best = e; bk = k; }
    }
    if (best) return best;
  }
  return null;
}"""


def _click_first_visible(page, texts, timeout: float = 8.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        h = page.evaluate_handle(_PICK_JS, list(texts))
        el = h.as_element()
        if el is not None:
            txt = (el.inner_text() or "").strip()
            try:
                el.click(timeout=5_000)
            except Exception:
                el.evaluate("e => e.click()")
            log(f"[DHL] 클릭: '{txt[:40]}' (후보 텍스트={list(texts)})")
            time.sleep(1.5)
            return el
        time.sleep(0.5)
    _save_diag(page, "click_" + re.sub(r"\W+", "_", texts[0])[:20])
    raise RuntimeError(f"DHL 화면에서 클릭 대상을 못 찾음: {texts}")


def _advance_to_next_step(page, marker_text: str, timeout: float = 12.0,
                          next_marker: str | None = None) -> None:
    start_url = page.url
    deadline = time.time() + timeout
    while time.time() < deadline:
        _click_first_visible(page, ["다음"])
        time.sleep(1.5)
        if page.url != start_url:
            return
        if next_marker and _any_visible_text(page, next_marker):
            return
        if not _any_visible_text(page, marker_text):
            return
        time.sleep(1)
    _save_diag(page, "advance_stuck")
    raise RuntimeError(f"'다음' 클릭을 반복해도 '{marker_text}' 화면을 벗어나지 못함")


def _fill_by_name(page, name: str, value: str, occurrence: int = 0) -> bool:
    els = _vis(page, f"[name='{name}']")
    if els.count() <= occurrence:
        log(f"  [경고] name='{name}' 입력칸을 못 찾음(값 '{value}' 미입력) - 셀렉터 실측 필요")
        return False
    _type(els.nth(occurrence), value)
    log(f"  [DHL] name='{name}' 입력: {value}")
    return True


def _fill_autocomplete_by_name(page, name: str, value: str, occurrence: int = 0) -> bool:
    els = _vis(page, f"[name='{name}']")
    if els.count() <= occurrence:
        log(f"  [경고] name='{name}' 입력칸을 못 찾음(값 '{value}' 미입력) - 셀렉터 실측 필요")
        return False
    _type(els.nth(occurrence), value, delay=40)
    time.sleep(1.2)
    opts = _vis(page, "xpath=//li[contains(@class,'option') or contains(@class,'suggest')]"
                      " | //ul[contains(@class,'dropdown')]//li")
    if opts.count():
        picked = (opts.first.inner_text() or "").strip()[:30]
        opts.first.evaluate("e => e.click()")
        log(f"  [DHL] name='{name}' 자동완성 선택: {picked}")
    else:
        log(f"  [DHL] name='{name}' 직접 입력(자동완성 목록 없음): {value}")
    return True


def _select_label(sel, wanted: str, partial: bool = True) -> str | None:
    """select에서 wanted와 같은(대소문자 무시) 옵션, 없으면 포함하는 옵션을 고른다."""
    opts = [t.strip() for t in sel.evaluate("e => [...e.options].map(o => o.text)")]
    hit = next((t for t in opts if t.lower() == wanted.lower()), None)
    if hit is None and partial:
        hit = next((t for t in opts if wanted.lower() in t.lower()), None)
    if hit is not None:
        sel.select_option(label=hit)
    return hit


def _selected_text(sel) -> str:
    return (sel.evaluate("e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text : ''")
            or "").strip()


def _dismiss_cookie_banner(page) -> None:
    for txt in ("모두 수락", "Accept All", "Accept all", "전체 동의", "모두 동의"):
        els = _vis(page, f"xpath=//*[normalize-space(.)='{txt}']")
        if els.count():
            try:
                els.first.click(timeout=3_000)
            except Exception:
                els.first.evaluate("e => e.click()")
            log(f"[DHL] 쿠키 배너 닫음('{txt}')")
            time.sleep(1)
            return


# ==============================================================
# 1~4단계) 로그인 (+ 약관 승인 화면 자동 처리)
# ==============================================================
def _accept_updated_terms(page) -> bool:
    body = _body_text(page)
    if not any(k in body for k in ("약관 승인", "약관을 업데이트", "Updated Terms",
                                    "updated our terms", "Accept Updated Terms")):
        return False
    boxes = page.locator("input[type='checkbox']")
    for i in range(boxes.count()):
        b = boxes.nth(i)
        try:
            if not b.is_checked():
                try:
                    b.check(timeout=3_000)
                except Exception:
                    b.evaluate("e => e.click()")
        except Exception:
            pass
    if boxes.count() == 0:
        roles = page.locator("xpath=//*[@role='checkbox' and not(@aria-checked='true')]")
        for i in range(roles.count()):
            try:
                roles.nth(i).click(timeout=3_000)
            except Exception:
                pass
    time.sleep(0.5)
    btns = _vis(page, "xpath=//button[normalize-space(.)='계속' or normalize-space(.)='Continue']")
    if not btns.count():
        _save_diag(page, "terms_no_continue")
        return False
    try:
        btns.first.click(timeout=5_000)
    except Exception:
        btns.first.evaluate("e => e.click()")
    log("[DHL] '업데이트된 약관 승인' 화면 - 필수 동의 체크 후 '계속' 클릭(사용자 지시로 자동 처리)")
    time.sleep(4)
    return True


def _logged_in_url(url: str) -> bool:
    return "login=successful" in url or "createNewShipmentTab" in url


def open_and_login(page) -> None:
    log("[DHL] 홈 접속")
    page.goto(DHL_HOME_URL, wait_until="domcontentloaded")
    time.sleep(3)
    _dismiss_cookie_banner(page)
    if _logged_in_url(page.url):
        log("[DHL] 이미 로그인된 세션 - 로그인 단계 건너뜀")
        return

    links = _vis(page, "xpath=//a[normalize-space(.)='Login' or normalize-space(.)='로그인']"
                       " | //button[normalize-space(.)='Login' or normalize-space(.)='로그인']")
    if links.count():
        # 2026-11-10 실측: 상단 로그인 링크를 Playwright로 클릭하면 이동하지 않고
        # '#/getQuoteTab'으로만 바뀌었다 - 링크의 실제 주소(dhlpass 인증 URL)로 직접 이동한다.
        href = links.first.get_attribute("href") or ""
        if "dhlpass" in href:
            page.goto(href, wait_until="domcontentloaded")
        else:
            try:
                links.first.click(timeout=5_000)
            except Exception:
                links.first.evaluate("e => e.click()")
    # 로그인 링크 뒤 dhlpass로 넘어가는 리다이렉트가 몇 초 걸린다 - 도착할 때까지 기다린다
    # (2026-11-10 Playwright판 첫 시험: 3초만 기다리고 판정해 ID/PW 제출을 건너뛰었다)
    deadline = time.time() + 20
    while time.time() < deadline and "dhlpass.dhl.com" not in page.url and not _logged_in_url(page.url):
        time.sleep(0.5)
    if _logged_in_url(page.url):
        log("[DHL] 이미 로그인된 세션 - 로그인 단계 건너뜀")
        return

    if "dhlpass.dhl.com" in page.url:
        try:
            page.locator("input[type='password']").first.wait_for(state="visible", timeout=15_000)
        except Exception:
            pass
        _dismiss_cookie_banner(page)
        time.sleep(1.5)
        email = page.locator("input[type='email'], input[name*='mail' i]").first
        pw = page.locator("input[type='password']").first
        email.wait_for(state="visible", timeout=10_000)
        _dismiss_cookie_banner(page)
        _type(email, DHL_USER_EMAIL, delay=15)
        if (email.input_value() or "").strip() != DHL_USER_EMAIL:
            _type(email, DHL_USER_EMAIL, delay=15)
        _type(pw, DHL_PASSWORD, delay=15)
        btns = _vis(page, "xpath=//button[normalize-space(.)='Login' or normalize-space(.)='로그인']")
        if not btns.count():
            _save_diag(page, "no_login_button")
            raise RuntimeError("DHL Pass 로그인 화면에서 Login/로그인 버튼을 못 찾음")
        btns.first.click()
        log("[DHL] ID/PW 제출")
        time.sleep(4)

    # MFA(OTP) - Selenium판과 같은 추정 구현(실측 전)
    otp_inputs = None
    otp_deadline = time.time() + 20
    while time.time() < otp_deadline:
        if _logged_in_url(page.url):
            break
        cand = _vis(page, "input[name*='otp' i], input[name*='code' i], input[id*='otp' i], input[id*='code' i]")
        if cand.count():
            otp_inputs = cand
            break
        if "dhlpass.dhl.com" in page.url and _accept_updated_terms(page):
            continue
        time.sleep(1)
    if otp_inputs is not None:
        log(f"[DHL] MFA 입력칸 발견({otp_inputs.count()}개) - Outlook에서 코드 조회")
        code = None
        code_deadline = time.time() + 60
        while time.time() < code_deadline and not code:
            code = _find_dhl_otp_code()
            if not code:
                time.sleep(5)
        if not code:
            _save_diag(page, "otp_mail_not_found")
            raise RuntimeError("DHL MFA 코드 메일을 못 찾음(Outlook) - 수동 로그인 필요")
        if otp_inputs.count() == 1:
            _type(otp_inputs.first, code)
        else:
            for i, ch in enumerate(code[:otp_inputs.count()]):
                otp_inputs.nth(i).press_sequentially(ch)
        _click_first_visible(page, ["인증", "확인", "Verify", "Submit", "Continue"])
        time.sleep(3)

    deadline = time.time() + 30
    terms_done = 0
    while time.time() < deadline:
        url = page.url
        if _logged_in_url(url) or "shipment" in url.lower():
            log(f"[DHL] 로그인 완료 확인: {url[:80]}")
            return
        if terms_done < 2 and "dhlpass.dhl.com" in url and _accept_updated_terms(page):
            terms_done += 1
            deadline = max(deadline, time.time() + 20)
            continue
        time.sleep(1)
    _save_diag(page, "after_login")
    raise RuntimeError("DHL 로그인 후 상태를 확인 못 함")


# ==============================================================
# 5~8단계) 수취인 주소록 + 상세 확인
# ==============================================================
def _recipient_input(page):
    ins = _vis(page, "input[placeholder*='도로명'], input[placeholder*='우편번호']")
    n = ins.count()
    return ins.nth(n - 1) if n else None   # A(발송인)가 위, B(수취인)가 아래 -> 마지막


def select_recipient_from_address_book(page, search_name: str = RECIPIENT_SEARCH_NAME) -> None:
    rec = None
    deadline = time.time() + 15
    while time.time() < deadline:
        rec = _recipient_input(page)
        if rec is not None:
            break
        time.sleep(0.5)
    if rec is None:
        _save_diag(page, "recipient_input_missing")
        raise RuntimeError("수취인(B) 입력칸을 못 찾음")
    _dismiss_cookie_banner(page)
    # 입력칸 포커스가 있어야 주소록 다이얼로그가 열린다(2026-09-15 실측). 무언가가 위를
    # 덮고 있어 일반 클릭이 막히면(2026-11-10 Playwright 시험) 강제 클릭으로 포커스만 준다.
    try:
        rec.click(timeout=5_000)
    except Exception:
        _save_diag(page, "recipient_click_blocked")
        rec.click(force=True, timeout=5_000)
    time.sleep(1)

    icons = _vis(page, "i.dhlicon-address-book")
    if icons.count() < 2:
        _save_diag(page, "address_book_icons")
        raise RuntimeError(f"주소록 아이콘을 2개(A/B) 못 찾음(발견 {icons.count()}개)")
    best, best_y = None, -1
    for i in range(icons.count()):
        bb = icons.nth(i).bounding_box() or {}
        if bb.get("y", -1) > best_y:
            best, best_y = icons.nth(i), bb.get("y", -1)
    btn = best.locator("xpath=./ancestor::*[self::button or self::a][1]")
    try:
        btn.click(timeout=5_000)
    except Exception:
        btn.evaluate("e => e.click()")

    row = _vis(page, f"xpath=//td[normalize-space(.)='{search_name}']")
    try:
        row.first.wait_for(state="visible", timeout=10_000)
    except Exception:
        _save_diag(page, "address_book_search")
        raise RuntimeError(f"주소록에서 '{search_name}'을 못 찾음(다이얼로그가 안 열렸을 수 있음)")
    for _ in range(3):
        try:
            row.first.click(timeout=5_000)
            break
        except Exception:
            time.sleep(1)
    else:
        row.first.evaluate("e => e.click()")
    log(f"[DHL] 주소록에서 수취인 선택 클릭: {search_name}")

    filled = None
    deadline = time.time() + 8
    while time.time() < deadline:
        cur = _recipient_input(page)
        val = (cur.input_value() or "").strip() if cur is not None else ""
        if val and "yoongil chae" not in val.lower():
            filled = val
            break
        time.sleep(0.5)
    if not filled:
        _save_diag(page, "address_book_not_filled")
        raise RuntimeError(f"주소록에서 '{search_name}' 클릭 후에도 수취인(B) 필드가 안 채워짐")
    log(f"[DHL] 주소록에서 수취인 선택 확인: {filled}")
    time.sleep(1)


def confirm_addresses_and_continue(page) -> None:
    _click_first_visible(page, ["다음"])
    time.sleep(3)
    _click_first_visible(page, ["다음"])
    time.sleep(2)


# ==============================================================
# 9~15단계) Commercial + 품목
# ==============================================================
def select_commercial_purpose(page) -> None:
    goods = _vis(page, "xpath=//*[normalize-space(.)='물품' or normalize-space(.)='Non-Documents']")
    if goods.count():
        goods.first.evaluate("e => e.click()")
        time.sleep(1)
    sel = page.locator("select[name='shippingPurpose']").first
    try:
        sel.wait_for(state="attached", timeout=10_000)
    except Exception:
        _save_diag(page, "no_shipping_purpose")
        raise RuntimeError("shippingPurpose select를 못 찾음")
    sel.select_option(label="Commercial")
    log("[DHL] 발송 용도: Commercial 선택")
    time.sleep(1)
    _click_first_visible(page, ["다음"])
    time.sleep(2)


def _switch_price_currency_to_krw(page, occurrence: int = 0) -> None:
    sels = _vis(page, "select[name='currentCurrency']")
    if sels.count() <= occurrence:
        log("  [경고] currentCurrency select를 못 찾음(값 'KRW' 미선택) - 셀렉터 실측 필요")
        return
    sels.nth(occurrence).select_option(label="KRW")
    log("  [DHL] 통화 USD -> KRW 변경")


def fill_items(page, ci_rows: list[dict], total_weight_kg: float | None) -> None:
    total_qty = sum((r.get("qty") or 1) for r in ci_rows) or None
    for idx, row in enumerate(ci_rows):
        qty = row.get("qty") or 1
        unit_price = (row["amount"] / qty) if row.get("amount") is not None and qty else None
        unit_weight = (total_weight_kg / total_qty) if (total_weight_kg and total_qty) else None
        hs = _format_hs_for_dhl(row.get("hs_code"))
        desc = f"{row.get('description') or ''} {ITEM_DESC_SUFFIX}".strip()
        origin_name = ORIGIN_CODE_TO_FEDEX.get(row.get("origin"), row.get("origin"))
        log(f"[DHL] 품목 {idx + 1}: 설명='{desc}', HS={hs}, 개당가격(KRW로 넣을 값)={unit_price}, "
            f"개당중량(kg)={unit_weight}, 원산지={origin_name}, 수량={qty}")
        if idx > 0:
            _click_first_visible(page, ["품목추가", "품목 추가", "Add Item"])
            time.sleep(1)
        _fill_by_name(page, "description", desc, idx)
        _fill_by_name(page, "commodityCode", hs, idx)
        _switch_price_currency_to_krw(page, idx)
        if unit_price is not None:
            _fill_by_name(page, "itemValue", f"{unit_price:.2f}", idx)
        if unit_weight is not None:
            _fill_by_name(page, "weight", f"{unit_weight:.3f}", idx)
        _fill_by_name(page, "quantity", str(qty), idx)
        if origin_name:
            _fill_autocomplete_by_name(page, "countryName", origin_name, idx)
    _click_first_visible(page, ["다음"])
    time.sleep(2)


# ==============================================================
# 16~20단계) 인보이스 양식 + 패키지 + 고객번호/인코텀
# ==============================================================
def _select_my_own_package(page, occurrence: int = 0) -> None:
    inputs = _vis(page, "input[name='packagingName']")
    if inputs.count() <= occurrence:
        _save_diag(page, "no_packaging_input")
        raise RuntimeError("포장 종류 입력칸(packagingName)을 못 찾음")
    inputs.nth(occurrence).click()
    time.sleep(1)

    def _confirmed() -> bool:
        cur = _vis(page, "input[name='packagingName']")
        return bool(cur.count() > occurrence
                    and "My Own Package" in (cur.nth(occurrence).input_value() or ""))

    for method in ("native", "js", "native", "js"):
        opts = _vis(page, "xpath=//li[contains(normalize-space(.),'My Own Package')]")
        if not opts.count():
            break
        try:
            if method == "native":
                opts.first.click(timeout=3_000)
            else:
                opts.first.evaluate("e => e.click()")
        except Exception:
            pass
        time.sleep(1)
        if _confirmed():
            log("  [DHL] 포장 종류: My Own Package 선택 확인")
            return
    _save_diag(page, "my_own_package_not_confirmed")
    raise RuntimeError("'My Own Package' 선택이 확정되지 않음(입력칸에 값이 안 들어감)")


def _fill_package(page, idx: int, box: dict) -> None:
    pkg_weight = (box.get("weight") or 0) + PACKAGE_WEIGHT_BUFFER_KG
    _fill_by_name(page, "quantity", "1", idx)
    _fill_by_name(page, "weight", f"{pkg_weight:.3f}", idx)
    _fill_by_name(page, "length", str(box.get("L")), idx)
    _fill_by_name(page, "width", str(box.get("W")), idx)
    _fill_by_name(page, "height", str(box.get("H")), idx)


def use_own_invoice_and_package(page, packages: list[dict]) -> None:
    _click_first_visible(page, ["내 인보이스 양식 사용", "Use my own invoice"])
    time.sleep(1)
    _click_first_visible(page, ["다음"])
    time.sleep(2)
    for idx, box in enumerate(packages):
        if idx > 0:
            _click_first_visible(page, ["포장종류 추가", "포장 종류 추가", "Add Package"])
            time.sleep(1)
        _select_my_own_package(page, idx)
        _fill_package(page, idx, box)

    # 포장 종류 드롭다운이 다시 열려 값이 비는 경우 대비: 제목 클릭으로 닫고 비었으면 재입력
    title = _vis(page, "xpath=//*[contains(normalize-space(text()),'포장 종류를 선택해')]")
    if title.count():
        try:
            title.first.click(timeout=3_000)
        except Exception:
            pass
        time.sleep(1)
    for idx, box in enumerate(packages):
        cur = _vis(page, "input[name='packagingName']")
        if cur.count() > idx and not (cur.nth(idx).input_value() or "").strip():
            log("  [경고] 포장 종류 드롭다운이 다시 비어 있음 - 재입력")
            _select_my_own_package(page, idx)
            _fill_package(page, idx, box)

    _advance_to_next_step(page, "포장 종류를 선택해", next_marker="지불 방법을 선택해", timeout=20.0)


def fill_customer_number_and_incoterm(page) -> None:
    page.locator("select[name='transportationPaymentType']").first.select_option(value="ALTERNATE_DHLACCOUNT")
    time.sleep(1)
    _fill_by_name(page, "accountNumber", DHL_CUSTOMER_NUMBER)

    duties = page.locator("select[name='dutiesPaymentType']").first
    if "수취인" not in _selected_text(duties):
        for want in ("수취인", "Recipient", "Receiver"):
            if _select_label(duties, want):
                break
    inco = page.locator("select[name='incoterm']").first
    if "DAP" not in _selected_text(inco):
        _select_label(inco, "DAP")
    log(f"[DHL] 고객번호={DHL_CUSTOMER_NUMBER}, 관부가세={_selected_text(duties)}, "
        f"인코텀={_selected_text(inco)}")
    _advance_to_next_step(page, "지불 방법을 선택해")


# ==============================================================
# 21~25단계) 발송일/서비스 + 세관 문서
# ==============================================================
def select_ship_date_and_service(page) -> None:
    now = datetime.now()
    target = now.date() if now.hour < SERVICE_CUTOFF_HOUR else now.date() + timedelta(days=1)
    while target.weekday() >= 5 or target.strftime("%Y-%m-%d") in FEDEX_HOLIDAYS:
        target += timedelta(days=1)
    log(f"[DHL] 발송일 계산: {target.strftime('%Y-%m-%d')}(컷오프 {SERVICE_CUTOFF_HOUR}시 기준)")
    if target != now.date():
        tabs = _vis(page, f"xpath=//*[normalize-space(.)='{target.day}']"
                          "/ancestor::*[contains(@class,'delivery-tabs__item-content')][1]")
        if tabs.count():
            try:
                tabs.first.click(timeout=5_000)
            except Exception:
                tabs.first.evaluate("e => e.click()")
            time.sleep(2)
        else:
            log(f"  [경고] 발송일 탭에서 '{target.day}'일을 못 찾음 - 기본 선택값(오늘)으로 진행")
    else:
        log("[DHL] 오늘 날짜가 이미 컷오프 기준과 일치 - 탭 변경 불필요")

    sel = _vis(page, "xpath=//a[normalize-space(.)='선택' or normalize-space(.)='Select']")
    try:
        sel.first.wait_for(state="visible", timeout=20_000)
    except Exception:
        _save_diag(page, "no_service_select")
        raise RuntimeError("서비스 '선택' 버튼을 못 찾음")
    try:
        sel.first.click(timeout=5_000)
    except Exception:
        sel.first.evaluate("e => e.click()")
    log("[DHL] 서비스 선택")
    _advance_to_next_step(page, "발송일을 선택해")


def attach_customs_document(page, ci_paths: list[str]) -> None:
    fi = page.locator("input[type='file']")
    if not fi.count():
        _save_diag(page, "no_file_input")
        raise RuntimeError("세관 문서 업로드용 file input을 못 찾음")
    fi.first.set_input_files(ci_paths[0])
    log(f"[DHL] 세관 문서 첨부: {os.path.basename(ci_paths[0])}")
    try:
        _vis(page, "xpath=//*[contains(normalize-space(.),'업로드 되었으며')]").first.wait_for(
            state="visible", timeout=10_000)
    except Exception:
        log("  [경고] 업로드 완료 배너를 못 봤음 - 그래도 진행")
    _advance_to_next_step(page, "세관문서 업로드")


# ==============================================================
# 26~29단계) 픽업 + 반송 운송장 + 동의 후 계속
# ==============================================================
# 픽업 시간 슬라이더(ion.rangeSlider) 상태를 브라우저 안에서 직접 읽는다.
# 2026-11-10 원인: 예전엔 Playwright inner_text()로 span.irs-min/irs-max를 읽었는데, DHL은
# 최소/최대 라벨을 숨겨둬서(visibility:hidden) inner_text가 빈 문자열 -> '범위를 못 읽음'으로
# 조정을 통째로 건너뛰었고, TO 7998558(AWB 7630589352) 픽업이 DHL 기본값 11:00~17:30으로
# 잡혔다(용마 마감 17시 초과). textContent는 숨김과 무관하게 값이 들어 있다.
_SLIDER_STATE_JS = r"""() => {
  const toMin = s => { const m = /(\d{1,2}):(\d{2})/.exec(s || ''); return m ? (+m[1]) * 60 + (+m[2]) : null; };
  const res = [];
  document.querySelectorAll('.irs').forEach((irs, i) => {
    const r = irs.getBoundingClientRect();
    const t = c => { const e = irs.querySelector('.' + c); return e ? (e.textContent || '').trim() : null; };
    let from = toMin(t('irs-from')), to = toMin(t('irs-to'));
    const single = (t('irs-single') || '').match(/\d{1,2}:\d{2}/g) || [];
    if (from === null && single.length === 2) from = toMin(single[0]);
    if (to === null && single.length === 2) to = toMin(single[1]);
    res.push({ i, visible: r.width > 0 && r.height > 0, lo: toMin(t('irs-min')), hi: toMin(t('irs-max')),
               from, to, raw: [t('irs-min'), t('irs-max'), t('irs-from'), t('irs-to'), t('irs-single')] });
  });
  return res;
}"""


def _hm(m) -> str:
    return "?" if m is None else f"{m // 60:02d}:{m % 60:02d}"


def _pickup_slider_state(page, idx: int | None = None) -> dict | None:
    try:
        states = page.evaluate(_SLIDER_STATE_JS) or []
    except Exception as e:
        log(f"  [경고] 픽업 슬라이더 상태 읽기 실패: {e}")
        return None
    if idx is not None:
        return next((s for s in states if s.get("i") == idx), None)
    vis = [s for s in states if s.get("visible") and s.get("from") is not None and s.get("to") is not None]
    return vis[0] if vis else None


def _dump_pickup_html(page) -> None:
    """슬라이더를 못 읽었을 때 다음에 원인을 바로 볼 수 있게 픽업 영역 HTML을 남긴다."""
    try:
        html = page.evaluate("""() => {
            const h = [...document.querySelectorAll('h1,h2,h3,h4,legend,div,section')]
              .find(e => (e.textContent || '').includes('픽업 예약을 하시겠습니까') && e.children.length < 40);
            let el = h; for (let k = 0; k < 4 && el && el.parentElement; k++) el = el.parentElement;
            return (el || document.body).outerHTML.slice(0, 200000);
        }""")
        p = os.path.join(ROOT, f"_diag_dhl_pickup_html_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html")
        with open(p, "w", encoding="utf-8") as f:
            f.write(html or "")
        log(f"  [진단] 픽업 영역 HTML 저장: {os.path.basename(p)}")
    except Exception as e:
        log(f"  [진단] 픽업 영역 HTML 저장 실패: {e}")


def _drag_slider_handle(page, idx: int, which: str, target: int, lo: int, hi: int) -> int | None:
    """슬라이더 idx의 from/to 손잡이를 target(분)으로 옮긴다. 옮긴 뒤 라벨을 다시 읽어
    어긋난 만큼 최대 4번 보정한다. 최종 값(분)을 돌려준다."""
    irs = page.locator(".irs").nth(idx)
    handle = irs.locator(f"span.irs-slider.{which}, span.irs-handle.{which}").first
    line = irs.locator("span.irs-line").first
    cur = prev = None
    for _ in range(4):
        st = _pickup_slider_state(page, idx) or {}
        cur = st.get(which)
        if cur is None or cur == target:
            return cur
        try:
            handle.scroll_into_view_if_needed(timeout=3_000)
        except Exception:
            pass
        hb, lb = handle.bounding_box(), line.bounding_box()
        if not hb or not lb or hi <= lo:
            log(f"  [경고] 픽업 슬라이더 손잡이({which}) 위치를 못 읽음")
            return cur
        dx = (target - cur) * lb["width"] / (hi - lo)
        # 최소값에 붙어 더 못 가는 경우(같은 값 반복)는 그만둔다
        if _ > 0 and cur == prev:
            return cur
        prev = cur
        cx, cy = hb["x"] + hb["width"] / 2, hb["y"] + hb["height"] / 2
        page.mouse.move(cx, cy)
        page.mouse.down()
        page.mouse.move(cx + dx, cy, steps=12)
        page.mouse.up()
        time.sleep(0.8)
    st = _pickup_slider_state(page, idx) or {}
    return st.get(which, cur)


def _set_pickup_window(page) -> bool:
    """픽업 시간을 [08:00 또는 DHL이 허용하는 가장 빠른 시각] ~ [16:30]으로 맞춘다.
    (16:30 = 용마 픽업 마감 17시 30분 전, 2026-09-15 지시 / 08:00 = 2026-11-10 지시
     "DHL도 오전이면 08:00부터" - FedEx 다음날 픽업 08:00과 같은 규칙)
    맞췄으면(가장 늦은 시간 <= 16:30) True."""
    s = None
    deadline = time.time() + 8
    while time.time() < deadline:
        s = _pickup_slider_state(page)
        if s:
            break
        time.sleep(0.5)
    if not s:
        log("  [경고] 픽업 시간 슬라이더를 못 읽음 - 시간 조정 못 함")
        _save_diag(page, "pickup_slider_unread")
        _dump_pickup_html(page)
        return False
    idx = s["i"]
    # 2026-11-10 실측: DHL 슬라이더는 values 배열 방식이라 irs-min/irs-max 라벨이 시각이 아니라
    # 순번('0'/'1')이다 -> 진짜 최소/최대를 모르면 현재 손잡이 값을 범위로 보고, 가장 빠른
    # 시간은 08:00 쪽으로 끌어본다(DHL이 허용하는 최솟값에서 손잡이가 알아서 멈춘다).
    lo_known = s.get("lo") is not None
    lo = s["lo"] if lo_known else s["from"]
    hi = s["hi"] if s.get("hi") is not None else s["to"]
    log(f"  [DHL] 픽업 슬라이더: 예약 가능 {_hm(lo) if lo_known else '?'}~{_hm(hi)}, "
        f"현재 {_hm(s['from'])}~{_hm(s['to'])} (raw={s.get('raw')})")
    want_to = min(PICKUP_WINDOW_CLOSE_MIN, hi)
    want_from = max(PICKUP_WINDOW_OPEN_MIN, lo) if lo_known else PICKUP_WINDOW_OPEN_MIN
    if want_to <= want_from:
        log(f"  [경고] 목표 창이 성립 안 함(가장 빠른 {_hm(want_from)} >= 가장 늦은 {_hm(want_to)})")
        return s["to"] <= PICKUP_WINDOW_CLOSE_MIN
    if s["to"] != want_to:
        _drag_slider_handle(page, idx, "to", want_to, lo, hi)
    if s["from"] != want_from:
        _drag_slider_handle(page, idx, "from", want_from, lo, hi)
    f = _pickup_slider_state(page, idx) or {}
    log(f"  [DHL] 픽업 시간 설정 결과: {_hm(f.get('from'))} ~ {_hm(f.get('to'))} "
        f"(목표 {_hm(want_from)} ~ {_hm(want_to)})")
    return f.get("to") is not None and f["to"] <= PICKUP_WINDOW_CLOSE_MIN


def _existing_pickup_number(page, wait: float = 3.0) -> str | None:
    """'해당 날짜 및 장소에 픽업 요청 CBJxxxx 이 이미 예약되어 있습니다' 안내가 있으면 그 번호."""
    deadline = time.time() + wait
    while True:
        m = re.search(r"픽업\s*요청\s*([A-Z0-9]{6,})\s*이\s*이미\s*예약", _body_text(page) or "")
        if m or time.time() >= deadline:
            return m.group(1) if m else None
        time.sleep(0.5)


def _choose_no_pickup(page) -> bool:
    no_radio = page.locator("input[type='radio'][name='needsPickup']:not([value='pickup'])").first
    no_label = page.locator("label").filter(has=page.locator(
        "input[type='radio'][name='needsPickup']:not([value='pickup'])")).first
    for how in ("label", "radio_force", "text"):
        try:
            if how == "label":
                no_label.click(timeout=5_000)
            elif how == "radio_force":
                no_radio.check(force=True, timeout=5_000)
            else:
                _vis(page, "xpath=//*[normalize-space(.)='아니요']").last.click(timeout=5_000)
        except Exception:
            pass
        time.sleep(1.2)
        try:
            if no_radio.is_checked():
                log(f"[DHL] 픽업 '아니요' 선택 확인({how})")
                return True
        except Exception:
            pass
    return False


def reserve_pickup(page) -> None:
    yes = _vis(page, "xpath=//*[contains(normalize-space(.),'네 - 픽업 예약')]")
    if not yes.count():
        _save_diag(page, "no_pickup_yes_tile")
        raise RuntimeError("'네 - 픽업 예약' 옵션을 못 찾음")
    # 2026-11-10 실측: 타일은 <label><input type=radio name=needsPickup value=pickup>
    # <span>네 - 픽업 예약</span></label> 구조 - 글자(span)만 눌러선 선택이 안 됐다.
    # 라벨을 누르고, 라디오가 실제로 체크됐는지 확인한다(안 되면 라디오를 직접 체크).
    radio = page.locator("input[type='radio'][name='needsPickup'][value='pickup']").first
    label = page.locator("label").filter(has=page.locator(
        "input[type='radio'][name='needsPickup'][value='pickup']")).first
    for how in ("label", "radio_force", "js"):
        try:
            if how == "label":
                label.click(timeout=5_000)
            elif how == "radio_force":
                radio.check(force=True, timeout=5_000)
            else:
                radio.evaluate("e => e.click()")
        except Exception:
            pass
        time.sleep(1.5)
        try:
            if radio.is_checked():
                log(f"[DHL] '네 - 픽업 예약' 선택 확인({how})")
                break
        except Exception:
            pass
    else:
        _save_diag(page, "pickup_yes_not_selected")
        raise RuntimeError("'네 - 픽업 예약' 선택이 안 됨")

    # 2026-11-10: 그날 같은 장소에 이미 픽업이 잡혀 있으면 DHL이 '네'를 누른 뒤에 안내를 띄운다
    # ('…픽업 요청 CBJxxxx 이 이미 예약되어 있습니다. 추가로 픽업이 필요하신 경우에만 네를 선택').
    # 화면에 처음 들어왔을 때는 안 보인다(실측). FedEx와 같은 규칙으로 또 잡지 않는다.
    existing = _existing_pickup_number(page)
    if existing:
        log(f"[DHL] 오늘 같은 장소에 픽업 {existing}이(가) 이미 예약돼 있음 - 추가 픽업 안 잡음")
        if _choose_no_pickup(page):
            _advance_to_next_step(page, "픽업 예약을 하시겠습니까")
            return
        log("  [경고] '아니요' 선택이 안 됨 - 픽업 예약으로 진행")

    if not _set_pickup_window(page):
        send_alert("[DHL] 픽업 시간 자동 조정 실패 - 확인 필요",
                   "DHL 픽업 예약 화면에서 시간을 08:00~16:30으로 맞추지 못했습니다.\n"
                   "DHL 기본값(가장 늦은 시간이 17시 이후일 수 있음)으로 예약될 수 있으니 "
                   "발송물 관리/픽업 내역에서 시간을 확인해주세요(용마 픽업 마감 17시).\n"
                   "진단 파일: Rebalance TO 자동화 폴더의 _diag_dhl_pickup_*")

    loc = page.locator("select[name='pickupLocation']")
    if loc.count():
        hit = _select_label(loc.first, PICKUP_LOCATION, partial=False)
        if not hit:
            _save_diag(page, "pickup_location_option")
            raise RuntimeError(f"픽업 위치 옵션에 '{PICKUP_LOCATION}'이 없음")
        log(f"[DHL] 픽업 위치: {hit}")
    else:
        log("  [경고] pickupLocation select를 못 찾음")
    _advance_to_next_step(page, "픽업 예약을 하시겠습니까")


def skip_return_waybill(page) -> None:
    no = _vis(page, "xpath=//*[normalize-space(.)='아니요']")
    if no.count():
        try:
            no.last.click(timeout=3_000)
        except Exception:
            no.last.evaluate("e => e.click()")
        time.sleep(1)
    _advance_to_next_step(page, "반송 운송장이 필요")


def agree_and_continue(page) -> None:
    btns = _vis(page, "xpath=//button[contains(@class,'btn_success')][normalize-space(.)='동의 후 계속']")
    if not btns.count():
        _save_diag(page, "no_agree_button")
        raise RuntimeError("'동의 후 계속' 버튼(button.btn_success)을 못 찾음")
    try:
        btns.first.click(timeout=5_000)
    except Exception:
        btns.first.evaluate("e => e.click()")
    time.sleep(2)
    _save_diag(page, "stop_agree_and_continue")
    log("[DHL] '동의 후 계속' 클릭 완료")


_FIND_DONE_JS = r"""() => {
  const xs = [...document.querySelectorAll('a,button,span,div,p')]
    .filter(e => (e.offsetParent || e.getClientRects().length) &&
                 (e.textContent || '').trim() === '완료' && e.children.length === 0);
  return xs.length ? xs[0] : null;
}"""


def _find_final_complete(page):
    h = page.evaluate_handle(_FIND_DONE_JS)
    return h.as_element()


def _click_final_complete(page, timeout: float = 45.0) -> None:
    """확인 모달의 '완료'를 눌러 **실제 운송장을 생성**한다(되돌릴 수 없음, 실패해도 재클릭 안 함)."""
    el = None
    deadline = time.time() + timeout
    while time.time() < deadline:
        el = _find_final_complete(page)
        if el is not None:
            break
        time.sleep(1)
    if el is None:
        _save_diag(page, "no_final_complete_button")
        raise RuntimeError("'전자 세관 인보이스 전송' 확인 모달의 '완료'를 못 찾음")
    log("[DHL] === 최종 '완료' 클릭 - 실제 운송장을 생성합니다 ===")
    el.evaluate("e => e.click()")
    deadline = time.time() + timeout
    while time.time() < deadline:
        if _is_created_page(page.url):
            _save_diag(page, "after_final_complete")
            log(f"[DHL] 운송장 생성 완료: {page.url}")
            return
        time.sleep(1)
    _save_diag(page, "final_complete_no_redirect")
    raise RuntimeError("'완료' 클릭 후 운송장 생성 화면으로 못 감 - 생성 여부를 DHL 화면에서 "
                       "직접 확인하세요(중복 생성 방지를 위해 자동 재시도하지 않습니다)")


# ==============================================================
# 완료 후속: 라벨 저장 + 용마 발송 + SharePoint/수출신고실적 AWB
# ==============================================================
def _close_print_tabs(page) -> None:
    for pg in list(page.context.pages):
        if pg.url.startswith(("edge://print", "chrome://print")):
            try:
                pg.close()
            except Exception:
                pass
    try:
        page.bring_to_front()
        page.keyboard.press("Escape")   # 페이지 위 인쇄 미리보기 대화상자 닫기
    except Exception:
        pass
    time.sleep(1)


def download_dhl_label(page, save_path: str) -> str:
    """인쇄 창 닫기 -> 완료 화면(#/complete?shipmentId=) '문서 다운로드' -> zip -> TransportLabel 저장.
    완료 화면으로 못 가면 '선택된 문서 출력'이 띄우는 라벨 PDF(iframe)를 그대로 받는다."""
    os.makedirs(os.path.dirname(save_path), exist_ok=True)
    _close_print_tabs(page)
    if "/complete?" not in page.url and "/print?" in page.url:
        page.goto(page.url.replace("/print?", "/complete?"), wait_until="domcontentloaded")
    link = page.get_by_text("문서 다운로드", exact=True).first
    try:
        link.wait_for(state="visible", timeout=60_000)
        with page.expect_download(timeout=90_000) as dl:
            link.click()
        zp = os.path.join(os.path.dirname(save_path), "_tmp_" + dl.value.suggested_filename)
        dl.value.save_as(zp)
        with zipfile.ZipFile(zp) as z:
            names = [n for n in z.namelist() if n.startswith("TransportLabel_")]
            if not names:
                raise RuntimeError(f"zip 안에 TransportLabel_*.pdf가 없음: {z.namelist()}")
            with z.open(names[0]) as src, open(save_path, "wb") as dst:
                dst.write(src.read())
        try:
            os.remove(zp)
        except Exception:
            pass
        log(f"[DHL] 라벨 PDF 저장 완료({names[0]}): {save_path}")
        return save_path
    except Exception as e:
        log(f"[경고] '문서 다운로드' 경로 실패({e}) - '선택된 문서 출력' 라벨 PDF로 재시도")
        _save_diag(page, "doc_download_fail")
    return _save_label_via_print_iframe(page, save_path)


def _save_label_via_print_iframe(page, save_path: str) -> str:
    find_src = ("() => { const f=[...document.querySelectorAll('iframe')]"
                ".find(e=>(e.src||'').includes('/document?docs=')); return f?f.src:null; }")
    src = page.evaluate(find_src)
    if not src:
        if "/complete?" in page.url:
            page.goto(page.url.replace("/complete?", "/print?"), wait_until="domcontentloaded")
            time.sleep(3)
        btn = _vis(page, "xpath=//button[contains(normalize-space(.),'선택된 문서 출력')]")
        if not btn.count():
            _save_diag(page, "no_print_selected_button")
            raise RuntimeError("'선택된 문서 출력' 버튼도 '문서 다운로드' 링크도 못 찾음")
        btn.first.evaluate("e => e.click()")
        deadline = time.time() + 20
        while time.time() < deadline and not src:
            time.sleep(1)
            src = page.evaluate(find_src)
        _close_print_tabs(page)
    if not src:
        _save_diag(page, "no_label_iframe")
        raise RuntimeError("'선택된 문서 출력' 후 라벨 PDF를 못 찾음")
    r = page.evaluate(
        "async (u) => { const r = await fetch(u, {credentials:'include'}); const b = await r.blob();"
        " return await new Promise(res => { const fr = new FileReader();"
        " fr.onload = () => res({status: r.status, data: fr.result}); fr.readAsDataURL(b); }); }", src)
    if not r or r.get("status") != 200:
        raise RuntimeError(f"라벨 PDF 받기 실패: {r and r.get('status')}")
    data = base64.b64decode(r["data"].split(",", 1)[1])
    if not data.startswith(b"%PDF"):
        raise RuntimeError("받은 라벨 파일이 PDF가 아님")
    with open(save_path, "wb") as f:
        f.write(data)
    log(f"[DHL] 라벨 PDF 저장 완료(선택된 문서 출력 경로): {save_path}")
    return save_path


def _extract_awb(page) -> str | None:
    m = re.search(r"운송장\s*번호\s*\n\s*(\d{8,14})", _body_text(page))
    return m.group(1) if m else None


_SP_FIELD_WRITE_JS = r"""async ([TO, VAL, site, listTitle, fieldTitle]) => {
  const L = "getbytitle('" + listTitle + "')";
  const H = {'Accept': 'application/json;odata=nometadata'};
  try {
    // fieldTitle 자리에 내부 필드명을 바로 받는다(Tracking 컬럼 내부명 = TrackingNumber, 2026-11-10 로그 확인)
    const F = fieldTitle;
    const q = site + '/_api/web/lists/' + L + "/items?$select=Id,TO_x0023_," + F +
              "&$filter=TO_x0023_%20eq%20" + TO;
    const items = ((await (await fetch(q, {headers: H})).json()).value || []);
    const writes = [];
    if (items.length) {
      const digest = (await (await fetch(site + '/_api/contextinfo', {method: 'POST', headers: H})).json()).FormDigestValue;
      for (const it of items) {
        if (String(it[F] || '') === String(VAL)) { writes.push({Id: it.Id, status: 'skip'}); continue; }
        const body = {}; body[F] = VAL;
        const res = await fetch(site + '/_api/web/lists/' + L + '/items(' + it.Id + ')', {
          method: 'POST',
          headers: {'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata',
                    'X-RequestDigest': digest, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*'},
          body: JSON.stringify(body)});
        writes.push({Id: it.Id, status: res.status});
      }
    }
    const after = ((await (await fetch(q, {headers: H})).json()).value || []).map(x => ({Id: x.Id, V: x[F]}));
    return JSON.stringify({field: F, writes: writes, after: after});
  } catch (e) { return 'ERR: ' + (e && e.message ? e.message : e); }
}"""


def write_tracking_to_sharepoint(page, to_number: str, awb: str) -> None:
    _write_sp_field(page, to_number, awb, "TrackingNumber", "Tracking")


def write_status_to_sharepoint(page, to_number: str, status: str = "Shipped") -> None:
    """2026-11-10 사용자 지시: 용마에 픽업요청(라벨) 보낸 뒤 APAC Stock Movements Status를
    Shipped로 - FedEx(update_tracking_number)와 같은 규칙. Tracking 기입 성공 뒤에만 부른다."""
    _write_sp_field(page, to_number, status, "Status", "Status")


def _write_sp_field(page, to_number: str, value: str, field: str, label: str) -> None:
    import json as _json
    awb = value
    sp = page.context.new_page()
    try:
        sp.goto(SHAREPOINT_STOCK_MOVEMENTS_URL, wait_until="domcontentloaded")
        time.sleep(5)
        raw = None
        for attempt in range(3):
            raw = sp.evaluate(_SP_FIELD_WRITE_JS, [str(to_number), str(awb), SHAREPOINT_SITE_PATH,
                                                   SHAREPOINT_LIST_TITLE, field])
            if isinstance(raw, str) and raw.startswith("ERR: ") and attempt < 2:
                log(f"[SharePoint] {label} 기입 응답 이상({raw[5:]}) - 새로 로드 후 재시도")
                sp.reload(wait_until="domcontentloaded")
                time.sleep(6)
                continue
            break
        if isinstance(raw, str) and raw.startswith("ERR: "):
            raise RuntimeError(f"SharePoint {label} 기입 실패: {raw[5:]}")
        data = _json.loads(raw)
        after = data.get("after", [])
        log(f"[SharePoint] TO {to_number} 항목 {len(after)}개, 필드={data.get('field')}, "
            f"기입 결과: {data.get('writes')}")
        if not after:
            raise RuntimeError(f"SharePoint에서 TO {to_number} 항목을 못 찾음")
        ok = [x for x in after if str(x.get("V") or "") == str(awb)]
        if len(ok) < len(after):
            raise RuntimeError(f"SharePoint TO {to_number}: {len(after)}개 중 {len(ok)}개만 {label}={awb}")
        log(f"[SharePoint] TO {to_number} {len(ok)}/{len(after)}행 {label}={awb} 기입 확인")
    finally:
        try:
            sp.close()
        except Exception:
            pass


def finalize_after_creation(page, to_number: str | None, delivery_number: str | None = None) -> dict:
    if not _is_created_page(page.url):
        raise RuntimeError("현재 화면이 운송장 생성 화면(#/print 또는 #/complete ?shipmentId=)이 아님")
    awb = _extract_awb(page)
    label_tag = delivery_number or to_number or "label"
    save_path = os.path.join(DHL_LABEL_FOLDER, f"KRP-JPP {label_tag}-DHL-발송-라벨.pdf")
    download_dhl_label(page, save_path)
    awb = awb or _extract_awb(page)

    awb_pdf = None
    try:
        import pdfplumber
        with pdfplumber.open(save_path) as pdf:
            txt = "\n".join((p.extract_text() or "") for p in pdf.pages)
        lm = re.search(r"WAYBILL\s+([\d ]{8,14})", txt)
        if lm:
            awb_pdf = re.sub(r"\D", "", lm.group(1)) or None
    except Exception as e:
        log(f"  [정보] 라벨 PDF에서 AWB 읽기 실패({e})")
    if awb and awb_pdf and awb != awb_pdf:
        log(f"[경고] 화면 AWB({awb})와 라벨 PDF AWB({awb_pdf})가 다름 - 라벨 PDF 값을 신뢰")
        awb = awb_pdf
    awb = awb or awb_pdf
    log(f"[DHL] AWB 확인: {awb}" if awb else "[경고] AWB를 못 읽음 - 화면/파일을 직접 확인 필요")

    if to_number:
        if awb:
            try:
                update_export_declaration_bl(to_number, awb)
            except Exception as e:
                log(f"[경고] 수출신고실적 B/L번호 기입 실패: TO {to_number} -> {awb} ({e})")
                send_alert(f"[DHL] {to_number} 수출신고실적 B/L번호 기입 실패 - 수동 기입 필요",
                           f"AWB {awb}를 수출신고실적 B/L번호 칸에 직접 넣어주세요.\n사유: {e}")
        send_label_to_yongma_draft(to_number, save_path, send=True)
        if awb:
            write_tracking_to_sharepoint(page, to_number, awb)
            write_status_to_sharepoint(page, to_number)
            log(f"[DHL] SharePoint APAC Stock Movements 기입 완료: TO {to_number} -> {awb}, Status=Shipped")
    else:
        log("[정보] to_number가 없어 용마 발송/SharePoint 기입은 건너뜀(라벨만 저장)")
    return {"awb": awb, "label_path": save_path}


# ==============================================================
# 파이프라인 + CLI
# ==============================================================
def arrange_dhl_shipment(*, to_number: str | None = None, ci_pdf_path=None,
                          packages: list[dict] | None = None,
                          stop_at: str | None = None,
                          confirm: bool = False) -> dict | None:
    """Selenium판과 같은 인터페이스. confirm=False면 '동의 후 계속'까지만 누르고 멈춘다
    (확인 모달의 '완료'가 뜬 것까지 확인 - 실제 운송장은 안 만든다)."""
    if ci_pdf_path is None:
        ci_paths: list[str] = []
    elif isinstance(ci_pdf_path, str):
        ci_paths = [ci_pdf_path]
    else:
        ci_paths = list(ci_pdf_path)
    packages = packages or []
    total_weight_kg = sum((p.get("weight") or 0) for p in packages) or None

    page = get_dhl_page()
    ok = False
    try:
        open_and_login(page)
        if stop_at == "login":
            _save_diag(page, "stop_login"); return None
        select_recipient_from_address_book(page)
        if stop_at == "address":
            _save_diag(page, "stop_address"); return None
        confirm_addresses_and_continue(page)
        if stop_at == "confirm":
            _save_diag(page, "stop_confirm"); return None

        if not ci_paths:
            hits = sorted(glob.glob(os.path.join(CI_FOLDER_PATH, "KRP-JPP *.pdf")), key=os.path.getmtime)
            if hits:
                ci_paths = [hits[-1]]
                log(f"[정보] --ci 미지정 - CI 폴더 최신 파일 사용: {os.path.basename(ci_paths[0])}")
        if not ci_paths:
            raise FileNotFoundError("CI PDF가 없음 - --ci로 경로를 지정하세요")
        ci_rows = parse_ci_pdf_items(ci_paths)
        decl_warnings = crosscheck_export_declaration(to_number, ci_rows) if to_number else []

        select_commercial_purpose(page)
        fill_items(page, ci_rows, total_weight_kg)
        if stop_at == "items":
            _save_diag(page, "stop_items"); return None
        use_own_invoice_and_package(page, packages)
        if stop_at == "package":
            _save_diag(page, "stop_package"); return None
        fill_customer_number_and_incoterm(page)
        if stop_at == "billing":
            _save_diag(page, "stop_billing"); return None
        select_ship_date_and_service(page)
        if stop_at == "service":
            _save_diag(page, "stop_service"); return None
        attach_customs_document(page, ci_paths)
        if stop_at == "customs":
            _save_diag(page, "stop_customs"); return None
        reserve_pickup(page)
        if stop_at == "pickup":
            _save_diag(page, "stop_pickup"); return None
        skip_return_waybill(page)
        if stop_at == "return":
            _save_diag(page, "stop_return"); return None
        agree_and_continue(page)

        if not confirm:
            # 시험/수동 모드: 확인 모달의 '완료'가 보이는지까지만 확인하고 멈춘다
            deadline = time.time() + 30
            found = None
            while time.time() < deadline and found is None:
                found = _find_final_complete(page)
                if found is None:
                    time.sleep(1)
            log(f"[DHL] (확정 안 함) 확인 모달 '완료' {'발견' if found is not None else '못 찾음'} - 여기서 정지")
            if stop_at != "test":
                send_alert(
                    f"[DHL] {to_number or ''} 수출 arrange 사전입력 완료 - 화면 확인 후 최종 생성해주세요",
                    "브라우저의 DHL 확인 모달에서 '완료'를 누르면 운송장이 생성됩니다.\n"
                    + (("\n[확인 필요] 수출신고실적이 CI와 다릅니다:\n  - " + "\n  - ".join(decl_warnings))
                       if decl_warnings else ""))
            ok = True
            return {"final_complete_found": found is not None}

        _click_final_complete(page)
        delivery_number = None
        m = re.search(r"(\d{5,8})", os.path.basename(ci_paths[0]))
        if m:
            delivery_number = m.group(1)
        result = finalize_after_creation(page, to_number, delivery_number)
        if decl_warnings:
            send_alert(f"[DHL] {to_number or ''} 확인 필요 - 수출신고실적이 CI와 다릅니다",
                       "발송물 생성은 완료됐습니다(DHL에는 CI 값을 넣었습니다):\n  - "
                       + "\n  - ".join(decl_warnings))
        ok = True
        return result
    except Exception:
        log("[정보] 실패로 종료 - 확인할 수 있게 DHL 탭은 닫지 않고 남겨둡니다")
        raise
    finally:
        if ok and confirm:
            try:
                page.close()
            except Exception:
                pass


def _find_created_page():
    for pg in _dhl_browser().contexts[0].pages:
        if _is_created_page(pg.url):
            return pg
    return None


def main():
    ap = argparse.ArgumentParser(description="DHL Express 수출 arrange 자동화(Playwright판)")
    ap.add_argument("mode", choices=["login", "ship", "finalize"])
    ap.add_argument("--to")
    ap.add_argument("--ci", action="append")
    ap.add_argument("--boxes")
    ap.add_argument("--delivery")
    ap.add_argument("--stop", choices=["login", "address", "confirm", "items", "package", "billing",
                                       "service", "customs", "pickup", "return", "test"])
    ap.add_argument("--confirm", action="store_true",
                    help="'완료'까지 눌러 실제 운송장 생성 + 라벨/용마/SharePoint (되돌릴 수 없음)")
    args = ap.parse_args()

    if args.mode == "login":
        arrange_dhl_shipment(stop_at="login")
        return
    if args.mode == "finalize":
        pg = _find_created_page()
        if pg is None:
            log("[에러] 운송장 생성 화면(#/print 또는 #/complete)이 열린 DHL 탭을 못 찾음")
            return
        delivery = args.delivery
        if not delivery and args.ci:
            m = re.search(r"(\d{5,8})", os.path.basename(args.ci[0]))
            delivery = m.group(1) if m else None
        log(f"[DHL] finalize 완료: {finalize_after_creation(pg, args.to, delivery)}")
        return

    lock = _acquire_singleton_lock()
    if lock is None:
        log("이미 다른 인스턴스가 실행 중 - 종료")
        return
    log("===== dhl_export_arrange(Playwright) 시작 =====")
    try:
        if args.boxes:
            import json
            packages = json.loads(args.boxes)
        else:
            packages = _resolve_packages(args.to)
        r = arrange_dhl_shipment(to_number=args.to, ci_pdf_path=args.ci, packages=packages,
                                 stop_at=args.stop, confirm=args.confirm)
        log(f"[DHL] 결과: {r}")
    except Exception as e:
        import traceback
        log(f"[에러] {e}\n{traceback.format_exc()}")
        if args.stop != "test":
            send_alert("[DHL] 수출 arrange 자동화 실행 에러", f"{e}\n\n{traceback.format_exc()}")
    finally:
        try:
            lock.close()
        except Exception:
            pass
    log("===== dhl_export_arrange(Playwright) 종료 =====")


if __name__ == "__main__":
    main()
