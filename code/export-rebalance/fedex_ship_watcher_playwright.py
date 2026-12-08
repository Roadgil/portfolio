# -*- coding: utf-8 -*-
"""
fedex_ship_watcher_playwright.py - FedEx 픽업 어레인지 자동화 (Playwright판, 2026-11-10)

fedex_ship_watcher.py(Selenium판)의 화면 조작 전체를 Playwright로 옮긴 것.
DHL Playwright판(dhl_export_arrange_playwright.py, 같은 날)과 같은 방식이다.

- 화면 순서/규칙(로그인 -> 지금 발송 -> 주소록 수취인 -> 자체포장재/제원 -> 발송날짜+서비스
  -> 물품 등록+상업송장 업로드 -> 픽업 예약 -> 청구서 -> 요약 보기 -> (confirm) 완료+라벨)과
  사이트 함정(섀도우 DOM 쿠키 배너, wrapper div 클릭 함정, 복원된 미완성 발송물의 옛 값,
  0kg 순중량 금지, HS 점 표기 자동완성, 업로드 슬롯 1개, 다른 탭의 숫자를 AWB로 오인 금지 등)은
  Selenium판 주석이 원본이다 - 여기서는 같은 로직을 Playwright로 옮겼다.
- 입력은 fill() 대신 실제 키 입력(클릭 -> Ctrl+A -> Backspace -> 한 글자씩)으로 넣고,
  들어간 값을 다시 읽어 확인한다(2026-11-10 오라클 Playwright판에서 fill()이 화면 프레임워크에
  반영되지 않은 교훈). Selenium판이 JS로 value를 꽂던 곳(세관 신고 금액/FEDEX 고객번호)도
  키 입력 + 값 확인으로 바꿨다.
- 라디오(서비스 카드/픽업 선택지)는 클릭 후 실제 checked인지 확인하고, 아니면 check(force=True).
- 라벨 다운로드는 Downloads 폴더 감시 대신 page.expect_download() + save_as.
- 화면과 무관한 부분(로그/알림/엑셀 담당자·고객번호 조회/CI 파싱/수출신고실적/용마 메일/
  오라클 Tracking)은 Selenium판 모듈 함수를 그대로 가져다 쓴다(중복 구현 금지).
- 같은 프로세스에 이미 Playwright가 떠 있으면(rebalance_watcher_playwright) 그 인스턴스를
  재사용한다 - 한 스레드에서 sync_playwright()를 두 번 시작하면 에러가 나기 때문.

실행:
  python fedex_ship_watcher_playwright.py ship CHP --to 7958521 --ci "<CI.pdf>" --stop summary
      [--boxes "[{'weight':0.19,'L':19,'W':17,'H':13}]"]  [--confirm]  [--no-pickup]
  --stop: login|shipnow|address|package|service|contents|pickup|billing|summary
  (summary = '요약 보기'까지 누르고 알림 없이 정지 - 시험용. --confirm이 없으면 절대 '완료'를 안 누른다)
"""

from __future__ import annotations

import os
import re
import sys
import json
import glob
import time
import argparse
from datetime import datetime

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

# 화면과 무관한 공용 부분은 fedex_common.py에서 가져온다(2026-12-01 옛 Selenium판에서 분리).
import fedex_common as _base  # noqa: E402
from fedex_common import (  # noqa: E402,F401  (rebalance_watcher가 fedex.xxx로 쓰는 것들 재노출)
    log, send_alert, exc_detail, _acquire_singleton_lock, _find_yongma_reply_body, parse_yongma_dims,
    lookup_ship_to_contact, lookup_fedex_account, normalize_country_code, parse_ci_pdf_items,
    crosscheck_export_declaration, _merge_pdfs, _item_description, _parse_kr_time, _kr_date_option,
    _next_business_day, send_label_to_yongma_draft, update_export_declaration_bl,
    _alert_fail_mark, _alert_fail_recovered, _parse_boxes_arg, _resolve_packages,
    FEDEX_TRACKING_URL, FEDEX_USER_ID, FEDEX_PASSWORD, CI_FOLDER_PATH, SERVICE_CUTOFF_HOUR,
    YONGMA_PICKUP_DEADLINE_HOUR, PICKUP_LATEST_MIN, PICKUP_AFTERNOON_EARLIEST_MIN,
    PICKUP_NEXTDAY_EARLIEST_MIN, ORIGIN_CODE_TO_FEDEX, RECIPIENT_FILL_TIMEOUT_SEC,
    PREFER_RESULT_KEYWORD, LOGIN_SETTLE_TIMEOUT_SEC, LABEL_FOLDER_PATH, SHAREPOINT_SITE_PATH,
    SHAREPOINT_LIST_TITLE, SHAREPOINT_STOCK_MOVEMENTS_URL, SHAREPOINT_SHIPPED_STATUS,
)

ICBL_DIR = (r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
            r"\10. 수입\인천관세법인 C.I 확인")
sys.path.insert(0, ICBL_DIR)
import icbl_ci_watcher_playwright as _icp  # noqa: E402

EDGE_OWNER = "fedex_ship_watcher"   # fedex_ship_watcher.py의 set_edge_owner 값(전용 Edge 포트 9336)

_OWN = {"pw": None, "browser": None}


# ==============================================================
# 브라우저 연결 / 공용 헬퍼
# ==============================================================
def _playwright():
    """같은 스레드에 이미 시작된 Playwright가 있으면 재사용(rebalance_watcher_playwright 안,
    또는 같은 프로세스에서 DHL Playwright판이 먼저 띄운 것), 없으면 이 모듈 전용으로 시작한다."""
    pw = getattr(_icp._PW_LOCAL, "pw", None)
    if pw is not None:
        return pw
    dhl = sys.modules.get("dhl_export_arrange_playwright")
    if dhl is not None and getattr(dhl, "_OWN", {}).get("pw") is not None:
        return dhl._OWN["pw"]
    if _OWN["pw"] is None:
        from playwright.sync_api import sync_playwright
        _OWN["pw"] = sync_playwright().start()
    return _OWN["pw"]


def _fedex_browser():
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


def get_fedex_page():
    """FedEx 전용 Edge(포트 9336)에 새 탭을 연다(오라클 홈으로 안 감 - Selenium판 get_fedex_driver와 동일)."""
    page = _fedex_browser().contexts[0].new_page()
    page.set_default_timeout(30_000)
    return page


def _vis(page, selector: str):
    return page.locator(selector).and_(page.locator("*:visible"))


def _save_diag(page, tag: str) -> str:
    path = os.path.join(ROOT, f"_diag_fedex_{tag}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    try:
        page.screenshot(path=path)
        log(f"  [진단] 화면 캡처: {os.path.basename(path)} (URL: {page.url})")
    except Exception as e:
        log(f"  [진단] 스크린샷 실패: {e}")
    return path


def _type(loc, value, delay: int = 25) -> None:
    """실제 키 입력으로 넣는다(클릭 -> 전체선택 -> 지우기 -> 한 글자씩). 클릭이 오버레이에
    가로채이면(Selenium판 FEDEX 고객번호 칸 실측) 강제 클릭으로 포커스만 준다."""
    try:
        loc.click(timeout=5_000)
    except Exception:
        loc.click(force=True, timeout=5_000)
    loc.press("Control+a")
    loc.press("Backspace")
    if value is not None and str(value) != "":
        loc.press_sequentially(str(value), delay=delay)


def _value(loc) -> str:
    try:
        return (loc.input_value() or "").strip()
    except Exception:
        return ""


def _url(page) -> str:
    """현재 주소. Playwright sync API는 time.sleep 중엔 이벤트를 처리하지 않아 page.url이 옛 값으로
    남는다(2026-11-10 실측: shippingplus로 이미 넘어갔는데 60초 내내 tracking.html로 읽힘) -
    브라우저에 직접 물어본다."""
    try:
        return page.evaluate("() => location.href") or page.url or ""
    except Exception:
        return page.url or ""


def _body_text(page) -> str:
    try:
        return page.inner_text("body")
    except Exception:
        return ""


def _by_label_for(page, label_text: str, which: str = "last"):
    """'<label for=ID>라벨</label>' -> 그 ID의 입력 요소 Locator. (Selenium판 _fill_by_label 등과 같은 방식)
    which: 'last'|'first'. 못 찾으면 None."""
    lbls = page.locator(f"xpath=//label[contains(normalize-space(.),'{label_text}')]")
    n = lbls.count()
    if not n:
        return None
    lbl = lbls.nth(n - 1) if which == "last" else lbls.first
    fid = lbl.get_attribute("for")
    if not fid:
        return None
    return page.locator(f"[id='{fid}']").first


def _select_text(sel_loc) -> str:
    return (sel_loc.evaluate(
        "e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text : ''") or "").strip()


def _option_texts(sel_loc) -> list[str]:
    return [t.strip() for t in sel_loc.evaluate("e => [...e.options].map(o => o.text)")]


def _select_by_text(sel_loc, text: str) -> None:
    """보이는 텍스트로 옵션 선택(옵션 텍스트 앞뒤 공백 차이를 흡수) + 선택 확인."""
    opts = sel_loc.evaluate("e => [...e.options].map(o => o.text)")
    hit = next((o for o in opts if o.strip() == text.strip()), None)
    if hit is None:
        raise RuntimeError(f"select에 '{text}' 옵션이 없음(옵션={[o.strip() for o in opts][:15]})")
    sel_loc.select_option(label=hit)
    time.sleep(0.3)
    if _select_text(sel_loc) != text.strip():
        raise RuntimeError(f"select '{text}' 선택이 반영 안 됨(현재 {_select_text(sel_loc)!r})")


# 보이는 요소 중 텍스트가 맞는 클릭 대상 고르기 - Selenium판 _click_first_visible과 같은 규칙:
# 1) 텍스트가 정확히 같은 요소, 2) 없으면 contains 후보 중 **텍스트가 가장 짧은 것**(가장 안쪽).
# FedEx는 내비게이션 전체를 감싼 컨테이너 div 텍스트에도 '등록/로그인'이 들어 있어 바깥
# 컨테이너를 누르는 함정이 있었다(2026-08-24 실측).
_PICK_JS = r"""(texts) => {
  const vis = e => !!(e.offsetParent || e.getClientRects().length) &&
                   getComputedStyle(e).visibility !== 'hidden';
  const cands = [...document.querySelectorAll(
      'a,button,span,div,[role=button],[role=link],[role=menuitem]')]
      .filter(e => vis(e) && !e.disabled);
  for (const mode of ['exact', 'contains']) {
    let best = null, bl = 0;
    for (const e of cands) {
      const t = (e.innerText || '').trim().replace(/\s+/g, ' ');
      if (!t) continue;
      const ok = mode === 'exact' ? texts.includes(t) : texts.some(x => t.includes(x));
      if (!ok) continue;
      if (!best || t.length < bl) { best = e; bl = t.length; }
    }
    if (best) return best;
  }
  return null;
}"""


def _click_first_visible(page, texts, timeout: float = 8.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        el = page.evaluate_handle(_PICK_JS, list(texts)).as_element()
        if el is not None:
            txt = (el.inner_text() or "").strip()
            try:
                el.click(timeout=5_000)
            except Exception:
                el.evaluate("e => e.click()")   # React SPA라 일반 클릭이 씹힐 때 JS 폴백
            log(f"[FedEx] 클릭: '{txt[:40]}' (후보 텍스트={list(texts)})")
            time.sleep(2)
            return el
        time.sleep(0.5)
    _save_diag(page, "click_" + re.sub(r"\W+", "_", texts[0])[:20])
    raise RuntimeError(f"FedEx 화면에서 클릭 대상을 못 찾음: {texts}")


# 2026-08-24 실측: FedEx 쿠키 배너는 Usercentrics CMP(<aside id="usercentrics-cmp-ui">)의
# **섀도우 DOM** 안에 있고, 이 aside가 페이지 전체 클릭을 가로챈다 - 섀도우 루트 안 버튼을
# 직접 누른다('수락'이 없으면 '거부'로라도 닫는다 - 목적은 오버레이 제거).
_JS_DISMISS_COOKIE_BANNER = r"""() => {
  var host = document.querySelector('#usercentrics-cmp-ui');
  if (!host) return 'no-banner';
  if (host.shadowRoot) {
    var btns = host.shadowRoot.querySelectorAll('button');
    var accept = null, deny = null;
    for (var i = 0; i < btns.length; i++) {
      var sig = ((btns[i].textContent || '') + ' ' + (btns[i].id || '') + ' ' + (btns[i].className || ''));
      if (/수락|accept/i.test(sig)) accept = accept || btns[i];
      if (/거부|deny/i.test(sig)) deny = deny || btns[i];
    }
    var b = accept || deny;
    if (b) { b.click(); return 'clicked:' + (b.id || (b.textContent || '').trim()); }
    return 'no-button-in-shadow';
  }
  return 'no-shadow';
}"""


def _dismiss_cookie_banner(page) -> None:
    try:
        result = str(page.evaluate(_JS_DISMISS_COOKIE_BANNER) or "")
    except Exception as e:
        log(f"  [정보] 쿠키 배너 처리 중 오류({exc_detail(e)}) - 계속 진행")
        return
    if result.startswith("clicked"):
        log(f"[FedEx] 쿠키 배너 닫음({result})")
        time.sleep(1.5)
    elif result == "no-banner":
        log("  [정보] 쿠키 배너가 없음 - 건너뜀")
    else:
        log(f"  [경고] 쿠키 배너 닫기 결과: {result} - 이후 클릭이 가로채질 수 있음")
        _save_diag(page, "cookie_banner")


# ==============================================================
# 1~3단계) 로그인
# ==============================================================
def _header_account_name(page) -> str:
    try:
        h = page.locator("#fxg-dropdown-signIn")
        if h.count():
            return (h.first.inner_text(timeout=2_000) or "").strip()
    except Exception:
        pass
    return ""


def _click_dropdown_login(page) -> None:
    """등록/로그인 드롭다운의 '로그인' 항목 - span일 수 있어 a/button 조상이 있으면 그걸 누른다."""
    cands = _vis(page, "xpath=//*[normalize-space(.)='로그인']")
    if not cands.count():
        _save_diag(page, "dropdown_login")
        raise RuntimeError("드롭다운에서 '로그인' 항목을 못 찾음")
    el = cands.first
    anc = el.locator("xpath=./ancestor::a[1] | ./ancestor::button[1]")
    target = el
    try:
        if anc.count() and anc.first.is_visible():
            target = anc.first
    except Exception:
        pass
    # 링크면 실제 주소로 직접 이동하는 쪽이 확실하다(DHL Playwright판 교훈: 클릭이 이동을 안 함)
    href = ""
    try:
        href = target.get_attribute("href") or ""
    except Exception:
        pass
    try:
        target.click(timeout=5_000)
    except Exception:
        target.evaluate("e => e.click()")
    log("[FedEx] 드롭다운 '로그인' 클릭")
    _click_dropdown_login.last_href = href


_click_dropdown_login.last_href = ""


def _find_login_page(page, timeout: float = 15.0):
    """로그인 화면이 열린 탭을 찾는다(같은 탭이 아닐 수 있음). fedex.com 탭만 대상 -
    2026-08-25 실측: 남아 있던 오라클 로그인 탭에 FedEx 계정을 넣으려던 사고."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        for pg in [page] + [p for p in page.context.pages if p is not page]:
            try:
                url = _url(pg).lower()
                if "fedex.com" not in url:
                    continue
                if "login" in url or _vis(pg, "input[type='password']").count():
                    log(f"[FedEx] 로그인 화면 진입 확인: {pg.url[:80]}")
                    return pg
            except Exception:
                continue
        time.sleep(1)
    return None


def open_and_login(page):
    """1~3단계: tracking.html -> 등록/로그인 -> 로그인 -> ID/PW -> 로그인. 실제로 쓰게 된 탭을 돌려준다."""
    log("[FedEx] tracking.html 접속")
    page.goto(FEDEX_TRACKING_URL, wait_until="domcontentloaded", timeout=60_000)
    time.sleep(3)   # SPA 초기 렌더 여유
    _dismiss_cookie_banner(page)

    # 세션이 남아 있으면 헤더에 계정명이 떠 있다 - 그때 로그인 플로우를 타면 오히려 실패한다.
    txt = _header_account_name(page)
    if txt and "등록/로그인" not in txt:
        log(f"[FedEx] 이미 로그인된 세션(계정명: {txt!r}) - 로그인 단계 건너뜀")
        return page

    _click_first_visible(page, ["등록/로그인", "로그인/등록", "Sign In or Register", "Register or Log In"])
    time.sleep(1.5)
    # 2026-11-12 TO 8001654: 3초 시점엔 헤더가 '등록/로그인'이었다가 직후 계정명('Miae')으로
    # 바뀌어, 클릭이 계정 메뉴를 열고 '로그인' 항목이 없어 실패했다. 메뉴를 연 뒤 다시 본다.
    txt = _header_account_name(page)
    logged_in = bool(txt) and "등록/로그인" not in txt and "로그인/등록" not in txt
    if not logged_in:
        try:
            logged_in = (_vis(page, "xpath=//*[normalize-space(.)='로그아웃' or normalize-space(.)='Log Out']").count() > 0
                         and not _vis(page, "xpath=//*[normalize-space(.)='로그인']").count())
        except Exception:
            logged_in = False
    if logged_in:
        log(f"[FedEx] 이미 로그인된 세션(계정명: {txt!r}, 헤더 늦게 표시) - 로그인 단계 건너뜀")
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        return page
    _click_dropdown_login(page)
    lp = _find_login_page(page, timeout=15)
    if lp is None and _click_dropdown_login.last_href.startswith("http"):
        log("  [정보] 클릭으로 로그인 화면이 안 열림 - 링크 주소로 직접 이동")
        page.goto(_click_dropdown_login.last_href, wait_until="domcontentloaded", timeout=60_000)
        lp = _find_login_page(page, timeout=15)
    if lp is None:
        log("  [정보] 로그인 화면이 아직 안 열림 - '로그인'을 한 번 더 클릭해 재시도")
        _click_first_visible(page, ["로그인", "Log In", "Login"])
        lp = _find_login_page(page, timeout=10)
        if lp is None:
            _save_diag(page, "no_login_page")
            raise RuntimeError("로그인 화면(페이지/위젯)이 열리지 않음")
    page = lp
    page.bring_to_front()
    try:
        page.locator("input[type='password']").first.wait_for(state="visible", timeout=15_000)
    except Exception:
        pass
    _dismiss_cookie_banner(page)

    def _fill(selector_variants, label_texts, value, kind):
        for sel in selector_variants:
            loc = _vis(page, sel)
            if loc.count():
                _type(loc.first, value, delay=20)
                if _value(loc.first) == value:
                    log(f"[FedEx] {kind} 입력 완료 (셀렉터: {sel}, 길이 {len(value)})")
                    return
        for lt in label_texts:
            loc = page.locator(f"xpath=//label[contains(normalize-space(.),'{lt}')]/following::input[1]")
            if loc.count() and loc.first.is_visible():
                _type(loc.first, value, delay=20)
                if _value(loc.first) == value:
                    log(f"[FedEx] {kind} 입력 완료 (라벨: {lt}, 길이 {len(value)})")
                    return
        _save_diag(page, f"input_{kind}")
        raise RuntimeError(f"FedEx 로그인 {kind} 입력칸을 못 찾음(또는 값이 안 들어감)")

    _fill(["input[name*='user' i]", "input[id*='userId' i]", "input[placeholder*='ID']"],
          ["사용자 ID", "User ID", "이메일"], FEDEX_USER_ID, "ID")
    _fill(["input[type='password']"], ["비밀번호", "Password"], FEDEX_PASSWORD, "PW")

    btns = _vis(page, "xpath=//button[normalize-space(.)='로그인' or normalize-space(.)='Log In' "
                      "or normalize-space(.)='Login']")
    if btns.count():
        try:
            btns.first.click(timeout=5_000)
        except Exception:
            btns.first.evaluate("e => e.click()")
        log("[FedEx] 로그인 버튼 클릭")
    else:
        _click_first_visible(page, ["로그인", "Log In", "Login"])

    # 성공 판정(2026-08-24 실측): secure-login을 벗어나고 (a) 헤더 계정명 또는 (b) shippingplus 리다이렉트
    # 2026-11-10 Playwright판 첫 시험: 로그인 뒤 tracking.html로 돌아와 헤더가 'Miae'로 바뀌기까지
    # 20초(Selenium판 한도)를 넘겼다(캡처엔 로그인 완료 상태) - 한도를 넉넉히 늘린다.
    deadline = time.time() + max(LOGIN_SETTLE_TIMEOUT_SEC, 60)
    while time.time() < deadline:
        url = _url(page).lower()
        if url and "secure-login" not in url:
            txt = _header_account_name(page)
            if txt and "등록/로그인" not in txt:
                log(f"[FedEx] 로그인 완료 확인(헤더 계정명: {txt!r})")
                return page
            if "shippingplus" in url:
                log("[FedEx] 로그인 완료 확인(발송 화면으로 리다이렉트)")
                return page
            body = _body_text(page)
            if any(sig in body for sig in ("로그아웃", "Log Out", "Sign Out")):
                log("[FedEx] 로그인 완료로 판단(로그아웃 신호 확인 - 폴백 판정)")
                return page
        time.sleep(1)
    _save_diag(page, "after_login")
    raise RuntimeError("FedEx 로그인 후 상태를 확인 못 함(로그인 실패 또는 신호 미발견)")


# ==============================================================
# 4단계) 발송 -> 지금 발송
# ==============================================================
def goto_ship_now(page) -> None:
    ship_menu = None
    for t in ("발송", "Ship"):
        els = _vis(page, f"xpath=//*[normalize-space(text())='{t}']")
        if els.count():
            ship_menu = els.first
            break
    if ship_menu is None:
        _save_diag(page, "ship_menu")
        raise RuntimeError("FedEx 상단에서 '발송' 메뉴를 못 찾음")
    try:
        ship_menu.click(timeout=5_000)
    except Exception:
        ship_menu.evaluate("e => e.click()")
    time.sleep(1.5)
    try:
        ship_menu.hover(timeout=3_000)   # hover형 메뉴 대비(이미 열렸으면 무해)
    except Exception:
        pass

    _click_first_visible(page, ["지금 발송", "Ship Now"])
    deadline = time.time() + 60   # shippingplus 전환은 수십 초 걸릴 수 있다(2026-08-25 실측)
    while time.time() < deadline:
        if "shippingplus" in _url(page).lower():
            break
        time.sleep(2)
    else:
        el = _vis(page, "xpath=//a[normalize-space(.)='지금 발송' or normalize-space(.)='Ship Now']")
        href = el.first.get_attribute("href") if el.count() else None
        if href:
            log("  [정보] '지금 발송' 클릭으로 이동 안 함 - 링크 주소로 직접 이동")
            page.goto(href if href.startswith("http") else "https://www.fedex.com" + href,
                      wait_until="domcontentloaded", timeout=60_000)
        if "shippingplus" not in _url(page).lower():
            _save_diag(page, "ship_page_timeout")
            raise RuntimeError("지금 발송 후 발송 화면(shippingplus)으로 이동하지 않음")
    log(f"[FedEx] 발송 화면 진입: {page.url[:80]}")
    time.sleep(3)


def _close_cookie_notice(page) -> None:
    """하단 "This FedEx website uses cookies..." 공지(텍스트 없는 X 버튼, y>900)를 닫는다.
    2026-08-25 실측: 이 공지가 '다음' 클릭을 가로챘다. 못 찾아도 무해."""
    try:
        r = page.evaluate(r"""() => {
          for (const b of document.querySelectorAll('button')) {
            if ((b.innerText || '').trim()) continue;
            if (!(b.offsetParent || b.getClientRects().length)) continue;
            const r = b.getBoundingClientRect();
            if (r.top + window.scrollY > 900 && r.width > 0) { b.click(); return true; }
          }
          return false;
        }""")
        if r:
            log("[FedEx] 하단 쿠키 공지 닫기 시도")
            time.sleep(1)
    except Exception:
        pass


def _close_info_modal(page) -> None:
    """'주소 확인이란?' 같은 정보 모달(닫기 버튼)을 닫는다. 없으면 조용히 넘어간다."""
    try:
        r = page.evaluate(r"""() => {
          for (const b of document.querySelectorAll('button')) {
            const t = (b.innerText || '').trim();
            if (t !== '닫기' && t !== 'Close') continue;
            if (!(b.offsetParent || b.getClientRects().length)) continue;
            const r = b.getBoundingClientRect();
            if ((r.width > 300 && r.height > 200) || b.closest('dialog') != null) { b.click(); return true; }
          }
          return false;
        }""")
        if r:
            log("[FedEx] 정보 모달 닫기")
            time.sleep(2)
    except Exception:
        pass


def _click_next(page) -> None:
    _close_cookie_notice(page)
    btns = _vis(page, "xpath=//button[normalize-space(.)='다음' or normalize-space(.)='Next']")
    if not btns.count():
        _save_diag(page, "next_button")
        raise RuntimeError("다음 버튼을 못 찾음")
    try:
        btns.first.click(timeout=5_000)
    except Exception:
        btns.first.evaluate("e => e.click()")
    log("[FedEx] 다음 클릭")
    time.sleep(6)
    _close_info_modal(page)


# ==============================================================
# 5단계) 주소록에서 수취인
# ==============================================================
def select_recipient_from_address_book(page, country_code: str) -> dict:
    """2026-08-25 실측 셀렉터(Selenium판 docstring 참고): 수취인 검색창
    [data-test-id='receiver-address-search-input'] input -> button[aria-label='저장된 연락처']
    -> dialog[data-test-id='dialog-slide'] 안 검색 -> 행의 '추가'. 동명이인이면 'New' 우선.

    2026-11-11: RMA(FA LAB/Refurb)는 주소록에서 Robert Lazaros(US 시트)를 골라 주소는
    그대로 쓰고, 연락처 이름/이메일만 Laurence Parker로 덮어쓴다(_override_rma_recipient)."""
    is_rma = normalize_country_code(country_code) == "FA LAB"
    contact = lookup_ship_to_contact(_base.RMA_ADDRESS_BOOK_COUNTRY if is_rma else country_code)
    search_name = contact["search_name"]

    box = _vis(page, "[data-test-id='receiver-address-search-input'] input")
    try:
        box.first.wait_for(state="visible", timeout=60_000)
    except Exception:
        _save_diag(page, "addr_searchbox")
        raise RuntimeError("수취인 주소록 검색창을 못 찾음")
    _type(box.first, search_name)
    log(f"[FedEx] 주소록 검색어 입력: {search_name!r}")
    time.sleep(1.5)

    _close_cookie_notice(page)
    ab = _vis(page, "button[aria-label='저장된 연락처']")
    if not ab.count():
        _save_diag(page, "saved_contacts_btn")
        raise RuntimeError("'저장된 연락처' 버튼(돋보기 옆)을 못 찾음")
    dlg = _vis(page, "dialog[data-test-id='dialog-slide']")
    for attempt in range(2):
        try:
            ab.first.click(timeout=5_000)
        except Exception:
            ab.first.evaluate("e => e.click()")
        try:
            dlg.first.wait_for(state="visible", timeout=15_000)
            break
        except Exception:
            log(f"  [정보] 다이얼로그 미개함(시도 {attempt + 1}/2) - 재클릭")
    if not dlg.count():
        _save_diag(page, "contacts_dialog")
        raise RuntimeError("저장된 연락처 다이얼로그가 열리지 않음")
    log("[FedEx] 저장된 연락처 다이얼로그 열기")
    time.sleep(2)
    d = dlg.first

    sbox = d.locator("input[type='text'], input[type='search']").and_(page.locator("*:visible"))
    if not sbox.count():
        _save_diag(page, "dialog_searchbox")
        raise RuntimeError("다이얼로그 안 검색창을 못 찾음")
    _type(sbox.first, search_name)
    time.sleep(3)

    # 결과 행: '추가' 버튼에서 조상으로 올라가며 검색어 첫 단어가 들어간 첫 조상을 행으로 삼는다
    # (ancestor::div[1]은 버튼의 좁은 래퍼라 이름이 없다 - 2026-08-25 실측).
    token = (search_name.split() or [""])[0]
    rows = d.evaluate(r"""(dlg, token) => {
      const out = [];
      const btns = [...dlg.querySelectorAll('button')].filter(b =>
          (b.innerText || '').trim() === '추가' && (b.offsetParent || b.getClientRects().length));
      btns.forEach((b, i) => {
        let node = b;
        for (let k = 0; k < 6 && node.parentElement; k++) {
          node = node.parentElement;
          const t = (node.innerText || '').trim();
          if (t.toLowerCase().includes(token.toLowerCase())) {
            if (!out.some(r => r.text === t)) out.push({text: t, idx: i});
            break;
          }
        }
      });
      return out;
    }""", token)
    if not rows:
        _save_diag(page, "dialog_results")
        raise RuntimeError(f"주소록에서 '{search_name}' 결과를 못 찾음")
    chosen = rows[0]
    if len(rows) > 1:
        pref = [r for r in rows if PREFER_RESULT_KEYWORD in r["text"]]
        if pref:
            chosen = pref[0]
        log(f"[FedEx] 검색 결과 {len(rows)}개 - 선택: {chosen['text'][:50]!r} "
            f"({'New' in chosen['text']} New 우선 적용)")
    else:
        log(f"[FedEx] 검색 결과 1개: {chosen['text'][:50]!r}")
    d.evaluate(r"""(dlg, i) => {
      const btns = [...dlg.querySelectorAll('button')].filter(b =>
          (b.innerText || '').trim() === '추가' && (b.offsetParent || b.getClientRects().length));
      btns[i].click();
    }""", chosen["idx"])
    log("[FedEx] 연락처 '추가' 클릭")
    time.sleep(4)

    # 폼에는 주소록 실명(검색어와 다를 수 있음)이 들어가므로 '값이 들어왔는지'로 판정, 느린 회차 대비 폴링.
    filled = None
    deadline = time.time() + RECIPIENT_FILL_TIMEOUT_SEC
    while time.time() < deadline and not filled:
        filled = page.evaluate(r"""() => {
          for (const i of document.querySelectorAll("input[id^='fedex-input-text-field']")) {
            if ((i.value || '').trim()) return i.value.trim();
          }
          return null;
        }""")
        if not filled:
            time.sleep(2)
    if not filled:
        _save_diag(page, "recipient_not_filled")
        raise RuntimeError(f"연락처 추가 후 수취인 폼이 {RECIPIENT_FILL_TIMEOUT_SEC}초 안에 "
                           f"채워지지 않음({search_name!r})")
    log(f"[FedEx] 수취인 폼 채워짐 확인: {filled[:40]!r}")
    if is_rma:
        _override_rma_recipient(page)
        contact = dict(contact, name=_base.RMA_RECIPIENT_CONTACT_NAME,
                       email=_base.RMA_RECIPIENT_EMAIL)
    else:
        _fill_recipient_email_if_empty(
            page, contact.get("email") or RECIPIENT_EMAIL_FALLBACK.get(
                normalize_country_code(country_code)))
    _click_next(page)
    return contact


# 2026-11-24 (TO 8029541): FedEx 수취인 화면에서 이메일이 필수가 됐다("이메일을(를) 입력해야
# 합니다") - 주소록 연락처(Robert Lazaros 등)에 이메일이 없으면 '다음'이 막혀 다음 단계
# (포장 유형)를 못 찾고 실패했다. 템플릿 시트에 이메일 줄이 없는 목적지의 예비값.
RECIPIENT_EMAIL_FALLBACK = {
    "GBP": "lewisg@candelamedical.com",   # 시트는 사용자 지정 형식(이메일 줄 없음) 유지
}


def _fill_recipient_email_if_empty(page, email: str | None) -> None:
    """수취인 이메일 칸이 비어 있을 때만 채운다(주소록 값이 있으면 그대로 둔다)."""
    fid = page.evaluate(_RECIPIENT_FIELD_ID_JS, ["이메일", "Email", "E-mail"])
    if not fid:
        log("  [정보] 수취인 이메일 칸을 못 찾음 - 건너뜀")
        return
    el = page.locator(f"[id='{fid}']").first
    if _value(el).strip():
        return
    if not email:
        _save_diag(page, "recipient_email_missing")
        raise RuntimeError("FedEx 수취인 이메일이 필수인데 주소록/템플릿 어디에도 이메일이 없음")
    try:
        el.scroll_into_view_if_needed(timeout=5_000)
    except Exception:
        pass
    for _ in (1, 2):
        _type(el, email)
        time.sleep(0.5)
        if _value(el) == email:
            break
    if _value(el) != email:
        _save_diag(page, "recipient_email_mismatch")
        raise RuntimeError(f"수취인 이메일이 {email!r}로 안 들어감(실제 {_value(el)!r})")
    log(f"[FedEx] 수취인 이메일(주소록에 없음) 기입: {email}")


# 수취인 섹션 안에서 라벨 -> 입력칸 id. 발송인 섹션에도 같은 라벨('연락처 이름'/'이메일')이
# 있으므로, 수취인 주소록 검색창에서 조상으로 올라가며 그 라벨을 가진 **가장 가까운**
# 조상(=수취인 섹션)으로 범위를 좁힌다.
_RECIPIENT_FIELD_ID_JS = r"""(kws) => {
  const start = document.querySelector("[data-test-id='receiver-address-search-input']");
  if (!start) return null;
  const norm = s => (s || '').replace(/\s+/g, ' ').trim();
  let node = start;
  for (let k = 0; k < 15 && node.parentElement; k++) {
    node = node.parentElement;
    for (const kw of kws) {
      for (const l of node.querySelectorAll('label[for]')) {
        if (norm(l.innerText).includes(kw) && document.getElementById(l.getAttribute('for')))
          return l.getAttribute('for');
      }
    }
  }
  return null;
}"""


def _override_rma_recipient(page) -> None:
    """RMA: 주소록(Robert Lazaros)으로 채워진 수취인 폼에서 연락처 이름/이메일만 바꾼다.
    값이 실제로 들어갔는지 다시 읽어 확인하고, 못 바꾸면 엉뚱한 수취인으로 나가지 않게 중단."""
    targets = [
        (["연락처 이름", "Contact name", "Contact Name"], _base.RMA_RECIPIENT_CONTACT_NAME, "연락처 이름"),
        (["이메일", "Email", "E-mail"], _base.RMA_RECIPIENT_EMAIL, "이메일"),
    ]
    for kws, want, what in targets:
        fid = page.evaluate(_RECIPIENT_FIELD_ID_JS, kws)
        if not fid:
            _save_diag(page, "rma_recipient_" + ("name" if what.startswith("연락처") else "email"))
            raise RuntimeError(f"RMA 수취인 {what} 칸을 못 찾음")
        el = page.locator(f"[id='{fid}']").first
        try:
            el.scroll_into_view_if_needed(timeout=5_000)
        except Exception:
            pass
        old = _value(el)
        for attempt in (1, 2):
            _type(el, want)
            time.sleep(0.5)
            if _value(el) == want:
                break
            log(f"  [경고] RMA 수취인 {what} 불일치(시도 {attempt}/2): {_value(el)!r}")
        else:
            _save_diag(page, "rma_recipient_mismatch")
            raise RuntimeError(f"RMA 수취인 {what}이(가) {want!r}로 안 들어감(실제 {_value(el)!r})")
        log(f"[FedEx] RMA 수취인 {what}: {old!r} -> {want!r}")


# ==============================================================
# 6단계) 자체포장재 + 제원
# ==============================================================
def _fmt(v) -> str:
    """50.0 -> '50' (FedEx 치수칸 정수 표기). 3.3은 그대로."""
    f = float(v)
    return str(int(f)) if f == int(f) else str(f)


_FIND_SELECT_WITH_OPTION_JS = r"""(want) => {
  const sels = [...document.querySelectorAll('select')];
  for (let i = 0; i < sels.length; i++) {
    const s = sels[i];
    if (!(s.offsetParent || s.getClientRects().length)) continue;
    if ([...s.options].some(o => o.text.trim() === want)) return i;
  }
  return -1;
}"""


def choose_own_packaging_and_fill_packages(page, packages: list[dict]) -> None:
    """포장 유형 select '자체 포장재' + 행별 [수량][무게][길이][폭][높이] 기입(값 검증 필수 -
    복원된 미완성 발송물의 옛 값에 덧입력돼 50->500이 된 2026-08-26 사고)."""
    idx = -1
    deadline = time.time() + 60
    while time.time() < deadline:
        idx = page.evaluate(_FIND_SELECT_WITH_OPTION_JS, "자체 포장재")
        if idx >= 0:
            break
        time.sleep(2)
    if idx < 0:
        _save_diag(page, "packaging_select")
        raise RuntimeError("포장 유형 select('자체 포장재' 옵션 포함)을 못 찾음")
    _select_by_text(page.locator("select").nth(idx), "자체 포장재")
    log("[FedEx] 포장 유형: 자체 포장재 선택")
    time.sleep(2)

    # 2026-11-27 사용자 지시(RMA TO 8029525, 68x62x7 1.48kg 17개를 한 줄씩 입력하는 걸 보고):
    # 같은 규격(무게+치수)은 한 줄로 묶고 행 맨 앞 '수량' 칸에 개수를 넣는다. 수량 칸을 못
    # 찾으면 예전처럼 박스마다 한 줄(수량 1)로 넣는다. 최종 합계 검증(총 패키지 수/총 중량)은
    # 박스 전체 기준 그대로라, 수량이 잘못 들어가면 확정 전에 멈춘다.
    n_total = len(packages)
    groups: list[tuple[dict, int]] = []
    for pkg in packages:
        key = (_fmt(pkg.get("weight")), _fmt(pkg.get("L")), _fmt(pkg.get("W")), _fmt(pkg.get("H")))
        for gi, (g, c) in enumerate(groups):
            if (_fmt(g.get("weight")), _fmt(g.get("L")), _fmt(g.get("W")), _fmt(g.get("H"))) == key:
                groups[gi] = (g, c + 1)
                break
        else:
            groups.append((pkg, 1))
    use_qty = len(groups) < n_total
    if not use_qty:
        groups = [(p, 1) for p in packages]
    rows_pkgs = [g for g, _ in groups]
    n = len(rows_pkgs)

    def _rows():
        return _vis(page, "input[id*='dimensions-'][id*='-length']").count()

    def _dim_input(i: int, key: str):
        els = _vis(page, f"input[id*='dimensions-{i}-{key}']")
        if not els.count():
            _save_diag(page, f"dim_{i}_{key}")
            raise RuntimeError(f"패키지 {i + 1}행 치수 {key} 입력칸을 못 찾음")
        return els.first

    def _weight_input(i: int):
        """무게 칸은 id가 매번 바뀌는 fedex-input-field-NNNNNN - 그 행 길이칸 바로 앞의 text input."""
        el = _dim_input(i, "length").locator("xpath=preceding::input[@type='text'][1]")
        if (el.get_attribute("aria-label") or "").startswith("치수"):
            _save_diag(page, f"weight_{i}")
            raise RuntimeError(f"패키지 {i + 1}행 무게 칸 위치 판정 실패(치수칸이 잡힘)")
        return el

    def _qty_input(i: int):
        """수량 칸 = 그 행 무게칸 바로 앞의 text input(스크린샷: [1][1.48 kg][68x62x7 cm])."""
        el = _weight_input(i).locator("xpath=preceding::input[@type='text'][1]")
        if not el.count():
            raise RuntimeError(f"패키지 {i + 1}행 수량 칸을 못 찾음")
        cur = _value(el).strip()
        if not cur.isdigit():
            raise RuntimeError(f"패키지 {i + 1}행 수량 칸 판정 실패(현재값 {cur!r}이 숫자가 아님)")
        return el

    def _set_verified(el, value, what: str) -> None:
        want = _fmt(value)
        got = ""
        for attempt in (1, 2):
            _type(el, want)
            time.sleep(0.6)
            got = _value(el)
            if got == want:
                return
            log(f"  [경고] {what} 기입값 불일치(시도 {attempt}/2): 기대 {want!r} / 실제 {got!r}")
        _save_diag(page, "value_mismatch_" + re.sub(r"\W+", "_", what)[:20])
        raise RuntimeError(f"{what} 값이 {want!r}로 안 들어감(실제 {got!r}) - "
                           f"이전 발송물 값이 남아 있을 수 있습니다")

    def _add_row(expect: int) -> None:
        btn = _vis(page, "button[data-test-id='package-details.add-package']")
        if not btn.count():
            _save_diag(page, "add_package_link")
            raise RuntimeError("'새 패키지 추가' 버튼을 못 찾음(다중 박스)")
        try:
            btn.first.scroll_into_view_if_needed(timeout=3_000)
        except Exception:
            pass
        try:
            btn.first.click(timeout=5_000)
        except Exception:
            btn.first.evaluate("e => e.click()")
        deadline2 = time.time() + 20
        while time.time() < deadline2:
            if _rows() >= expect:
                log(f"[FedEx] 패키지 행 {expect}개로 확장")
                time.sleep(1)
                return
            time.sleep(1)
        _save_diag(page, "package_row_not_added")
        raise RuntimeError(f"패키지 {expect}행 추가가 확인되지 않음 - 앞 행의 값이 "
                           f"검증에 걸리면 FedEx가 행 추가를 막습니다")

    # 복원된 발송물에 행이 더 남아 있으면 지운다(remove-package-{i}, 2026-08-27 실측).
    while _rows() > n:
        i = _rows() - 1
        b = _vis(page, f"button[data-test-id='package-details.remove-package-{i}']")
        if not b.count():
            _save_diag(page, "remove_package_btn")
            raise RuntimeError(f"남은 패키지 {i + 1}행을 지울 버튼을 못 찾음")
        b.first.evaluate("e => e.click()")
        log(f"[FedEx] 이전 발송물에서 남은 패키지 {i + 1}행 삭제")
        time.sleep(2)

    if use_qty:
        try:
            _qty_input(0)
            log(f"[FedEx] 같은 규격 묶음 입력: 박스 {n_total}개 -> {n}줄 "
                f"({', '.join(str(c) for _, c in groups)})")
        except Exception as e:
            log(f"  [정보] 수량 칸 확인 실패({exc_detail(e)}) - 박스마다 한 줄씩 입력")
            use_qty = False
            groups = [(p, 1) for p in packages]
            rows_pkgs = [g for g, _ in groups]
            n = len(rows_pkgs)
            while _rows() > n:
                i = _rows() - 1
                b = _vis(page, f"button[data-test-id='package-details.remove-package-{i}']")
                if not b.count():
                    break
                b.first.evaluate("e => e.click()")
                time.sleep(2)

    for i, pkg in enumerate(rows_pkgs):
        if _rows() < i + 1:
            _add_row(i + 1)
        if use_qty:
            _set_verified(_qty_input(i), groups[i][1], f"{i + 1}행 수량")
        for key, val in (("length", pkg.get("L")), ("width", pkg.get("W")), ("height", pkg.get("H"))):
            if val is None:
                raise RuntimeError(f"패키지 {i + 1}행 치수({key})가 비었습니다 - 용마 회신 제원을 확인하세요")
            _set_verified(_dim_input(i, key), val, f"{i + 1}행 치수 {key}")
        if pkg.get("weight") is None:
            raise RuntimeError(f"패키지 {i + 1}행 무게가 비었습니다")
        _set_verified(_weight_input(i), pkg["weight"], f"{i + 1}행 무게")
        log(f"[FedEx] 패키지 {i + 1}행 기입 확인: 수량={groups[i][1]}, 무게={pkg.get('weight')}kg, "
            f"L={pkg.get('L')} W={pkg.get('W')} H={pkg.get('H')}")

    # 마지막 칸 포커스가 남으면 총 중량 합계에 반영 안 된다(2026-08-27 실측) - blur.
    try:
        _weight_input(n - 1).press("Tab")
        time.sleep(1.5)
    except Exception as e:
        log(f"  [정보] 마지막 칸 blur 생략({exc_detail(e)})")

    for i, pkg in enumerate(rows_pkgs):
        if use_qty and _value(_qty_input(i)) != _fmt(groups[i][1]):
            _save_diag(page, f"row_qty_recheck_{i}")
            raise RuntimeError(f"패키지 {i + 1}행 수량 최종 확인 실패: {_value(_qty_input(i))!r} "
                               f"(기대 {groups[i][1]})")
        got = {k: _value(_dim_input(i, k)) for k in ("length", "width", "height")}
        want = {"length": _fmt(pkg["L"]), "width": _fmt(pkg["W"]), "height": _fmt(pkg["H"])}
        gw = _value(_weight_input(i))
        if got != want or gw != _fmt(pkg["weight"]):
            _save_diag(page, f"row_recheck_{i}")
            raise RuntimeError(f"패키지 {i + 1}행 최종 확인 실패: 치수 {got} (기대 {want}), "
                               f"무게 {gw!r} (기대 {_fmt(pkg['weight'])!r})")

    want_total = round(sum(float(p["weight"]) for p in packages), 3)
    total_txt = ""
    for attempt in (1, 2):
        try:
            loc = page.locator("xpath=//*[contains(text(),'총 패키지 수')]/..")
            total_txt = loc.first.inner_text(timeout=3_000) if loc.count() else ""
        except Exception:
            total_txt = ""
        m_cnt = re.search(r"총 패키지 수\s*:?\s*(\d+)", total_txt)
        m_wt = re.search(r"총 중량\s*:?\s*([\d.]+)", total_txt)
        if m_cnt and m_wt:
            got_cnt, got_wt = int(m_cnt.group(1)), float(m_wt.group(1))
            if got_cnt == n_total and abs(got_wt - want_total) < 0.005:
                log(f"[FedEx] 합계 확인: 총 패키지 {got_cnt}개 / 총 중량 {got_wt}kg")
                break
            log(f"  [경고] 합계 불일치(시도 {attempt}/2): 화면 {got_cnt}개/{got_wt}kg, 기대 {n_total}개/{want_total}kg")
        else:
            log(f"  [경고] 합계 표시를 못 읽음(시도 {attempt}/2): {total_txt!r}")
        time.sleep(3)
    else:
        _save_diag(page, "package_total_mismatch")
        raise RuntimeError(f"FedEx가 인식한 패키지 합계가 기대와 다릅니다(화면: {total_txt!r}, "
                           f"기대 {n_total}개 / {want_total}kg) - 요금이 무게로 계산되므로 중단합니다")
    log(f"[FedEx] 자체포장재 + 제원 기입 완료(박스 {n_total}개 / {n}줄, 값 검증까지 통과)")


# ==============================================================
# 7단계) 발송날짜 + 서비스 (컷오프 13시 / 최단 도착 / 최저가)
# ==============================================================
_FIND_DATE_SELECT_JS = r"""(want) => {
  const sels = [...document.querySelectorAll('select')];
  for (let i = 0; i < sels.length; i++) {
    const s = sels[i];
    if (!(s.offsetParent || s.getClientRects().length)) continue;
    const opts = [...s.options].map(o => o.text.trim());
    if (opts.some(o => o.includes('발송') || o.includes(want)) &&
        opts.some(o => o.includes('년') && o.includes('일'))) return i;
  }
  return -1;
}"""

# 서비스 카드 수집(2026-08-25 실측): 라디오 input은 Material 스타일로 숨겨져 있고, id에
# "FEDEX_INTERNATIONAL_PRIORITY 2026-08-26 오후 5:00"처럼 서비스+도착시각이 들어 있다.
# 카드(조상) 표시 여부로 판정하고, 카드 텍스트에 'FedEx'+'₩'가 함께 있는 가장 가까운 조상을 카드로 본다.
# 그룹 헤더("...까지 배송")를 문서 순서로 훑어 value가 undefined인 카드(ILH 실측)에 도착일을 배정한다.
_SERVICE_CARDS_JS = r"""() => {
  const radios = [...document.querySelectorAll("input[type='radio']")];
  const cards = [];
  radios.forEach((r, idx) => {
    let node = r, card = null;
    for (let k = 0; k < 6 && node.parentElement; k++) {
      node = node.parentElement;
      const t = node.innerText || '';
      if (t.includes('₩') && t.includes('FedEx')) { card = node; break; }
    }
    if (!card || !(card.offsetParent || card.getClientRects().length)) return;
    cards.push({idx: idx, sig: (r.value || '') + ' ' + (r.id || ''), text: card.innerText || ''});
  });
  const headerDates = {};
  let current = null;
  const all = document.querySelectorAll('*');
  for (const el of all) {
    if (el.tagName === 'INPUT' && el.type === 'radio') {
      const sig = (el.value || '') + ' ' + (el.id || '');
      if (sig.toUpperCase().includes('FEDEX')) headerDates[sig] = current;
      continue;
    }
    const t = (el.innerText || '').trim();
    if (!t || t.length >= 45 || !t.includes('배송')) continue;
    const m = t.match(/(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/);
    if (m) current = m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
  }
  return {cards: cards, headerDates: headerDates};
}"""


def select_ship_date_and_service(page, cheapest: bool = False) -> dict:
    now = datetime.now()
    want = now if now.hour < SERVICE_CUTOFF_HOUR else _next_business_day(now)
    want_txt = _kr_date_option(want)
    idx = -1
    deadline = time.time() + 60
    while time.time() < deadline:
        idx = page.evaluate(_FIND_DATE_SELECT_JS, want_txt)
        if idx >= 0:
            break
        time.sleep(2)
    if idx < 0:
        _save_diag(page, "shipdate_select")
        raise RuntimeError("발송날짜 select를 못 찾음")
    _select_by_text(page.locator("select").nth(idx), want_txt)
    log(f"[FedEx] 발송날짜 선택: {want_txt} (실행 {now:%H:%M}, 컷오프 {SERVICE_CUTOFF_HOUR}시)")
    time.sleep(4)   # 카드 재로딩

    data = {"cards": [], "headerDates": {}}
    deadline = time.time() + 60
    while time.time() < deadline:
        data = page.evaluate(_SERVICE_CARDS_JS)
        if data["cards"]:
            break
        time.sleep(2)
    raw = data["cards"]
    if not raw:
        _save_diag(page, "service_cards")
        raise RuntimeError("서비스 카드를 못 찾음")
    by_sig: dict = {}
    for c in raw:
        if c["sig"] not in by_sig or len(c["text"]) < len(by_sig[c["sig"]]["text"]):
            by_sig[c["sig"]] = c
    cards = []
    for c in by_sig.values():
        m = re.search(r"₩\s*([\d,]+)", c["text"])
        cards.append({"value": c["sig"], "idx": c["idx"], "text": c["text"],
                      "price": int(m.group(1).replace(",", "")) if m else None})

    def _arrival(card):
        for sig in (card["value"], card["text"]):
            m = re.search(r"(\d{4})-(\d{2})-(\d{2})", sig or "")
            if m:
                return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
            m = re.search(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", sig or "")
            if m:
                return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        return None

    for c in cards:
        c["arrival"] = _arrival(c) or data["headerDates"].get(c["value"])
    dated = [c for c in cards if c["arrival"]]
    undated = [c for c in cards if not c["arrival"]]
    if undated:
        log(f"  [경고] 도착일 미상 카드 {len(undated)}개 제외: {[c['value'][:40] for c in undated]}")
    # 2026-11-27 사용자 지시: "RMA는 최저가로, rebalance는 냅두고" - RMA 8029525(129.97kg)가
    # 최단 도착 규칙으로 International Priority ₩6,532,160이 잡힌 뒤 결정. cheapest=True면
    # 도착일과 무관하게 가격이 있는 카드 중 최저가를 고른다(Rebalance는 기존 최단 도착 규칙).
    priced = [c for c in cards if c["price"] is not None]
    if cheapest and priced:
        fastest = "무관(최저가)"
        pool = priced
    elif dated:
        # 2026-12-04 실측(금요일, KRP-WAY 8038642): 최단 도착 규칙이 토요일 배송
        # International Priority(₩439,810, 평일 도착은 약 ₩199,000)를 골랐고, 토요일 배송
        # 서비스는 서비스 옵션에 '관세사 선택'(BSO)이 없어 미국행이 멈췄다. 받는 쪽도 주말엔
        # 수령 불가라 의미가 없으니, 평일 도착 카드가 있으면 주말 도착 카드는 뺀다.
        weekday_dated = [c for c in dated
                         if datetime.strptime(c["arrival"], "%Y-%m-%d").weekday() < 5]
        if weekday_dated and len(weekday_dated) < len(dated):
            log(f"  [정보] 주말 도착 카드 {len(dated) - len(weekday_dated)}개 제외"
                f"(토요일 배송은 비싸고 관세사 선택 불가)")
            dated = weekday_dated
        fastest = min(c["arrival"] for c in dated)
        pool = [c for c in dated if c["arrival"] == fastest]
    else:
        fastest = "미상"   # 전부 미상이면 최저가(사용자 확인)
        pool = cards
    best = min(pool, key=lambda c: (c["price"] if c["price"] is not None else float("inf")))
    log(f"[FedEx] 서비스 후보 {len(cards)}개 - 최단 도착 {fastest}, 선택: {best['value'][:50]!r}"
        + (f" ₩{best['price']:,}" if best["price"] else ""))

    radio = page.locator("input[type='radio']").nth(best["idx"])
    for how in ("js", "force"):
        try:
            if how == "js":
                radio.evaluate("e => e.click()")
            else:
                radio.check(force=True, timeout=5_000)
        except Exception:
            pass
        time.sleep(1.5)
        try:
            if radio.is_checked():
                log(f"[FedEx] 서비스 라디오 선택 확인({how})")
                break
        except Exception:
            pass
    else:
        _save_diag(page, "service_not_selected")
        raise RuntimeError(f"서비스 카드 선택이 안 됨: {best['value'][:50]!r}")
    time.sleep(2)
    return {"ship_date": want_txt, "service": best["value"], "price": best["price"], "arrival": fastest}


# ==============================================================
# 7-1단계) 서비스 옵션 - 미국행은 '관세사 선택'(Broker Select Option)으로 MOL 통관
# ==============================================================
# 2026-12-01 Dale Carr(본사) 메일 "Shipments to the US": 미국행 FedEx는 FedEx 통관이
# 거의 다 반송되니 반드시 BSO 체크 + MOL Logistics를 통관 관세사로 지정할 것.
# 실측(2026-12-01, KRP-WAY): 서비스 옵션 화면 '관세사 선택' 토글 -> 빈 관세사 카드에
# "관세사 세부정보를 잘못 정의했습니다" + '세부정보 입력' 링크 -> 오른쪽 패널
# '관세사 세부정보 추가'(연락처 이름 / 회사명* / TAX ID / FEDEX 고객번호 / 전화 번호* /
# 내선 / 이메일, 미국행은 주소 불필요) -> '저장'.
US_CUSTOMS_BROKER = {
    "연락처 이름": "Carl Testa",
    "회사명": "MOL Logistics (USA) Boston Branch",
    "전화 번호": "6175693755",
    "이메일": "carl.testa@mol-logistics.com",
}
# FedEx 개인 주소록에 저장된 관세사(사용자가 2026-12-01 저장, 주소 15 Sylvan Street, Middleton 포함)
BROKER_ADDRESS_BOOK_SEARCH = "Carl Testa"


def _is_us_destination(country_code: str, is_rma: bool) -> bool:
    """WAY(Marlborough)와 RMA(FA LAB/Refurb/Purchasing = 본사, Bob Lazaros 주소)는 미국행."""
    return is_rma or normalize_country_code(country_code) in ("WAY", "FA LAB")


def _checkbox_by_exact_label(page, label: str):
    lbl = page.locator(f"xpath=//label[normalize-space(.)='{label}']")
    if not lbl.count():
        return None
    fid = lbl.first.get_attribute("for")
    return page.locator(f"[id='{fid}']").first if fid else None


def set_us_customs_broker(page, broker: dict = US_CUSTOMS_BROKER) -> None:
    """서비스 옵션 화면에서 '관세사 선택'을 켜고 MOL 정보를 넣어 저장한다. 실패하면 예외
    (FedEx 통관으로 나가면 반송되므로 조용히 넘어가지 않는다)."""
    cb = None
    deadline = time.time() + 30
    while time.time() < deadline and cb is None:
        cb = _checkbox_by_exact_label(page, "관세사 선택")
        if cb is None:
            time.sleep(1)
    if cb is None:
        _save_diag(page, "broker_checkbox")
        raise RuntimeError("서비스 옵션 화면에서 '관세사 선택' 토글을 못 찾음")
    # 주의: '서명 옵션' 토글이 바로 위에 있다 - 반드시 label[for]로 정확히 집는다(실측 오클릭).
    if not cb.is_checked():
        cb.evaluate("e => e.click()")
        time.sleep(2)
    if not cb.is_checked():
        _save_diag(page, "broker_not_checked")
        raise RuntimeError("'관세사 선택' 토글이 켜지지 않음")
    log("[FedEx] 서비스 옵션: '관세사 선택'(BSO) 켬")

    def _card() -> str:
        return _body_text(page).split("관세사 선택", 1)[-1].split("FedEx 사무소에 보관", 1)[0]

    # 카드 로딩(스켈레톤, 실측 최대 수십 초) 후 '세부정보 입력' 링크가 뜬다
    opener = None
    deadline = time.time() + 60
    while time.time() < deadline:
        lnk = _vis(page, "xpath=//*[self::a or self::button][normalize-space(.)='세부정보 입력']")
        if lnk.count():
            opener = lnk.first
            break
        if "MOL Logistics" in _card():
            log("[FedEx] 관세사 카드에 이미 MOL 정보가 있음 - 입력 생략")
            return
        time.sleep(1)
    if opener is None:
        _save_diag(page, "broker_opener")
        raise RuntimeError("관세사 '세부정보 입력' 링크를 못 찾음")
    opener.click()
    time.sleep(3)

    panel = page.locator("xpath=//*[normalize-space(text())='관세사 세부정보 추가']"
                         "/ancestor::*[.//button[normalize-space(.)='저장']][1]")
    if not panel.count():
        _save_diag(page, "broker_panel")
        raise RuntimeError("'관세사 세부정보 추가' 패널이 열리지 않음")
    panel = panel.first

    def _field(label):
        lbl = panel.locator(f"xpath=.//label[starts-with(normalize-space(.),'{label}')]")
        if not lbl.count():
            return None
        fid = lbl.first.get_attribute("for")
        return page.locator(f"[id='{fid}']").first if fid else None

    def _filled_ok() -> bool:
        for label, value in broker.items():
            loc = _field(label)
            got = _value(loc) if loc is not None else ""
            if label == "전화 번호":
                if _digits(got) != _digits(value):
                    return False
            elif label in ("연락처 이름", "회사명") and got != value:
                return False
        return True

    # 1) 2026-12-01 사용자 지시: FedEx 주소록에 저장해 둔 관세사 'Carl Testa'(MOL, 주소 포함)를
    #    '관세사 검색'에서 불러온다(검색어 입력 -> role=option 추천 클릭 -> 칸 자동 채움).
    loaded = False
    sbox = _field("관세사 검색")
    if sbox is not None:
        try:
            _type(sbox, BROKER_ADDRESS_BOOK_SEARCH)
            opt = _vis(page, f"xpath=//*[@role='option'][contains(normalize-space(.),'{BROKER_ADDRESS_BOOK_SEARCH}')"
                             f" and contains(normalize-space(.),'MOL Logistics')]")
            deadline = time.time() + 15
            while time.time() < deadline and not opt.count():
                time.sleep(1)
            if opt.count():
                opt.first.click()
                time.sleep(3)
                loaded = _filled_ok()
                log(f"[FedEx] 주소록 관세사 '{BROKER_ADDRESS_BOOK_SEARCH}' 불러오기 "
                    f"{'성공' if loaded else '- 칸 값이 기대와 달라 직접 입력으로 전환'}")
            else:
                log(f"  [경고] 주소록에서 관세사 '{BROKER_ADDRESS_BOOK_SEARCH}' 추천이 안 뜸 - 직접 입력으로 전환")
        except Exception as e:
            log(f"  [경고] 주소록 관세사 불러오기 실패({e}) - 직접 입력으로 전환")

    # 2) 폴백: 직접 입력(미국행은 주소 불필요)
    if not loaded:
        for label, value in broker.items():
            loc = _field(label)
            if loc is None:
                _save_diag(page, "broker_field")
                raise RuntimeError(f"관세사 패널에서 '{label}' 칸을 못 찾음")
            for _ in range(2):
                _type(loc, value, delay=15)
                time.sleep(0.5)
                got = _value(loc)
                ok = (_digits(got) == _digits(value)) if label == "전화 번호" else (got == value)
                if ok:
                    break
            else:
                _save_diag(page, "broker_value")
                raise RuntimeError(f"관세사 '{label}' 값 검증 실패: 넣은 값 {value!r}, 화면 {got!r}")
        log(f"[FedEx] 관세사 정보 직접 기입: {broker['회사명']} / {broker['연락처 이름']} / {broker['전화 번호']}")

    panel.locator("xpath=.//button[normalize-space(.)='저장']").last.click()
    # 닫힌 패널은 화면 밖에 DOM으로 남아 is_visible()이 계속 True일 수 있다(실측) - 카드 글자로만 판정.
    deadline = time.time() + 25
    seg = ""
    while time.time() < deadline:
        time.sleep(1)
        seg = _card()
        if "MOL Logistics" in seg and "잘못 정의" not in seg:
            log(f"[FedEx] 관세사 저장 확인: {' / '.join(s.strip() for s in seg.splitlines() if s.strip())[:120]}")
            return
    _save_diag(page, "broker_saved")
    raise RuntimeError(f"관세사 저장 후 카드에 MOL 정보가 안 보임: {seg.strip()[:200]!r}")


# ==============================================================
# 8단계) 패키지 내용물 (물품 등록 + 상업송장 업로드)
# ==============================================================
def _digits(s) -> str:
    return re.sub(r"\D", "", str(s or ""))


def fill_package_contents(page, ci_rows: list[dict], ci_pdf_path,
                          packages: list[dict] | None = None, is_rma: bool = False) -> None:
    """발송 용도(Rebalance=상업용, RMA=수리 및 반환) / 물품 등록(CI 값) / 상업송장 업로드.
    Selenium판 fill_package_contents docstring의 실측 메모가 원본."""
    purpose_text = "수리 및 반환" if is_rma else "상업용"
    sel = _by_label_for(page, "발송 용도")
    if sel is None:
        _save_diag(page, "purpose_select")
        raise RuntimeError("'발송 용도' select를 못 찾음")
    _select_by_text(sel, purpose_text)
    log(f"[FedEx] 발송 용도: {purpose_text}")
    time.sleep(1)

    def _fill_by_label(label_text, value, check: str = "exact"):
        el = _by_label_for(page, label_text)
        if el is None:
            _save_diag(page, "label_" + re.sub(r"\W+", "_", label_text)[:20])
            raise RuntimeError(f"'{label_text}' 입력칸을 못 찾음")
        want = str(value)
        got = ""
        for attempt in (1, 2):
            _type(el, want)
            # 2026-11-10 Playwright판 실측: 세관 신고 금액은 화면엔 '299395'가 보여도 blur 전엔
            # 내부 값에 반영되지 않아 물품이 W0으로 저장됐다(Selenium판이 JS로 blur까지 하던 이유) -
            # 입력 뒤 Tab으로 포커스를 빼서 확정시킨다.
            el.press("Tab")
            time.sleep(0.6)
            got = _value(el)
            ok = (got == want) if check == "exact" else (_digits(got) == _digits(want) and got)
            if check == "num":
                try:
                    ok = abs(float(got.replace(",", "")) - float(want)) < 1e-9
                except Exception:
                    ok = False
            if ok:
                return el
            log(f"  [경고] '{label_text}' 값 불일치(시도 {attempt}/2): 기대 {want!r} / 실제 {got!r}")
        _save_diag(page, "value_mismatch_" + re.sub(r"\W+", "_", label_text)[:20])
        raise RuntimeError(f"'{label_text}' 값이 {want!r}로 안 들어감(실제 {got!r})")

    def _pick_hs_code(code6: str) -> str:
        """HS 자동완성에서 점 표기 옵션('9018.90')을 점 빼고 비교해 고른다."""
        hs = _by_label_for(page, "HS 코드")
        if hs is None:
            _save_diag(page, "hs_input")
            raise RuntimeError("'HS 코드' 입력칸을 못 찾음")
        _type(hs, code6, delay=40)
        # 자동완성 목록이 늦게 뜨는 회차가 있다(2026-11-10 시험: 3초 고정 대기로 놓쳐 '901890' 그대로
        # 남음) - 맞는 옵션이 나올 때까지 최대 10초 폴링한다.
        opts = _vis(page, "[role='listbox'] [role='option']")
        deadline_hs = time.time() + 10
        while time.time() < deadline_hs:
            page.wait_for_timeout(1000)
            for i in range(opts.count()):
                o = opts.nth(i)
                try:
                    t = (o.inner_text() or "").strip()
                except Exception:
                    continue
                first = t.split()[0] if t else ""
                if first.replace(".", "") == code6:
                    o.evaluate("e => e.click()")
                    time.sleep(1.5)
                    log(f"  [FedEx] HS 자동완성 옵션 선택: {t[:40]!r}")
                    return _value(hs)
        log(f"  [경고] HS 자동완성에서 {code6} 옵션을 못 찾음(옵션 {opts.count()}개) - 입력값 그대로 진행")
        hs.press("Escape")
        return _value(hs)

    # 순중량 = 박스 총무게 / 총 수량(수량 합) - (순중량 x 수량)의 합이 박스 총무게와 같아야
    # 저장이 막히지 않는다(2026-09-15 TO 7881974). 0을 넣으면 다이얼로그가 안 닫힘(2026-08-25).
    packages = packages or []
    total_w = sum((p.get("weight") or 0) for p in packages)
    total_qty = sum((row.get("qty") or 1) for row in ci_rows)
    net_w = round(total_w / total_qty, 3) if (total_w and total_qty) else None
    if not net_w:
        _save_diag(page, "net_weight")
        raise RuntimeError("물품 순중량을 못 정함 - packages에 박스 무게가 필요")
    log(f"[FedEx] 순중량 배분: 박스 총 {total_w}kg / 총 수량 {total_qty}개 = 개당 {net_w}kg")

    for idx, row in enumerate(ci_rows):
        el = _by_label_for(page, "품목 설명")
        need_open = True
        try:
            need_open = not (el is not None and el.is_visible())
        except Exception:
            need_open = True
        if need_open:
            _click_first_visible(page, ["새 물품 추가", "새물품추가", "Add New Item"], timeout=30)
            time.sleep(3)

        desc = _item_description(row)
        _fill_by_label("품목 설명", desc)
        hs6 = row.get("hs_code")
        hs_val = _pick_hs_code(hs6) if hs6 else ""
        if hs6 and _digits(hs_val)[:len(hs6)] != hs6:
            _save_diag(page, "hs_not_selected")
            raise RuntimeError(f"HS 코드 {hs6} 자동완성 선택이 안 됨(입력칸 값 {hs_val!r})")
        log(f"  물품 {idx + 1}: {desc!r}, HS={hs_val!r}, 순중량={net_w}")
        _fill_by_label("순중량", net_w, check="num")
        qty = row.get("qty") or 1
        _fill_by_label("수량", qty, check="num")
        amount = row.get("amount")
        if amount is None:
            _save_diag(page, "item_amount")
            raise RuntimeError("CI 금액이 없어 세관 신고 금액을 못 채움(추측 기입 금지)")
        # Selenium판은 send_keys 뒤 JS로 value를 한 번 더 꽂았다 - 여기선 키 입력 + 값 확인(쉼표 표기 허용)
        _fill_by_label("세관 신고 금액", amount, check="digits")
        origin = row.get("origin")
        country = ORIGIN_CODE_TO_FEDEX.get(origin)
        if not country:
            _save_diag(page, "origin_map")
            raise RuntimeError(f"원산지 코드 {origin!r}를 FedEx 국가명으로 못 바꿈 - ORIGIN_CODE_TO_FEDEX에 추가하세요")
        csel = _by_label_for(page, "제조 국가")
        if csel is None:
            _save_diag(page, "country_select")
            raise RuntimeError("'제조 국가' select를 못 찾음")
        _select_by_text(csel, country)
        time.sleep(0.6)

        # 저장(물품 폼 하단 primary '추가' - 헤더의 '저장' 아님)
        add = _vis(page, "xpath=//button[normalize-space(.)='추가' and contains(@class,'primary')]")
        if not add.count():
            _save_diag(page, "item_add_btn")
            raise RuntimeError("물품 폼 '추가' 버튼을 못 찾음")
        add.nth(add.count() - 1).evaluate("e => e.click()")
        time.sleep(3)
        # 저장되면 물품 폼이 닫힌다 - 안 닫혔으면 검증 오류(화면 남김)
        el = _by_label_for(page, "품목 설명")
        try:
            still_open = el is not None and el.is_visible() and _value(el) == desc
        except Exception:
            still_open = False
        if still_open:
            _save_diag(page, "item_not_saved")
            raise RuntimeError(f"물품 {idx + 1} '추가' 후에도 폼이 그대로 열려 있음(검증 오류 추정)")
        log(f"  물품 {idx + 1} 저장 완료")

    # 상업송장: 직접 생성한 송장 업로드 + CI PDF 첨부
    isel = _by_label_for(page, "상업송장을 어떻게")
    if isel is None:
        _save_diag(page, "invoice_select")
        raise RuntimeError("'상업송장을 어떻게...' select를 못 찾음")
    _select_by_text(isel, "직접 생성한 송장을 업로드하겠습니다.")
    time.sleep(2)
    paths = [ci_pdf_path] if isinstance(ci_pdf_path, str) else list(ci_pdf_path or [])
    if not paths:
        _save_diag(page, "ci_pdf_missing")
        raise RuntimeError("업로드할 CI PDF가 지정되지 않음")
    for p in paths:
        if not os.path.exists(p):
            _save_diag(page, "ci_pdf_missing")
            raise RuntimeError(f"업로드할 CI PDF가 없음: {p}")
    if len(paths) > 1:   # 업로드 슬롯이 1개(2026-08-27 실측) - 한 PDF로 합친다
        paths = [_merge_pdfs(paths)]

    for p in paths:
        fi = page.locator("input[type='file']")
        try:
            fi.first.wait_for(state="attached", timeout=20_000)
        except Exception:
            _save_diag(page, "file_input")
            raise RuntimeError("송장 업로드 file input을 못 찾음")
        fi.first.set_input_files(p)
        time.sleep(6)
        log(f"[FedEx] 상업송장 업로드(전자통관문서): {os.path.basename(p)}")

    html = page.content() or ""
    missing = [os.path.basename(p) for p in paths if os.path.splitext(os.path.basename(p))[0] not in html]
    if missing:
        _save_diag(page, "ci_upload_verify")
        raise RuntimeError(f"업로드한 CI가 화면에서 확인되지 않음: {missing}")
    log(f"[FedEx] 상업송장 {len(paths)}장 업로드 확인")


# ==============================================================
# 9단계) 픽업 예약
# ==============================================================
def _set_pickup_window(page) -> None:
    """가장 늦은 시간 = 16:30 이하 중 가장 늦은 옵션(용마 17시 마감), 가장 이른 시간 =
    당일이면 13:00/지금 이후(13시 이후 실행 시), 익일이면 08:00부터(2026-09-09 사용자 지시)."""
    def _sel(label_text):
        s = _by_label_for(page, label_text, which="first")
        if s is None:
            raise RuntimeError(f"'{label_text}' select를 못 찾음")
        return s

    late = _sel("가장 늦은 시간")
    opts = [(t, _parse_kr_time(t)) for t in _option_texts(late)]
    ok = [(t, v) for t, v in opts if v is not None and v <= PICKUP_LATEST_MIN]
    if not ok:
        raise RuntimeError(f"16:30 이하 '가장 늦은 시간' 옵션이 없음(옵션={[t for t, _ in opts]})")
    late_txt, late_min = max(ok, key=lambda x: x[1])
    if _parse_kr_time(_select_text(late)) != late_min:
        _select_by_text(late, late_txt)
        time.sleep(1.5)
    log(f"[FedEx] 픽업 가장 늦은 시간: {late_txt!r} (용마 마감 {YONGMA_PICKUP_DEADLINE_HOUR}시)")

    pickup_is_today = False
    try:
        pickup_is_today = _kr_date_option(datetime.now()) in _select_text(_sel("픽업 날짜"))
    except Exception as e:
        log(f"  [정보] 픽업 날짜 판독 실패({e}) - 오늘이 아닌 것으로 보고 진행")

    early = _sel("가장 이른 시간")
    now = datetime.now()
    now_min = now.hour * 60 + now.minute
    early_txt = _select_text(early)
    early_min = _parse_kr_time(early_txt)
    target = None
    if pickup_is_today:
        if now_min >= PICKUP_AFTERNOON_EARLIEST_MIN:
            target = max(PICKUP_AFTERNOON_EARLIEST_MIN, now_min)
    else:
        target = PICKUP_NEXTDAY_EARLIEST_MIN
    if target is not None:
        cands = [(t, _parse_kr_time(t)) for t in _option_texts(early)]
        cands = [(t, v) for t, v in cands if v is not None and target <= v < late_min]
        if not cands:
            raise RuntimeError(f"{target // 60}:{target % 60:02d} 이후 ~ {late_txt} 사이의 "
                               f"'가장 이른 시간' 옵션이 없음")
        early_txt, early_min = min(cands, key=lambda x: x[1])
        if _parse_kr_time(_select_text(early)) != early_min:
            _select_by_text(early, early_txt)
            time.sleep(1.5)
    log(f"[FedEx] 픽업 가장 이른 시간: {early_txt!r} (실행 {now:%H:%M}, "
        f"픽업일={'당일' if pickup_is_today else '익일'})")
    if early_min is None or early_min >= late_min:
        raise RuntimeError(f"픽업 시간대가 뒤집힘: {early_txt} ~ {late_txt}")


def select_pickup_reservation(page, mode: str = "reserve") -> None:
    """mode='reserve' -> '픽업 예약 진행', 'label_only' -> '운송장만 생성'(그날 픽업이 이미 잡힌 경우).
    라디오 id가 화면 문구 전체라(2026-08-27 실측) 부분 일치(가장 짧은 id)로 찾는다."""
    want = "픽업 예약 진행" if mode == "reserve" else "운송장만 생성"
    find_js = r"""(want) => {
      const rs = [...document.querySelectorAll("input[type='radio']")];
      let best = -1, bl = 1e9;
      rs.forEach((r, i) => { const id = r.id || ''; if (id.includes(want) && id.length < bl) { best = i; bl = id.length; } });
      return {idx: best, ids: rs.map(r => r.id)};
    }"""
    res = {"idx": -1, "ids": []}
    deadline = time.time() + 30
    while time.time() < deadline:
        res = page.evaluate(find_js, want)
        if res["idx"] >= 0:
            break
        time.sleep(2)
    if res["idx"] < 0:
        _save_diag(page, "pickup_radio")
        raise RuntimeError(f"'{want}' 라디오가 30초 안에 안 뜸 (화면의 라디오 id들: {res['ids']})")

    def _radio():
        r = page.evaluate(find_js, want)
        return page.locator("input[type='radio']").nth(r["idx"]) if r["idx"] >= 0 else None

    checked = False
    for how in ("label", "js", "force"):
        r = _radio()
        if r is None:
            time.sleep(2)
            continue
        try:
            if how == "label":
                rid = r.get_attribute("id") or ""
                lab = page.locator("label").filter(has=page.locator(f"[id='{rid}']"))
                if not lab.count():
                    lab = page.locator(f"label[for='{rid}']")
                lab.first.click(timeout=5_000)
            elif how == "js":
                r.evaluate("e => { e.click(); e.dispatchEvent(new Event('change', {bubbles: true}));"
                           " e.dispatchEvent(new Event('input', {bubbles: true})); }")
            else:
                r.check(force=True, timeout=5_000)
        except Exception:
            pass
        time.sleep(3)   # 클릭 직후 화면 재렌더(실측) - 다시 찾아 확인
        r = _radio()
        try:
            if r is not None and r.is_checked():
                checked = True
                log(f"[FedEx] '{want}' 선택: checked=True ({how})")
                break
        except Exception:
            pass
    if not checked:
        _save_diag(page, "pickup_radio_not_checked")
        raise RuntimeError(f"'{want}' 라디오 선택이 확인되지 않음")
    time.sleep(2)

    if mode != "reserve":
        log("[FedEx] 픽업은 따로 잡지 않습니다(같은 날 픽업이 이미 예약된 경우)")
        return
    try:
        d = _by_label_for(page, "픽업 날짜", which="first")
        log(f"[FedEx] 픽업 픽업 날짜: {_select_text(d)!r}")
    except Exception as e:
        log(f"  [정보] 픽업 날짜 읽기 생략({exc_detail(e)})")
    try:
        _set_pickup_window(page)
    except Exception as e:
        _save_diag(page, "pickup_window")
        raise RuntimeError(f"픽업 시간대를 용마 마감에 맞춰 설정하지 못함: {exc_detail(e)}")


# ==============================================================
# 9-2단계) 청구서 세부정보
# ==============================================================
def fill_billing_details(page, country_code: str, allow_missing_account: bool = False) -> bool:
    """운송비 청구 대상=수취인 + FEDEX 고객번호(운송비/관세 2칸). 라벨에 nbsp가 섞여
    '고객번호'로 찾고 FEDEX 여부는 파이썬에서 확인한다(2026-08-25 실측).

    2026-11-24: 영국(GBP)처럼 Address 시트에 수취인 FedEx 번호가 아직 없는 목적지는
    allow_missing_account=True(=확정 안 하는 검토 모드)일 때만 청구 화면을 기본값 그대로
    두고 False를 반환한다 - 사람이 요약 화면에서 청구 대상을 정하고 확정한다."""
    try:
        account = lookup_fedex_account(country_code)
    except ValueError as e:
        if not allow_missing_account:
            raise
        log(f"[FedEx] {country_code} 수취인 FedEx 고객번호 미등록({e}) - 청구 정보는 기본값 유지, "
            f"요약 화면에서 확인 필요")
        return False
    sel = _by_label_for(page, "운송비 청구 대상", which="first")
    if sel is None:
        _save_diag(page, "billing_select")
        raise RuntimeError("'운송비 청구 대상' select를 못 찾음")
    _select_by_text(sel, "수취인")
    log("[FedEx] 운송비 청구 대상: 수취인")
    time.sleep(2)

    filled = 0
    deadline = time.time() + 15
    while time.time() < deadline and not filled:
        lbls = page.locator("xpath=//label[contains(normalize-space(.),'고객번호')]")
        for i in range(lbls.count()):
            try:
                lb = lbls.nth(i)
                if "fedex" not in (lb.inner_text() or "").lower():
                    continue
                fid = lb.get_attribute("for")
                if not fid:
                    continue
                el = page.locator(f"[id='{fid}']").first
                if not el.is_visible() or _value(el):
                    continue
                _type(el, account)
                time.sleep(0.4)
                if _value(el) != account:
                    _type(el, account)
                if _value(el) != account:
                    _save_diag(page, "fedex_account_value")
                    raise RuntimeError(f"FEDEX 고객번호 칸(id={fid}) 값이 {account}로 안 들어감"
                                       f"(실제 {_value(el)!r})")
                el.press("Tab")
                filled += 1
                log(f"  FEDEX 고객번호 기입(id={fid}): {account}")
                time.sleep(0.6)
            except RuntimeError:
                raise
            except Exception:
                continue
        if not filled:
            time.sleep(1.5)
    if not filled:
        _save_diag(page, "fedex_account_field")
        raise RuntimeError("FEDEX 고객번호 입력칸을 못 찾음")
    log(f"[FedEx] FEDEX 고객번호 {filled}칸 기입: {account}")
    return True


# ==============================================================
# 10단계) 요약 보기 / 최종 생성('완료') + 라벨
# ==============================================================
def click_summary(page) -> None:
    btns = _vis(page, "xpath=//button[normalize-space(.)='요약 보기' or normalize-space(.)='요약보기']")
    if not btns.count():
        _save_diag(page, "summary_btn")
        raise RuntimeError("'요약 보기' 버튼을 못 찾음")
    btns.first.evaluate("e => e.click()")
    log("[FedEx] 요약 보기 클릭")
    # '발송물을 검토합니다' + '완료' 버튼이 보일 때까지 확인(누르지는 않는다)
    deadline = time.time() + 30
    while time.time() < deadline:
        if _vis(page, "xpath=//button[normalize-space(.)='완료']").count():
            break
        time.sleep(1)
    time.sleep(1)
    _save_diag(page, "stop_summary")
    has_done = _vis(page, "xpath=//button[normalize-space(.)='완료']").count() > 0
    log(f"[FedEx] 요약 화면 '완료' 버튼 {'확인' if has_done else '못 찾음'}"
        f"{' / 검토 문구 확인' if '검토' in _body_text(page) else ''}")
    if not has_done:
        raise RuntimeError("요약 보기 후 '완료' 버튼이 보이지 않음(요약 화면 진입 실패 추정)")


def confirm_shipment_and_capture_label(page, to_number: str, country_code: str,
                                       timeout: float = 240.0) -> dict:
    """요약 화면의 '완료'를 눌러 **발송물을 실제로 생성**하고 라벨 PDF/Tracking을 확보한다.
    되돌릴 수 없는 지점이라 실패해도 다시 누르지 않는다. **지금 탭만** 본다(다른 탭의 숫자를
    AWB로 집은 2026-08-27 사고)."""
    os.makedirs(LABEL_FOLDER_PATH, exist_ok=True)
    btns = _vis(page, "xpath=//button[normalize-space(.)='완료']")
    if not btns.count():
        _save_diag(page, "confirm_button")
        raise RuntimeError("요약 화면에서 '완료' 버튼을 못 찾음")
    log("[FedEx] === 최종 '완료' 클릭 - 발송물을 실제로 생성합니다 ===")
    btns.first.evaluate("e => e.click()")

    deadline = time.time() + timeout
    body = ""
    while time.time() < deadline:
        body = _body_text(page)
        if "발송물 생성 성공" in body:
            break
        time.sleep(3)
    else:
        _save_diag(page, "after_confirm_no_success")
        raise RuntimeError("'발송물 생성 성공' 화면을 확인 못 함 - 생성 여부를 FedEx 화면에서 직접 "
                           "확인하세요(중복 생성 방지를 위해 자동 재시도하지 않습니다)")
    _save_diag(page, "after_confirm")

    m = re.search(r"배송 조회 ID\s*\n\s*(\d{10,14})", body)
    tracking = m.group(1) if m else None
    m2 = re.search(r"픽업 ID\s*\n\s*(\S+)", body)
    pickup_id = m2.group(1) if m2 else None
    if not tracking:
        _save_diag(page, "no_tracking_on_success")
        raise RuntimeError("생성은 됐는데 '배송 조회 ID'를 못 읽었습니다 - 화면에서 확인 후 track 모드로 기입하세요")
    log(f"[FedEx] 발송물 생성 성공: AWB {tracking}" + (f", 픽업 ID {pickup_id}" if pickup_id else " (픽업 ID 없음)"))

    # 라벨: 화면 하단의 큰 '다운로드' **button**(같은 문구의 <a>도 있음 - 2026-08-27 실측)
    label_path = None
    dl = _vis(page, "xpath=//button[normalize-space(.)='다운로드']")
    if not dl.count():
        log("  [경고] 라벨 '다운로드' 버튼을 못 찾음")
        _save_diag(page, "label_download_btn")
    else:
        try:
            with page.expect_download(timeout=90_000) as info:
                dl.nth(dl.count() - 1).evaluate("e => e.click()")
            log("[FedEx] 라벨 '다운로드' 클릭")
            label_path = os.path.join(LABEL_FOLDER_PATH,
                                      f"FedEx Label KRP-{country_code} {to_number} {tracking}.pdf")
            info.value.save_as(label_path)
            with open(label_path, "rb") as fh:
                if not fh.read(5).startswith(b"%PDF"):
                    log("  [경고] 받은 라벨 파일이 PDF 형식이 아님 - 직접 확인 필요")
            log(f"[FedEx] 라벨 보관: {os.path.basename(label_path)}")
        except Exception as e:
            label_path = None
            log(f"  [경고] 라벨 PDF를 자동으로 못 받았습니다({exc_detail(e)}) - FedEx 화면에서 직접 내려받아야 합니다")
            _save_diag(page, "label_download_fail")
    return {"tracking": tracking, "label_path": label_path, "pickup_id": pickup_id}


# ==============================================================
# 11단계) Tracking 후처리 (수출신고실적 + SharePoint Tracking/Status + 오라클)
# ==============================================================
# DHL Playwright판과 같은 REST 기입(필드 자리에 **내부 필드명**: Tracking=TrackingNumber, Status=Status).
_SP_FIELD_WRITE_JS = r"""async ([TO, VAL, site, listTitle, F]) => {
  const L = "getbytitle('" + listTitle + "')";
  const H = {'Accept': 'application/json;odata=nometadata'};
  try {
    const q = site + '/_api/web/lists/' + L + "/items?$select=Id,TO_x0023_," + F +
              "&$filter=TO_x0023_%20eq%20" + TO;
    const items = ((await (await fetch(q, {headers: H})).json()).value || []);
    const writes = [];
    if (items.length) {
      const digest = (await (await fetch(site + '/_api/contextinfo', {method: 'POST', headers: H})).json()).FormDigestValue;
      for (const it of items) {
        if (String(it[F] || '') === String(VAL)) { writes.push({Id: it.Id, status: 'skip'}); continue; }
        // TrackingNumber는 Number형 컬럼(2026-11-10 조회: 878834201777.0) - Selenium판처럼 숫자로 보낸다
        const body = {}; body[F] = (typeof it[F] === 'number' || (F === 'TrackingNumber' && /^\d+$/.test(String(VAL)))) ? Number(VAL) : VAL;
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


def _write_sp_field(page, to_number: str, value: str, field: str, label: str) -> None:
    """APAC Stock Movements에서 이 TO의 **모든 행**에 한 필드를 기입하고 재조회로 확인한다
    (빈 응답 'Unexpected end of JSON' 등은 새로 로드해 최대 3회 - 같은 값이면 skip이라 재시도 안전)."""
    sp = page.context.new_page()
    try:
        sp.goto(SHAREPOINT_STOCK_MOVEMENTS_URL, wait_until="domcontentloaded", timeout=60_000)
        time.sleep(6)
        raw = None
        for attempt in range(3):
            raw = sp.evaluate(_SP_FIELD_WRITE_JS, [str(to_number), str(value), SHAREPOINT_SITE_PATH,
                                                   SHAREPOINT_LIST_TITLE, field])
            if isinstance(raw, str) and raw.startswith("ERR: ") and attempt < 2:
                log(f"[SharePoint] {label} 기입 응답 이상({raw[5:]}) - 새로 로드 후 재시도 {attempt + 2}/3")
                sp.reload(wait_until="domcontentloaded")
                time.sleep(8)
                continue
            break
        if isinstance(raw, str) and raw.startswith("ERR: "):
            raise RuntimeError(f"SharePoint {label} 기입 실패: {raw[5:]}")
        data = json.loads(raw)
        after, writes = data.get("after", []), data.get("writes", [])
        bad = [w for w in writes if isinstance(w.get("status"), int) and w["status"] >= 400]
        log(f"[SharePoint] TO {to_number} 항목 {len(after)}개, 필드={data.get('field')}, 기입 결과: {writes}")
        if not after:
            raise RuntimeError(f"SharePoint에서 TO {to_number} 항목을 못 찾음")
        if bad:
            raise RuntimeError(f"SharePoint {label} 기입 실패한 행 있음: {bad}")
        ok = [x for x in after if str(x.get("V") or "") == str(value)]
        if len(ok) < len(after):
            raise RuntimeError(f"SharePoint TO {to_number}: {len(after)}개 중 {len(ok)}개만 "
                               f"{label}={value} 확인됨 (재조회: {after})")
        log(f"[SharePoint] TO {to_number} {len(ok)}/{len(after)}행 {label}={value} 기입 확인")
    finally:
        try:
            sp.close()
        except Exception:
            pass


def write_tracking_to_sharepoint(page, to_number: str, tracking_no: str) -> None:
    _write_sp_field(page, to_number, tracking_no, "TrackingNumber", "Tracking")


def write_status_to_sharepoint(page, to_number: str, status: str = SHAREPOINT_SHIPPED_STATUS) -> None:
    _write_sp_field(page, to_number, status, "Status", "Status")


def update_tracking_number(to_number: str, tracking_no: str) -> None:
    """Selenium판 update_tracking_number와 같은 순서: 수출신고실적 B/L -> SharePoint Tracking ->
    (Tracking 성공 뒤에만) Status=Shipped -> WAY/RMA면 오라클 Manage Shipments Tracking #."""
    tracking_no = str(tracking_no).strip().upper()
    # 2026-11-24: 영국(GBP)은 Lewis가 TNT/UPS로 collection - UPS는 "1Z..." 영숫자라 허용.
    if not (tracking_no.isdigit() or re.fullmatch(r"1Z[0-9A-Z]{16}", tracking_no)):
        raise ValueError(f"Tracking 번호 형식이 아님: {tracking_no!r}")
    _, way_shipment_nos = update_export_declaration_bl(to_number, tracking_no)

    page = get_fedex_page()
    try:
        write_tracking_to_sharepoint(page, to_number, tracking_no)
        write_status_to_sharepoint(page, to_number)
    finally:
        try:
            page.close()
        except Exception:
            pass
    log(f"[완료] TO {to_number} Tracking {tracking_no} 후처리 끝 (SharePoint Tracking+Status=Shipped, 수출신고실적)")
    _alert_fail_recovered(
        f"fedex_tracking:{to_number}", f"[FedEx] TO {to_number} Tracking 기입 복구 완료",
        f"Tracking: {tracking_no} - SharePoint Tracking+Status=Shipped, 수출신고실적 기입 성공")

    for shipment_no in sorted(way_shipment_nos):
        try:
            # 2026-12-01: Selenium판 oracle_shipment_tracking -> Playwright판(같은 FedEx 전용 Edge 9336)
            from oracle_shipment_tracking_playwright import write_tracking_number_to_oracle_shipment
            write_tracking_number_to_oracle_shipment(shipment_no, tracking_no, browser=_fedex_browser())
            log(f"[완료] Shipment {shipment_no}: 오라클 Manage Shipments Tracking # 기입")
        except Exception as e:
            log(f"[경고] Shipment {shipment_no}: 오라클 Tracking # 기입 실패({exc_detail(e)}) - "
                f"SharePoint/엑셀은 이미 반영됨, 오라클은 수동 확인 필요")
            send_alert(
                f"[확인 필요] TO {to_number} Shipment {shipment_no} - 오라클 Tracking # 기입 실패",
                f"TO: {to_number}\nShipment: {shipment_no}\nAWB: {tracking_no}\n\n{exc_detail(e)}\n\n"
                f"SharePoint/수출신고실적 B/L번호는 이미 기입됐습니다. 오라클 Manage Shipments에서 "
                f"이 Shipment의 Tracking # 필드만 수동으로 확인/기입해주세요.")


# ==============================================================
# 파이프라인 + CLI
# ==============================================================
def arrange_fedex_pickup(country_code: str, packages: list[dict], *,
                         to_number: str | None = None, ci_pdf_path=None,
                         stop_at: str | None = None, confirm: bool = False,
                         pickup_mode: str = "reserve",
                         is_rma: bool = False) -> dict | None:
    """Selenium판과 같은 인터페이스. confirm=False면 '요약 보기'까지만(완료는 안 누름).
    stop_at: login/shipnow/address/package/service/contents/pickup/billing, 또는 'summary'
    (요약 보기까지 누르고 알림 없이 정지 - 시험용)."""
    country_code = normalize_country_code(country_code)
    if ci_pdf_path is None:
        ci_paths: list[str] = []
    elif isinstance(ci_pdf_path, str):
        ci_paths = [ci_pdf_path]
    else:
        ci_paths = list(ci_pdf_path)
    decl_warnings: list[str] = []
    if not packages and stop_at not in ("login", "shipnow", "address"):
        raise ValueError("박스 제원(packages)이 비어 있습니다 - 용마 회신 파싱 결과나 "
                         "--boxes로 실제 무게/치수를 넣어야 합니다")
    contact = None
    page = get_fedex_page()
    try:
        page = open_and_login(page)
        if stop_at == "login":
            _save_diag(page, "stop_login"); log("[FedEx] stop_at=login - 여기서 종료"); return None
        goto_ship_now(page)
        if stop_at == "shipnow":
            _save_diag(page, "stop_shipnow"); log("[FedEx] stop_at=shipnow - 여기서 종료"); return None
        contact = select_recipient_from_address_book(page, country_code)
        if stop_at == "address":
            _save_diag(page, "stop_address"); log("[FedEx] stop_at=address - 여기서 종료"); return None
        choose_own_packaging_and_fill_packages(page, packages)
        if stop_at == "package":
            _save_diag(page, "stop_package"); log("[FedEx] stop_at=package - 여기서 종료"); return None
        _click_next(page)   # 패키지 세부정보 -> 서비스
        select_ship_date_and_service(page, cheapest=is_rma)
        if stop_at == "service":
            _save_diag(page, "stop_service"); log("[FedEx] stop_at=service - 여기서 종료"); return None

        if not to_number:
            raise ValueError("8단계(CI 값 조회)에는 to_number가 필요합니다 (--to)")
        if not ci_paths:
            hits = sorted(glob.glob(os.path.join(CI_FOLDER_PATH, f"KRP-{country_code} *.pdf")),
                          key=os.path.getmtime)
            if not hits:
                raise FileNotFoundError(f"CI 폴더에 KRP-{country_code} PDF가 없음 - --ci로 경로를 지정하세요")
            ci_paths = [hits[-1]]
            log(f"[정보] --ci 미지정 - CI 폴더 최신 파일 사용: {os.path.basename(ci_paths[0])}")
        ci_rows = parse_ci_pdf_items(ci_paths)
        decl_warnings = crosscheck_export_declaration(to_number, ci_rows)
        _click_next(page)   # 서비스 -> 서비스 옵션
        if _is_us_destination(country_code, is_rma):
            # 2026-12-01 본사 Dale Carr 지시: 미국행은 BSO 체크 + MOL Logistics 통관
            set_us_customs_broker(page)
        if stop_at == "options":
            _save_diag(page, "stop_options"); log("[FedEx] stop_at=options - 여기서 종료"); return None
        _click_next(page)   # 서비스 옵션 -> 패키지 내용물
        fill_package_contents(page, ci_rows, ci_paths, packages, is_rma=is_rma)
        if stop_at == "contents":
            _save_diag(page, "stop_contents"); log("[FedEx] stop_at=contents - 여기서 종료"); return None
        _click_next(page)   # 패키지 내용물 -> 픽업/방문 접수
        select_pickup_reservation(page, mode=pickup_mode)
        if stop_at == "pickup":
            _save_diag(page, "stop_pickup"); log("[FedEx] stop_at=pickup - 여기서 종료"); return None
        _click_next(page)   # 픽업 -> 알림(건너뜀)
        _click_next(page)   # 알림 -> 청구서 세부정보
        billing_ok = fill_billing_details(page, country_code, allow_missing_account=not confirm)
        if stop_at == "billing":
            _save_diag(page, "stop_billing"); log("[FedEx] stop_at=billing - 여기서 종료"); return None
        click_summary(page)
        if stop_at == "summary":
            log("[FedEx] stop_at=summary - 요약 화면에서 정지('완료'는 누르지 않음, 알림 없음)")
            return {"summary_reached": True, "decl_warnings": decl_warnings, "contact": contact}

        if confirm:
            result = confirm_shipment_and_capture_label(page, to_number, country_code)
            result["decl_warnings"] = decl_warnings
            result["packages"] = packages
            result["contact"] = contact
            log(f"[FedEx] {country_code} TO {to_number} 발송물 생성 완료 "
                f"(Tracking {result.get('tracking') or '미확인'}, 라벨 {result.get('label_path')})")
            if decl_warnings:
                send_alert(f"[FedEx] TO {to_number} 수출신고실적이 CI와 다릅니다",
                           "FedEx에는 CI 값을 넣었습니다. 실적을 확인해주세요:\n  - " + "\n  - ".join(decl_warnings))
            try:
                page.close()
            except Exception:
                pass
            return result
        send_alert(
            f"[FedEx] {country_code} 픽업 예약 사전입력 완료 - 요약 확인 후 확정해주세요",
            f"TO: {to_number}\n국가: {country_code}\n"
            f"받는 사람: {(contact or {}).get('search_name', '(확인 필요)')}\n"
            f"박스: {json.dumps(packages, ensure_ascii=False)}\n"
            + ("" if billing_ok else
               f"\n[확인 필요] {country_code} 수취인 FedEx 고객번호가 Address 시트에 없어 청구 대상은 "
               f"FedEx 기본값 그대로입니다 - 요약 화면에서 운송비 청구 대상을 확인해주세요.\n")
            + (("\n[확인 필요] 수출신고실적이 CI와 다릅니다(FedEx에는 CI 값을 넣었습니다):\n  - "
                + "\n  - ".join(decl_warnings) + "\n") if decl_warnings else "")
            + "\n브라우저의 FedEx 요약 화면에서 내용을 확인하고 최종 생성을 진행해주세요.\n"
            f"라벨이 나오면:\n"
            f"  1) python fedex_ship_watcher.py label {to_number} --label <라벨PDF> [--send]\n"
            f"  2) python fedex_ship_watcher_playwright.py track {to_number} <Tracking번호>")
        return None
    except Exception:
        # 실패 시 탭을 남겨 사람이 이어서 하거나 상태를 볼 수 있게 한다(2026-08-27).
        log("[정보] 실패로 종료 - 확인할 수 있게 FedEx 탭은 닫지 않고 남겨둡니다")
        raise


def _post_confirm_followups(to_number: str, country_code: str, result: dict, *, send_mail: bool) -> None:
    """발송물 생성 후: 용마 답장에 라벨 첨부(+발송) -> Tracking 후처리(실적 B/L, SharePoint
    Tracking+Status=Shipped, 오라클). 각 단계는 앞 단계 실패와 무관하게 최대한 진행한다."""
    label = result.get("label_path")
    tracking = result.get("tracking")
    if label:
        try:
            send_label_to_yongma_draft(to_number, label, send=send_mail)
        except Exception as e:
            log(f"[경고] 용마 답장 라벨 첨부 실패(수동 처리 필요): {exc_detail(e)}")
            send_alert(f"[FedEx] TO {to_number} 용마 답장 라벨 첨부 실패", f"라벨: {label}\n{e}")
    else:
        log("[경고] 라벨 파일이 없어 용마 답장 첨부를 건너뜁니다")
    if tracking:
        try:
            update_tracking_number(to_number, tracking)
        except Exception as e:
            log(f"[경고] Tracking 후처리 실패(수동 처리 필요): {exc_detail(e)}")
            send_alert(f"[FedEx] TO {to_number} Tracking 기입 실패",
                       f"Tracking: {tracking}\n{e}\n\n"
                       f"수동: python fedex_ship_watcher_playwright.py track {to_number} {tracking}")
            _alert_fail_mark(f"fedex_tracking:{to_number}", f"TO {to_number} Tracking 기입 실패: {e}")
    else:
        log("[경고] Tracking 번호가 없어 SharePoint/실적 기입을 건너뜁니다")


def main():
    ap = argparse.ArgumentParser(description="FedEx 픽업 어레인지 자동화(Playwright판)")
    ap.add_argument("mode", choices=["login", "ship", "track"])
    ap.add_argument("arg", nargs="?", help="국가코드(login/ship), TO번호(track)")
    ap.add_argument("arg2", nargs="?", help="FedEx Tracking 번호(track 모드)")
    ap.add_argument("--boxes")
    ap.add_argument("--to")
    ap.add_argument("--ci", action="append")
    ap.add_argument("--no-send", dest="no_send", action="store_true")
    ap.add_argument("--no-pickup", dest="no_pickup", action="store_true")
    ap.add_argument("--rma", action="store_true", help="발송 용도 '수리 및 반환'")
    ap.add_argument("--confirm", action="store_true",
                    help="요약 확인 후 **최종 '완료'까지 눌러 실제 발송물을 생성**(되돌릴 수 없음)")
    ap.add_argument("--stop", choices=["login", "shipnow", "address", "package", "service",
                                       "options", "contents", "pickup", "billing", "summary"])
    args = ap.parse_args()
    if args.mode == "track" and not (args.arg and args.arg2):
        ap.error("사용법: fedex_ship_watcher_playwright.py track <TO번호> <Tracking번호>")

    lock = _acquire_singleton_lock()
    if lock is None:
        log("이미 다른 인스턴스가 실행 중 - 종료")
        return
    log(f"===== fedex_ship_watcher(Playwright) 시작 (mode={args.mode}) =====")
    try:
        if args.mode == "login":
            arrange_fedex_pickup(args.arg or "ILH", [], stop_at="login")
        elif args.mode == "track":
            update_tracking_number(args.arg, args.arg2)
        else:
            if not args.arg:
                ap.error("ship 모드에는 국가코드가 필요합니다 (예: ship CHP)")
            packages = _resolve_packages(args)
            result = arrange_fedex_pickup(
                args.arg, packages, to_number=args.to, ci_pdf_path=args.ci,
                stop_at=args.stop, confirm=args.confirm and not args.stop,
                pickup_mode=("label_only" if args.no_pickup else "reserve"), is_rma=args.rma) or {}
            log(f"[FedEx] 결과: { {k: v for k, v in result.items() if k != 'contact'} }")
            if args.confirm and not args.stop:
                # 2026-11-24 사용자 지적("rebalance to US 왜 첨부해서 메일 안보냄 용마한테
                # 보내면서 해야지"): 자동 경로(rebalance_watcher._start_fedex_arrangement)는
                # 라벨이 나오면 본사(Bob/Tamara) 메일을 용마 메일과 같이 보내는데, 이 수동
                # 재실행 경로엔 그 호출이 없어 다음 정기 회차까지 밀렸다(TO 8029541/8029526).
                # 자동 경로와 같은 순서로 본사 메일 먼저, 그다음 용마/기록 후처리.
                if not args.no_send and result.get("label_path"):
                    try:
                        import rebalance_watcher_playwright as _rw
                        _rw.process_hq_docs_pending()
                    except Exception as e:
                        log(f"[경고] 본사 선적서류 메일 발송 실패(다음 정기 회차가 재시도): {e}")
                _post_confirm_followups(args.to, args.arg, result, send_mail=not args.no_send)
    except Exception as e:
        import traceback
        log(f"[에러] {e}\n{traceback.format_exc()}")
        if args.stop is None:
            send_alert("[FedEx] 픽업 자동화 실행 에러(Playwright판)", f"{e}\n\n{traceback.format_exc()}")
    finally:
        try:
            lock.close()
        except Exception:
            pass
    log("===== fedex_ship_watcher(Playwright) 종료 =====")


if __name__ == "__main__":
    main()
