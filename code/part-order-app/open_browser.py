"""ServiceMax 자동화용 브라우저를 띄운다 (회사 SSO 세션이 살아있으면 자동 로그인).

2026-12-08~: Edge는 독립 프로세스로 뜬다 - 이 스크립트는 자동 로그인 후 바로 끝나고, 브라우저는 그대로 남는다.

로그인 정보(비밀번호 등)는 이 스크립트가 절대 입력/열람하지 않는다 - 회사 SSO(Azure AD)가
Windows 로그인 세션으로 이미 인증돼 있어서, 계정 선택 화면에 뜨는 계정 타일을 클릭하는 것만으로
로그인이 끝난다(비밀번호 입력 단계 자체가 없음). 이 타일 클릭 외의 경우(다른 계정 로그인,
비밀번호 입력 요구 등)는 자동화하지 않고 사용자에게 맡긴다.

로그인 후, 별도 스크립트(inspect_page.py)가 동일 브라우저에
remote-debugging-port로 접속해 현재 화면을 스크린샷으로 확인한다.
"""

import os
import time

from playwright.sync_api import sync_playwright

import local_config
import paths

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# 스크립트 폴더가 OneDrive로 옮겨가도 프로필(74MB, 잠긴 파일)은 로컬에 둔다
PROFILE_DIR = paths.browser_profile("browser_profile")
DEBUG_PORT = 9222
START_URL = "https://candelamedical.my.salesforce.com"
SSO_ACCOUNT_HINT = local_config.load()["sso_hint"]


def try_auto_login(page):
    """Azure AD 계정 선택 화면이면 Windows 연결된 계정 타일을 클릭해 로그인을 완료한다.
    이미 로그인돼 있거나(바로 salesforce.com으로 감) 계정 타일이 안 보이면(비밀번호 입력
    요구 등 다른 상황) 아무것도 하지 않고 사용자 수동 로그인에 맡긴다."""
    try:
        page.wait_for_load_state("load", timeout=15000)
    except Exception:
        pass
    page.wait_for_timeout(1500)

    if "salesforce.com" in page.url:
        print("이미 로그인된 세션입니다.", flush=True)
        return True

    tile = page.get_by_text(SSO_ACCOUNT_HINT, exact=False)
    if tile.count() == 0:
        print("자동 로그인 가능한 계정 타일을 찾지 못했습니다 - 직접 로그인해주세요.", flush=True)
        return False

    tile.first.click()
    try:
        page.wait_for_load_state("load", timeout=15000)
    except Exception:
        pass
    page.wait_for_timeout(1500)

    if "salesforce.com" in page.url:
        print("SSO 자동 로그인 완료.", flush=True)
        return True

    print(f"계정 타일을 클릭했지만 아직 Salesforce로 넘어오지 못했습니다 (현재 URL: {page.url}) - 직접 확인해주세요.", flush=True)
    return False


# 2026-12-08 (FSE PO 00616519): 예전엔 launch_persistent_context로 띄워서 브라우저가 이 스크립트(Playwright
# 드라이버)에 "소유"됐다. 그래서 (1) 이 스크립트의 탭이 다른 자동화의 탭 정리로 닫히거나 (2) 6시간 대기가 끝나거나
# (3) 이 프로세스/드라이버가 죽으면 SF 브라우저 전체가 같이 꺼졌고, 붙어 있던 FSE PO 스캔 등이 TargetClosed로 실패했다
# (12/8 10:05, 11:00 두 번). 이제 Edge를 독립 프로세스로 띄우고, 자동 로그인할 때만 CDP로 잠깐 붙었다 떨어진다.
# 플래그는 예전 Playwright 기동 때와 같게(쿠키 저장 방식 password-store=basic 등) 유지해 기존 세션을 그대로 쓴다.
EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]
EDGE_ARGS = [
    "--no-first-run", "--no-default-browser-check", "--disable-default-apps",
    "--disable-background-timer-throttling", "--disable-backgrounding-occluded-windows",
    "--disable-renderer-backgrounding", "--disable-back-forward-cache", "--disable-hang-monitor",
    "--disable-popup-blocking", "--disable-prompt-on-repost", "--disable-extensions",
    "--disable-sync", "--disable-search-engine-choice-screen", "--disable-infobars",
    "--password-store=basic", "--use-mock-keychain", "--hide-crash-restore-bubble",
    "--disable-features=Translate,msForceBrowserSignIn,DestroyProfileOnBrowserClose,LensOverlay",
]


def _cdp_alive():
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{DEBUG_PORT}/json/version", timeout=3):
            return True
    except Exception:
        return False


def _launch_edge_detached():
    import subprocess
    edge = next((e for e in EDGE_CANDIDATES if os.path.exists(e)), None)
    if not edge:
        raise RuntimeError("msedge.exe를 못 찾음")
    cmd = [edge, f"--remote-debugging-port={DEBUG_PORT}", f"--user-data-dir={PROFILE_DIR}",
           "--window-position=0,0", "--start-maximized", *EDGE_ARGS, START_URL]
    subprocess.Popen(cmd, creationflags=0x00000008 | 0x00000200,   # DETACHED | NEW_PROCESS_GROUP
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                     close_fds=True)
    for _ in range(60):
        time.sleep(1)
        if _cdp_alive():
            return True
    return False


def main():
    if not _cdp_alive():
        if not _launch_edge_detached():
            print(f"브라우저가 60초 안에 안 열림 (디버그 포트: {DEBUG_PORT})", flush=True)
            return
        time.sleep(2)
    print(f"브라우저 열림. (디버그 포트: {DEBUG_PORT})", flush=True)
    # 자동 로그인만 하고 연결을 끊는다(p.stop()은 연결만 끊고 브라우저는 그대로 둔다)
    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(f"http://127.0.0.1:{DEBUG_PORT}", timeout=30000)
        ctx = browser.contexts[0] if browser.contexts else browser.new_context()
        page = None
        for pg in ctx.pages:
            if "salesforce.com" in pg.url or "microsoftonline" in pg.url or pg.url == "about:blank":
                page = pg
                break
        if page is None:
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
        if page.url == "about:blank":
            page.goto(START_URL)
        try_auto_login(page)
    print("브라우저는 이 창과 무관하게 계속 떠 있습니다(이 창은 닫혀도 됨).", flush=True)


if __name__ == "__main__":
    main()
