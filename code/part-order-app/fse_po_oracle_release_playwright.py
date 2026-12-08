# -*- coding: utf-8 -*-
"""FSE PO 오라클 릴리즈 - Playwright판 (2026-12-01 fse_po_oracle_release.py에서 이관).

동작/출력은 Selenium판과 같다: Oracle Order Number 1건을 Transfer order로 SP release,
backorder가 나오면 FG 1회 더(FG는 재시도 없음), backorder가 남으면 Manage Shipment Lines를
읽어 품목을 특정한다. 결과 JSON 형식(status/rules/final_backordered_lines/shipment_lines)도 동일.
락(로그인 1개 + 릴리즈 슬롯 2개), --warmup, --verify, 절전 에러 페이지 감지, 재로그인 직후 홈 재진입도 동일.

바뀐 점:
  - Create Pick Wave~Release Now는 rebalance_watcher_playwright(매일 Rebalance가 쓰는 코드)의 함수를 쓴다.
    Order 칸은 Tab 대신 빈 곳 마우스 클릭(2026-11-10 사용자 확인 방식)이다.
  - 건마다 **새 창**을 연다(CDP Target.createTarget newWindow) - 2건 동시 처리 때 뒤쪽 탭이
    hidden이 되어 입력이 씹히던 문제(2026-11-23)를 Selenium판과 같은 방식으로 피한다.

  python fse_po_oracle_release_playwright.py <oracle_order_no> <out_json_path> [--verify]
  python fse_po_oracle_release_playwright.py --warmup <out_json_path>
"""
import json
import os
import re
import sys
import time

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, next(
    (d for d in (os.environ.get("PART_ORDER_DIR"),
                 os.path.join(os.path.dirname(_HERE), "part_order_backup"),
                 r"C:\mcp\import_mcp\part_order_backup") if d and os.path.isdir(d)),
    r"C:\mcp\import_mcp\part_order_backup"))
import paths                                                        # noqa: E402

sys.path.insert(0, paths.PICK_DIR)
sys.path.insert(0, paths.REBALANCE_DIR)

order_no = sys.argv[1]
out_path = sys.argv[2]
VERIFY_ONLY = len(sys.argv) > 3 and sys.argv[3] == "--verify"
MAX_ATTEMPTS = 4

import rebalance_watcher_playwright as rw                          # noqa: E402
import icbl_ci_watcher_playwright as _icp                           # noqa: E402
# import 시 rebalance_watcher로 잡힌 owner를 FSE 전용 Edge(9342)로 덮어쓴다(Selenium판과 동일).
rw.set_edge_owner("fse_po_release")
By = _icp.By

_SLOT_LOCK_PATHS = [os.path.join(_HERE, "_fse_po_oracle_release.lock"),
                    os.path.join(_HERE, "_fse_po_oracle_release_2.lock")]
_LOGIN_LOCK_PATH = os.path.join(_HERE, "_fse_po_oracle_login.lock")
_INPUT_LOCK_PATH = os.path.join(_HERE, "_fse_po_oracle_input.lock")
INPUT_LOCK_WAIT_SEC = 300
INPUT_LOCK_ENABLED = False   # 건마다 새 창이라 입력 락은 끔(Selenium판 2026-11-23과 동일)


def _try_lock(path):
    import msvcrt
    f = open(path, "a+")
    try:
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


def _release_fse_lock(f):
    if f is None:
        return
    import msvcrt
    try:
        f.seek(0)
        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
        f.close()
    except Exception as e:
        print("락 해제 경고(무시):", e)


def _wait_lock(lock_paths, wait_sec):
    deadline = time.time() + wait_sec
    while True:
        for i, pth in enumerate(lock_paths):
            f = _try_lock(pth)
            if f is not None:
                return f, i
        if time.time() >= deadline:
            return None, None
        time.sleep(2)


def _other_slot_busy(my_idx):
    for i, pth in enumerate(_SLOT_LOCK_PATHS):
        if i == my_idx:
            continue
        f = _try_lock(pth)
        if f is None:
            return True
        _release_fse_lock(f)
    return False


def _flog(msg):
    print(msg)
    try:
        rw.log(f"  [FSE {order_no}] {msg}")
    except Exception:
        pass


def _open_oracle_window(background=False):
    """FSE 전용 Edge에 **새 창**을 열어 오라클 홈으로 간다(2건 동시 처리 시 hidden 탭 방지).
    background=True(--keepalive)면 창 대신 포커스를 뺏지 않는 백그라운드 탭으로 연다."""
    browser = _icp._pw_browser()
    ctx = browser.contexts[0]
    page = None
    try:
        cdp = browser.new_browser_cdp_session()
        target = ({"url": "about:blank", "background": True} if background
                  else {"url": "about:blank", "newWindow": True})
        with ctx.expect_page(timeout=30_000) as pi:
            cdp.send("Target.createTarget", target)
        page = pi.value
    except Exception as e:
        _flog(f"새 창 열기 실패({type(e).__name__}: {e}) - 탭으로 대체")
        page = ctx.new_page()
    page.goto(rw.ORACLE_HOME_URL, wait_until="commit", timeout=30_000)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=10_000)
    except Exception:
        pass
    return _icp._apply_driver_timeouts(page)


out = {"oracle_no": order_no, "rules": {}, "engine": "playwright"}
# 2026-12-02: --keepalive = PO가 없는 스캔 회차에 오라클 세션이 끊기지 않게(약 30~40분 무활동이면
# 끊겨 다음 PO가 SSO 재로그인 30초를 물었다) 백그라운드 탭으로 홈을 열어 로그인 확인만 하고 닫는다.
# 동작은 워밍업과 같고(로그인 락만 사용), FSE Edge가 꺼져 있으면 띄우지 않고 그냥 끝낸다.
KEEPALIVE = order_no == "--keepalive"
WARMUP = order_no == "--warmup" or KEEPALIVE
LOCK_WAIT_SEC = 600


class _WarmupDone(Exception):
    pass


slot_lock, slot_idx = None, None
login_lock = None
if WARMUP:
    login_lock = _try_lock(_LOGIN_LOCK_PATH)
    if login_lock is None:
        print("워밍업 생략: 다른 FSE PO 프로세스가 오라클 로그인 확인 중")
        sys.exit(0)
else:
    slot_lock, slot_idx = _wait_lock(_SLOT_LOCK_PATHS, LOCK_WAIT_SEC)
    if slot_lock is not None:
        login_lock, _ = _wait_lock([_LOGIN_LOCK_PATH], LOCK_WAIT_SEC)
    if slot_lock is None or login_lock is None:
        _release_fse_lock(slot_lock)
        out["status"] = "busy"
        out["msg"] = "다른 FSE PO 릴리즈 2건이 실행 중 - 잠시 후 재시도"
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=2)
        print(json.dumps(out, ensure_ascii=False))
        sys.exit(0)
    print(f"릴리즈 슬롯 {slot_idx + 1}/2 확보")

driver = None
try:
    _t0 = time.time()
    can_restart = not _other_slot_busy(slot_idx if slot_idx is not None else -1)
    if KEEPALIVE:
        import socket
        try:
            socket.create_connection(("127.0.0.1", 9342), timeout=2).close()
        except OSError:
            print("세션 유지 생략: FSE 전용 Edge(9342)가 꺼져 있음")
            raise _WarmupDone()
    else:
        try:
            rw.ensure_edge_running()
        except Exception as e:
            print("Edge 확인 경고(무시):", e)

    driver = _open_oracle_window(background=KEEPALIVE)
    _flog(f"Edge 붙기+오라클 홈 열기(새 창) {time.time() - _t0:.0f}초")

    # 2026-10-29: PC 절전 후 "Your computer went to sleep(ERR_NETWORK_IO_SUSPENDED)" 페이지가 남아
    # 로그인 체크는 통과하고 메뉴만 못 찾던 문제 -> 보이면 전용 Edge 재시작.
    def _sleep_error_page(drv):
        try:
            t = drv.evaluate("() => document.body ? document.body.innerText.slice(0, 500) : ''") or ""
        except Exception:
            return False
        return "ERR_NETWORK_IO_SUSPENDED" in t or "went to sleep" in t

    if _sleep_error_page(driver):
        if can_restart:
            _flog("[복구] 절전 에러 페이지(ERR_NETWORK_IO_SUSPENDED) 감지 -> 전용 Edge 재시작")
            rw.close_driver(driver)
            rw._restart_browser_and_login()
            driver = _open_oracle_window()
        else:
            _flog("[복구] 절전 에러 페이지 감지 - 다른 슬롯 작업 중이라 재시작 대신 새로고침")
            driver.goto(rw.ORACLE_HOME_URL, wait_until="commit")

    _t1 = time.time()
    ok, driver = rw.recover_oracle_login(driver, _flog, open_driver=_open_oracle_window,
                                         allow_restart=can_restart)
    _flog(f"오라클 로그인 상태: {ok} (로그인 확인 {time.time() - _t1:.0f}초, 누적 {time.time() - _t0:.0f}초)")
    # 2026-12-02: 워밍업/세션유지에서 '로그인됨'이 빨리(4초) 나와도, 세션이 실제론 만료돼
    # 홈이 잠깐 떴다가 몇 초 뒤 로그인 페이지로 넘어가는 경우가 있었다(12:00:39 워밍업 OK ->
    # 8초 뒤 릴리즈 창에서 SSO 재로그인 30초). 백그라운드일 때 홈을 load까지 다시 열어 재확인하고,
    # 끊겼으면 여기서 재로그인해 둔다(SF 조회와 병렬이라 본 처리 시간에 안 걸림).
    if ok and WARMUP and time.time() - _t1 <= 8:
        try:
            driver.goto(rw.ORACLE_HOME_URL, wait_until="load", timeout=30_000)
        except Exception as e:
            _flog(f"재확인용 홈 재진입 중 예외(계속): {type(e).__name__}: {e}")
        time.sleep(3)
        if not _icp.oracle_is_logged_in(driver):
            _t2 = time.time()
            ok, driver = rw.recover_oracle_login(driver, _flog, open_driver=_open_oracle_window,
                                                 allow_restart=False)
            _flog(f"재확인에서 세션 만료 발견 -> 재로그인 {ok} ({time.time() - _t2:.0f}초)")
        else:
            _flog("재확인: 세션 유효")
    if ok and not WARMUP and time.time() - _t1 > 8:
        try:
            driver.goto(rw.ORACLE_HOME_URL, wait_until="commit")
            time.sleep(4)
            _flog("재로그인 직후라 오라클 홈 다시 열고 진행")
        except Exception as e:
            _flog(f"홈 재진입 경고(무시): {type(e).__name__}: {e}")
    _release_fse_lock(login_lock)
    login_lock = None
    if WARMUP:
        raise _WarmupDone()
    if not ok:
        raise RuntimeError("오라클 로그인 복구 실패")
    # 2026-12-02: 여기 있던 고정 3초 대기 제거 - 다음 단계(Create Pick Wave 진입/Manage Shipment
    # Lines)가 어차피 오라클 홈부터 다시 열고 요소를 기다린다.

    def read_shipment_lines(driver, order_no):
        """Shipments > Manage Shipment Lines에서 Order 번호로 검색해 그 오더의 모든 라인
        (품목 / Order Line / Line Status / Requested Quantity)을 **읽기만** 한다(Selenium판과 동일 판정)."""
        rw._pw_open_shipments_task(driver, "Manage Shipment Lines",
                                   "//input[normalize-space(@aria-label)='Order']")
        o = rw._wait_find(driver, By.XPATH, "//input[@type='text' and normalize-space(@aria-label)='Order']")
        rw._pw_type(o, order_no)
        time.sleep(1)
        btns = _icp.visible(driver.locator("xpath=//*[normalize-space(text())='Search']"))
        if btns.count() == 0:
            raise RuntimeError("Manage Shipment Lines Search 버튼을 못 찾음")
        btns.first.click()

        def _summary_rows():
            links = _icp.visible(driver.locator("xpath=//a[normalize-space(text())='Summary']"))
            # 2026-12-02 속도 개선: Summary를 실제로 눌렀을 때만 길게(2초) 기다린다.
            # 결과 확정은 아래 '두 번 연속 같은 결과' 판정이 맡으므로 대기는 짧아도 안전.
            if links.count():
                links.first.evaluate("e => e.click()")
                time.sleep(2)
            else:
                time.sleep(0.5)
            # 2026-11-20: 표가 일부 행만 로드 -> 스크롤로 끝까지 로드한 뒤 행(tr[_afrrk]) 단위로 읽는다.
            last_n = -1
            for _ in range(15):
                n = driver.evaluate("""() => { var d=document.querySelector('div[id$="table1::db"]');
                    if(d){d.scrollTop=d.scrollHeight;}
                    return document.querySelectorAll('tr[_afrrk]').length; }""")
                if n == last_n:
                    break
                last_n = n
                time.sleep(1)
            raw = driver.evaluate("""() => { var seen={},out=[];
                document.querySelectorAll('tr[_afrrk]').forEach(function(t){
                    var k=t.getAttribute('_afrrk');
                    if(!seen[k]){seen[k]=1;out.push([parseInt(k,10),t.innerText||'']);}});
                out.sort(function(a,b){return a[0]-b[0];});
                return out; }""") or []
            pat = re.compile(
                rf"{re.escape(order_no)}\s*\n\s*(\d+)\s+Transfer order\s*\n\s*(.+?)\s+[A-Z]+\s+(\d+)\b")
            r_rows, r_items = [], []
            for _k, txt in raw:
                m, it = pat.search(txt), re.match(r"\s*(\S+)", txt)
                if not (m and it):
                    r_rows = []
                    break
                r_rows.append(m.groups())
                r_items.append(it.group(1))
            if r_rows:
                return r_rows, r_items
            body = driver.inner_text("body")
            rows = re.findall(
                rf"{re.escape(order_no)}\s*\n\s*(\d+)\s+Transfer order\s*\n\s*(.+?)\s+[A-Z]+\s+(\d+)\b", body)
            items = driver.evaluate("""() => {
                var as=Array.prototype.slice.call(document.querySelectorAll('a'));
                var seen={},out=[];
                for(var k=1;k<as.length;k++){
                    var m=/table1:([0-9]+):/.exec(as[k].id||'');
                    if(m&&!seen[m[1]]){seen[m[1]]=1;out.push([parseInt(m[1],10),(as[k-1].textContent||'').trim()]);}}
                out.sort(function(a,b){return a[0]-b[0];});
                return out.map(function(x){return x[1];}); }""")
            return rows, items

        deadline, prev, rows, items = time.time() + 40, None, [], []
        while time.time() < deadline:
            time.sleep(1)
            body = driver.inner_text("body")
            if "Edit Shipment Line" in body:
                # 라인 1개짜리 주문은 목록 대신 상세로 바로 열린다(2026-10-07 7890442 실측)
                def _val(label):
                    return driver.evaluate("""(label) => { var ls=document.querySelectorAll('label');
                        for(var i=0;i<ls.length;i++){
                            if((ls[i].textContent||'').trim()===label){
                                var td=ls[i].closest('td');
                                return td&&td.nextElementSibling?td.nextElementSibling.textContent.replace(/ +/g,' ').trim():'';}}
                        return ''; }""", label)
                item = _val("Item")
                status = _val("Line Status")
                req = re.match(r"(\d+)", _val("Requested Quantity"))
                if not (item and status and req):
                    raise RuntimeError(f"라인 상세에서 값을 못 읽음(Item={item!r}, Line Status={status!r})")
                return [{"item": item, "order_line": _val("Order Line"),
                         "line_status": status, "requested": req.group(1)}]
            rows, items = _summary_rows()
            if rows and (rows, items) == prev:
                break
            prev = (rows, items)
        if not rows:
            raise RuntimeError(f"오더 {order_no}의 Manage Shipment Lines 결과를 못 읽음")
        if len(items) != len(rows):
            raise RuntimeError(f"품목 {len(items)}개와 라인 {len(rows)}개가 안 맞아 짝지을 수 없음")
        return [{"item": it, "order_line": ln, "line_status": st.strip(), "requested": q}
                for it, (ln, st, q) in zip(items, rows)]

    def try_rule(rule, attempts=MAX_ATTEMPTS):
        for attempt in range(1, attempts + 1):
            input_lock = None
            if INPUT_LOCK_ENABLED:
                input_lock, _ = _wait_lock([_INPUT_LOCK_PATH], INPUT_LOCK_WAIT_SEC)
            progress = {}
            try:
                try:
                    driver.bring_to_front()
                except Exception as e:
                    print(f"  창 앞으로 가져오기 실패(무시): {type(e).__name__}: {e}")
                rw.create_pick_wave_transfer_order(driver, order_no, release_rule=rule)
                r = rw.release_pick_wave_now(driver, progress=progress, rule=rule)
                print(f"[성공] Oracle#{order_no} {rule} (시도{attempt}): "
                      f"released={r.get('released_lines')} backordered={r.get('backordered_lines')}")
                return r
            except Exception as e:
                _release_fse_lock(input_lock)
                input_lock = None
                print(f"  [재시도 {attempt}/{attempts}] {rule}: {type(e).__name__}: {e} - 8초 대기")
                if progress.get("released_clicked"):
                    # Release Now를 이미 눌렀다 - 같은 오더를 다시 릴리즈하면 뽑을 라인이 없어 실패할 뿐.
                    # 상위(fse_po_release.py)가 --verify로 실제 상태를 확인한다.
                    return {"error": f"Release Now 클릭 후 결과 읽기 실패: {type(e).__name__}: {e}",
                            "released_clicked": True}
                time.sleep(8)
            finally:
                _release_fse_lock(input_lock)
        return {"error": f"failed after {attempts} attempts"}

    if VERIFY_ONLY:
        released_keys = ("released to warehouse", "staged", "shipped", "closed", "interfaced")
        lines_ = read_shipment_lines(driver, order_no)
        rel_ = [ln for ln in lines_ if any(k in ln["line_status"].lower() for k in released_keys)]
        out["shipment_lines"] = lines_
        out["rules"]["VERIFY"] = {"released_lines": len(rel_), "backordered_lines": len(lines_) - len(rel_)}
        out["final_backordered_lines"] = len(lines_) - len(rel_)
        out["status"] = "done"
        print(f"  [검증] Manage Shipment Lines: 전체 {len(lines_)}라인 중 릴리즈 상태 {len(rel_)}라인")
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=2)
        print(json.dumps(out, ensure_ascii=False))
        raise SystemExit(0)

    sp_result = try_rule("KRP_Pick_Release_SP")
    out["rules"]["KRP_Pick_Release_SP"] = sp_result
    final_bo = sp_result.get("backordered_lines")
    if sp_result.get("backordered_lines"):
        print(f"  backorder {sp_result['backordered_lines']}건 - FG 1회 추가 실행(FG는 재시도하지 않음)")
        fg_result = try_rule("KRP_Pick_Release_FG", attempts=1)
        out["rules"]["KRP_Pick_Release_FG"] = fg_result
        if not fg_result.get("error") and fg_result.get("backordered_lines") is not None:
            final_bo = fg_result["backordered_lines"]
    else:
        print("  backorder 없음 - FG 생략")
    out["final_backordered_lines"] = final_bo

    if final_bo:
        try:
            out["shipment_lines"] = read_shipment_lines(driver, order_no)
            print(f"  Manage Shipment Lines 라인 {len(out['shipment_lines'])}개 읽음: "
                  + "; ".join(f"{ln['item']} x{ln['requested']} [{ln['line_status']}]"
                              for ln in out["shipment_lines"]))
        except Exception as e:
            out["shipline_error"] = f"{type(e).__name__}: {e}"
            print(f"  [경고] Manage Shipment Lines 조회 실패(백오더 품목 특정 불가): {out['shipline_error']}")

    out["status"] = "done"
except SystemExit:
    raise
except _WarmupDone:
    out["status"] = "warm"
except Exception as e:
    import traceback
    traceback.print_exc()
    out["status"] = "exception"
    out["error"] = f"{type(e).__name__}: {e}"
finally:
    if driver is not None:
        try:
            rw.close_driver(driver)
        except Exception:
            pass
    _release_fse_lock(login_lock)
    _release_fse_lock(slot_lock)

with open(out_path, "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, indent=2)
print(json.dumps(out, ensure_ascii=False))
