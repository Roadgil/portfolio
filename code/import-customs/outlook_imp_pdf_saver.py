import os
import re
import sys
import json
from datetime import datetime, timedelta
import win32com.client

# ==============================
# 설정
# ==============================
SAVE_DIR = r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\10. 수입\수입신고필증_자동화"

LOOKBACK_DAYS = 30
FILENAME_PREFIX = "_IMP_"
FILENAME_EXT = ".pdf"

# ✅ 받은편지함 바로 아래 '인천관세법인'
TARGET_SUBFOLDER_PATH = r"인천관세법인"

STATE_FILE = os.path.join(SAVE_DIR, "_outlook_saver_state.json")
STATE_KEY_LAST_RUN = "last_run_iso"

# ✅ 디버그 로그(왜 스킵됐는지 보고 싶으면 True)
DEBUG_LOG = True


def safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def load_state() -> dict:
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_state(state: dict) -> None:
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def outlook_dt_to_py(dt) -> datetime:
    # Outlook COM datetime -> python datetime (초 단위까지만)
    return datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)


def get_inbox_subfolder(outlook_ns, sub_path: str):
    """Inbox(받은편지함) 기준으로 sub_path를 타고 들어감"""
    inbox = outlook_ns.GetDefaultFolder(6)  # 받은편지함
    cur = inbox
    for part in [p for p in sub_path.split("\\") if p.strip()]:
        found = None
        for f in cur.Folders:
            if str(f.Name).strip() == part.strip():
                found = f
                break
        if not found:
            raise ValueError(f"폴더를 찾을 수 없음: Inbox\\{sub_path} (실패 구간: {part})")
        cur = found
    return cur


def _is_target_attachment(filename: str) -> bool:
    if not filename:
        return False
    fn = str(filename).strip()
    upper = fn.upper()
    if not (upper.startswith("_IMP_") or upper.startswith("IMP_")):
        return False
    if not fn.lower().endswith(FILENAME_EXT):
        return False
    return True

# ==============================
# SJ관세사무소(sjc@sjcus.co.kr) 필증 (2026-10-19 추가)
# ==============================
# SJ 메일은 제목으로 거를 수 없고(제목이 매번 다름), 첨부 파일명도 IMP_...가 아닌 경우가 있다(스캔본 S28BW-... 등).
# → 받은편지함 바로 아래에서 "발신 도메인 sjcus.co.kr + 본문에 '수입신고필증' + PDF 첨부" 메일의 PDF를
#   전부 `_SJ_<수신일시>_<원본파일명>.pdf` 로 저장한다. 슬립지/통관자금내역서 메일은 본문에 '수입신고필증'이 없어 제외된다.
# 저장된 `_SJ_*.pdf`는 pdf_auto_updater.py가 SJ 전용 경로로 읽어 실적 파일에 신고일자 순서로 넣는다.
SJ_SENDER_DOMAIN = "sjcus.co.kr"
SJ_BODY_KEYWORD = "수입신고필증"
SJ_FILE_PREFIX = "_SJ_"
SJ_SKIP_NAME_WORDS = ("슬립",)          # 같은 메일에 같이 오는 슬립지(필증 아님)
STATE_KEY_SJ_LAST_RUN = "sj_last_run_iso"
SJ_LOOKBACK_DAYS = 30


def _sender_smtp(mail) -> str:
    try:
        addr = str(mail.SenderEmailAddress or "")
        if addr.startswith("/") or "@" not in addr:
            try:
                addr = mail.Sender.GetExchangeUser().PrimarySmtpAddress
            except Exception:
                pass
        return str(addr).lower()
    except Exception:
        return ""


def save_sj_mails(outlook_ns, state: dict, since: datetime = None) -> int:
    """SJ 필증 메일의 PDF 저장. since가 있으면 그 시각 이후 전부(과거분 일괄 반영용), 없으면 이전 실행 이후만."""
    now = datetime.now()
    if since is not None:
        cutoff = since
    else:
        cutoff = now - timedelta(days=SJ_LOOKBACK_DAYS)
        last = state.get(STATE_KEY_SJ_LAST_RUN)
        if last:
            try:
                cutoff = max(datetime.fromisoformat(last), cutoff)
            except Exception:
                pass
    print(f"[SJ] 기준시간(이 이후 메일만): {cutoff}")

    items = outlook_ns.GetDefaultFolder(6).Items      # 받은편지함 바로 아래만 (하위폴더 제외)
    items.Sort("[ReceivedTime]", True)

    saved = 0
    latest_seen = None
    for mail in items:
        try:
            if getattr(mail, "Class", None) != 43:
                continue
            received = outlook_dt_to_py(mail.ReceivedTime)
            if received < cutoff:
                break
            if latest_seen is None or received > latest_seen:
                latest_seen = received
            if mail.Attachments.Count == 0 or SJ_SENDER_DOMAIN not in _sender_smtp(mail):
                continue
            if SJ_BODY_KEYWORD not in (mail.Body or ""):
                continue
            stamp = received.strftime("%Y%m%d_%H%M%S")
            for i in range(1, mail.Attachments.Count + 1):
                att = mail.Attachments.Item(i)
                fn = (att.FileName or "").strip()
                if not fn.lower().endswith(FILENAME_EXT) or any(w in fn for w in SJ_SKIP_NAME_WORDS):
                    continue
                save_name = safe_filename(f"{SJ_FILE_PREFIX}{stamp}_{fn}")
                save_path = os.path.join(SAVE_DIR, save_name)
                if os.path.exists(save_path):
                    continue                           # 같은 메일 재스캔 시 중복 저장 방지(파일 지문 유지)
                att.SaveAsFile(save_path)
                print(f"  - [SJ] 저장 완료: {save_name} | {mail.Subject}")
                saved += 1
        except Exception as e:
            print("[SJ] 오류:", e)

    if since is None and latest_seen is not None:
        state[STATE_KEY_SJ_LAST_RUN] = (latest_seen - timedelta(seconds=1)).isoformat(timespec="seconds")
    print(f"[SJ] 총 저장된 파일: {saved}")
    return saved


def main():
    print(f"Outlook PDF 저장 시작 | Inbox\\{TARGET_SUBFOLDER_PATH}")
    os.makedirs(SAVE_DIR, exist_ok=True)

    state = load_state()
    now = datetime.now()

    # 안전장치: 너무 오래된 메일은 안 훑도록
    safety_cutoff = now - timedelta(days=LOOKBACK_DAYS)
    last_run_iso = state.get(STATE_KEY_LAST_RUN)

    if last_run_iso:
        try:
            last_run_dt = datetime.fromisoformat(last_run_iso)
        except Exception:
            last_run_dt = safety_cutoff
    else:
        last_run_dt = safety_cutoff

    cutoff = max(last_run_dt, safety_cutoff)
    print(f"- 기준시간(이 이후 메일만): {cutoff}")
    print(f"- 저장경로: {SAVE_DIR}")
    print("- 동작: 조건에 맞는 첨부는 '전부 저장' (동일 파일명은 덮어쓰기)")

    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

    target_folder = get_inbox_subfolder(outlook, TARGET_SUBFOLDER_PATH)
    print(f"- 대상폴더: {target_folder.FolderPath}")

    items = target_folder.Items
    # 최신 메일부터
    items.Sort("[ReceivedTime]", True)

    saved = 0
    scanned_mails = 0
    latest_seen_dt = None  # 이번 실행에서 본 메일 중 가장 최신 ReceivedTime

    for mail in items:
        try:
            if getattr(mail, "Class", None) != 43:  # MailItem
                continue

            received_dt = outlook_dt_to_py(mail.ReceivedTime)

            # cutoff보다 과거면 더 볼 필요 없음(정렬이 최신->과거라 break)
            if received_dt < cutoff:
                if DEBUG_LOG:
                    print(f"[STOP] {received_dt} < cutoff {cutoff}")
                break

            scanned_mails += 1
            if (latest_seen_dt is None) or (received_dt > latest_seen_dt):
                latest_seen_dt = received_dt

            if mail.Attachments.Count == 0:
                if DEBUG_LOG:
                    subj = getattr(mail, "Subject", "")
                    print(f"[SKIP] 첨부없음 | {received_dt} | {subj}")
                continue

            subj = getattr(mail, "Subject", "")
            if DEBUG_LOG:
                print(f"[MAIL] {received_dt} | att={mail.Attachments.Count} | {subj}")

            for i in range(1, mail.Attachments.Count + 1):
                att = mail.Attachments.Item(i)
                fn = (att.FileName or "").strip()

                if not _is_target_attachment(fn):
                    if DEBUG_LOG:
                        print(f"  - [SKIP ATT] {fn!r} (prefix/ext 불일치)")
                    continue

                save_name = safe_filename(fn)
                save_path = os.path.join(SAVE_DIR, save_name)

                # ✅ 동일 파일명은 덮어쓰기(수정신고는 이전 파일 불필요 정책)
                try:
                    if os.path.exists(save_path):
                        os.remove(save_path)
                except Exception as e:
                    if DEBUG_LOG:
                        print(f"  - [WARN] 기존 파일 삭제 실패: {save_name} | {e}")

                att.SaveAsFile(save_path)

                print(f"  - 저장 완료: {save_name}")
                saved += 1

        except Exception as e:
            print("오류:", e)

    # ✅ 상태 저장: latest_seen_dt 기반인데, 같은 초(ReceivedTime 동일)인 메일이 여러 통이면
    # 다음 실행에서 누락될 수 있으니 1초 되돌려 저장(안전 마진)
    if latest_seen_dt is not None:
        safe_last_run = latest_seen_dt - timedelta(seconds=1)
        state[STATE_KEY_LAST_RUN] = safe_last_run.isoformat(timespec="seconds")
        save_state(state)
        print(f"- 상태 저장(last_run, -1s safety): {state[STATE_KEY_LAST_RUN]}")
    else:
        print("- 처리한 메일이 없어 상태를 갱신하지 않았습니다.")

    print(f"총 저장된 파일: {saved} | 스캔한 메일: {scanned_mails}")

    # SJ관세사무소 필증 - 실패해도 위 인천관세법인 처리에는 영향이 없도록 분리
    try:
        save_sj_mails(outlook, state)
        save_state(state)
    except Exception as e:
        print("[SJ] 처리 실패:", e)


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--sj-since":
        # 과거분 일괄 저장: python outlook_imp_pdf_saver.py --sj-since 2026-01-01
        os.makedirs(SAVE_DIR, exist_ok=True)
        _ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        save_sj_mails(_ns, {}, since=datetime.fromisoformat(sys.argv[2]))
    else:
        main()
