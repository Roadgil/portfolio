"""DHL 수출 자동화 공용 부품 (2026-12-01 dhl_export_arrange.py에서 분리).

화면 조작 없는 부분: 설정값/경로(DHL 계정·수취인·픽업 규칙·라벨 폴더), 로그·알림,
OTP 메일 코드 찾기, HS 코드 표기, 생성 완료 페이지 판정, --boxes 파싱 등.
FedEx 공용(용마 제원·CI 파싱·실적 기입·용마 메일)은 fedex_common에서 재노출.
쓰는 곳: dhl_export_arrange_playwright.py. 옛 Selenium판 dhl_export_arrange.py는
2026-12-01 백업 폴더로 이동(사용 중지). 로그 이름(dhl_export_arrange.log)과 Edge owner는 그대로.
"""
# -*- coding: utf-8 -*-

from __future__ import annotations

import os
import re
import sys
import glob
import time
import argparse
from datetime import datetime, timedelta

ICBL_DIR = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\10. 수입\인천관세법인 C.I 확인"
)
sys.path.insert(0, ICBL_DIR)
# 2026-12-01: 옛 Selenium판 icbl_ci_watcher import 제거(여기선 set_edge_owner만 썼고, 그 값을
# 쓰는 Selenium 코드가 DHL에는 더 없음. DHL Playwright판은 EDGE_OWNER를 직접 지정).

ROOT = os.path.dirname(__file__)
sys.path.insert(0, ROOT)
# 같은 폴더의 fedex_common.py(2026-12-01 fedex_ship_watcher.py에서 분리한 공용 부품) -
# 용마 제원 파싱/CI 파싱/발송 규칙을 그대로 재사용한다(중복 구현 금지 원칙,
# 2026-08-28 feedback_reuse_existing_mechanism_over_new).
from fedex_common import (  # noqa: E402
    parse_yongma_dims,
    _find_yongma_reply_body,
    parse_ci_pdf_items,
    crosscheck_export_declaration,
    CI_FOLDER_PATH,
    SERVICE_CUTOFF_HOUR,
    FEDEX_HOLIDAYS,          # 이름은 FedEx지만 대한민국 공휴일 목록이라 공용
    ORIGIN_CODE_TO_FEDEX,    # 원산지 2자 코드 -> 영문 국가명(제조국 select용, DHL 표기와 다를 수 있어 실측 필요)
    send_label_to_yongma_draft,
    update_export_declaration_bl,
    SHAREPOINT_SITE_PATH,
    SHAREPOINT_LIST_TITLE,
    SHAREPOINT_STOCK_MOVEMENTS_URL,
    SHAREPOINT_SHIPPED_STATUS,
)


LOG_PATH = os.path.join(ROOT, "dhl_export_arrange.log")
LOCK_FILE_PATH = os.path.join(ROOT, "_dhl_export_arrange.lock")




DHL_HOME_URL = "https://mydhl.express.dhl/kr/ko/home.html"

# 2026-09-15 사용자 제공 계정. 비밀번호는 코드에 하드코딩하지 않고 환경변수로 받는다
# (2026-09-22, 포트폴리오 공개 저장소에 평문 노출됐던 사고 이후 수정).
# setx DHL_PASSWORD "실제비밀번호" 로 1회 등록해두면 작업 스케줄러 실행 시에도 읽힌다.
DHL_USER_EMAIL = "yoongil.chae@candelamedical.com"
DHL_PASSWORD = os.environ["DHL_PASSWORD"]

# 이 자동화는 현재 REMI(일본) 고정 라인 하나만 처리한다(사용자 SOP: "일본
# 고정이기에 589931353 고정"). 다른 나라가 생기면 fedex_ship_watcher처럼
# 국가별 매핑 테이블로 확장할 것.
RECIPIENT_SEARCH_NAME = "Remi"
DHL_CUSTOMER_NUMBER = "589931353"
INCOTERM = "DAP"

ITEM_DESC_SUFFIX = "Medical device part"
HS_CODE_FALLBACK = "9018.90"

# DHL 검증 규칙(2026-09-15 실측): "포장 완료된 발송물의 무게는 품목 중량의
# 총합계보다 커야 합니다" - 등호 불허. 품목 순중량 합계=박스 총중량이라 그대로
# 넣으면 항상 걸린다(포장재 무게만큼의 여유로 해석해 더해준다).
PACKAGE_WEIGHT_BUFFER_KG = 0.1

# 픽업 시간대(2026-09-15 사용자 지시 - fedex_ship_watcher의 용마 마감 로직과
# 같은 취지: "오전 8시30분부터 오후 4시 30분까지, 1시 이후면 가장 빠른 시간부터
# 4시 30분으로")
PICKUP_WINDOW_OPEN_MIN = 8 * 60         # 08:00 (2026-11-10 사용자 지시 "DHL도 오전이면 08:00부터" -
                                        # DHL이 허용하는 가장 빠른 시각이 더 늦으면 그 시각)
PICKUP_WINDOW_CLOSE_MIN = 16 * 60 + 30  # 16:30
PICKUP_LOCATION = "Front Door"  # 2026-11-10 실측: 옵션 = 선택해 주세요/Front Door/Reception/기타

# 라벨 PDF 저장 위치(FedEx의 "FedEx 라벨" 폴더와 같은 자리 규칙, CI 파일명과
# 헷갈리지 않게 접미사를 붙인다 - 2026-09-15 사용자 지시: "CI랑 이름이 겹칠 수
# 있으니까 라벨 이름은 좀 차이를 주면 좋겠네").
DHL_LABEL_FOLDER = os.path.join(
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\12. 수출",
    "DHL 라벨",
)

ALERT_MAIL_TO = "yoongil.chae@candelamedical.com"

# Outlook에서 DHL MFA 코드 메일을 찾을 조건(사용자 구술 그대로) - _TODO_실측:
# 실제 메일 제목/발신자를 한 번도 못 봤다(2026-09-15 시도 때 MFA 자체가 안 떴음).
DHL_OTP_SUBJECT_HINTS = ("DHL Express", "필요한 조치")
_OTP_CODE_PATTERN = re.compile(r"\b(\d{8})\b")


def log(msg: str):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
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


def send_alert(subject: str, body: str):
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = ALERT_MAIL_TO
    mail.Subject = subject
    mail.Body = body
    mail.Save()
    log(f"알림 메일 초안 저장: {subject}")


def _acquire_singleton_lock():
    import msvcrt
    f = open(LOCK_FILE_PATH, "a+")
    try:
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


_CLICKABLE_TAG_RANK = {"button": 0, "a": 0, "input": 0}  # 낮을수록 우선(실제 클릭 대상)


# ==============================================================
# 1~4단계) 로그인 + MFA(OTP) - MFA 분기는 미검증(_TODO_실측)
# ==============================================================
def _find_dhl_otp_code() -> str | None:
    """Outlook 받은편지함에서 DHL MFA 메일을 찾아 8자리 코드를 뽑는다.
    _TODO_실측: 2026-09-15 시도에서는 MFA 화면 자체가 안 떠서 실제 메일을 한 번도
    못 봤다 - 제목 조건과 코드 위치(본문 어디)는 사용자 구술만 반영한 추정이다.
    실제 코드 메일이 오면 이 함수부터 검증할 것."""
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)
    items = inbox.Items
    items.Sort("[ReceivedTime]", True)
    for i in range(1, min(items.Count, 30) + 1):
        try:
            mail = items.Item(i)
        except Exception:
            continue
        if getattr(mail, "Class", None) != 43:
            continue
        subj = str(mail.Subject or "")
        if not any(h in subj for h in DHL_OTP_SUBJECT_HINTS):
            continue
        body = str(mail.Body or "")
        m = _OTP_CODE_PATTERN.search(body) or _OTP_CODE_PATTERN.search(subj)
        if m:
            log(f"[DHL] OTP 메일 발견: '{subj[:60]}' -> 코드 {m.group(1)}")
            return m.group(1)
    return None


# ==============================================================
# 5~8단계) 수취인 주소록 선택 + 상세 확인 화면 (실측 완료)
# ==============================================================


# ==============================================================
# 9~15단계) Commercial 선택 + 품목 등록
# ==============================================================
def _format_hs_for_dhl(hs_digits: str | None) -> str:
    """CI 파서가 주는 6자리 HS 숫자(예: '901890')를 DHL 표기(9018.90)로 변환.
    자리수가 안 맞으면 사용자 구술 기본값(HS_CODE_FALLBACK)을 쓴다."""
    d = "".join(ch for ch in str(hs_digits or "") if ch.isdigit())
    if len(d) >= 6:
        return f"{d[:4]}.{d[4:6]}"
    return HS_CODE_FALLBACK


# ==============================================================
# 16~20단계) 인보이스 양식 + 패키지 + 고객번호/인코텀
# ==============================================================


# ==============================================================
# 21~23단계) 발송일 + 서비스 선택 (미검증 - _TODO_실측)
# ==============================================================


# ==============================================================
# 24~25단계) 세관 문서(CI) 첨부 (미검증 - _TODO_실측)
# ==============================================================


# ==============================================================
# 26~29단계) 픽업 예약 + 반송 운송장 + 동의 후 계속 (미검증 - _TODO_실측)
# ==============================================================


def _is_created_page(url: str) -> bool:
    """운송장 생성 후 화면 판정. 2026-11-10 실측: '완료' 뒤 주소가 예전
    '#/complete?shipmentId=' 대신 '#/print?shipmentId='로 바뀌었다 - 둘 다 인정."""
    url = url or ""
    return "shipmentId" in url and ("complete" in url or "/print" in url)


# ==============================================================
# 완료 후속 처리(라벨 다운로드 + 용마 발송 + SharePoint 기입)
# ==============================================================
# 2026-09-15 실측 경로 변경: 처음엔 '문서 재출력'(edge://print 네이티브 인쇄
# 미리보기, Fluent UI Shadow DOM이라 셀레늄 클릭이 안 먹고 driver.get_window_
# position()도 'Browser window not found'로 실패) -> Microsoft Print to PDF
# 프린터 변경 -> 저장 다이얼로그, 이 전 구간을 win32 OS 클릭으로 우회해서
# 겨우 성공시켰었다. 그런데 **완료 화면(#/complete?shipmentId=...)에는
# '문서 다운로드' 링크가 따로 있고, 이걸 누르면 그냥 진짜 파일 다운로드가
# 바로 일어난다**(Shipment <id>.zip 안에 TransportLabel_<AWB>.pdf/WaybillDoc_
# <AWB>.pdf/ShipmentReceipt_<AWB>.pdf 3개, 전부 실제 텍스트 레이어가 있는
# 정상 PDF) - win32/OS 클릭이 통째로 필요 없다. 위의 print-preview 우회는
# 전부 삭제하고 이 방법으로 교체했다.
DHL_DOWNLOAD_DIR = os.path.join(os.path.expanduser("~"), "Downloads")


def _zip_snapshot(folder: str) -> set[str]:
    try:
        return {f for f in os.listdir(folder) if f.lower().endswith(".zip")}
    except FileNotFoundError:
        return set()


# ==============================================================
# 파이프라인 + CLI
# ==============================================================


def _resolve_packages(to_number: str | None) -> list[dict]:
    if not to_number:
        return []
    body = _find_yongma_reply_body(to_number)
    if not body:
        log(f"[경고] TO {to_number} 용마 회신을 못 찾음 - packages 없이 진행")
        return []
    packages = parse_yongma_dims(body)
    if not packages:
        log(f"[경고] TO {to_number} 용마 회신에서 제원을 못 뽑음")
        return []
    return packages


