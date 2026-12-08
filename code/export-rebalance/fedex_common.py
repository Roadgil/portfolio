"""FedEx/DHL 수출 자동화 공용 부품 (2026-12-01 fedex_ship_watcher.py에서 분리).

브라우저 화면 조작이 없는 부분만 모았다: 설정값/경로, 로그·알림, 국가코드 정규화,
수취인(엑셀 템플릿) 조회, 용마 회신 찾기·박스 제원 파싱, CI PDF 파싱, 수출신고실적
대조·B/L 기입, 라벨 용마 메일, FedEx 고객번호 조회, --boxes 파싱 등.

쓰는 곳: fedex_ship_watcher_playwright.py, dhl_export_arrange_playwright.py,
dhl_export_arrange.py(DHL Playwright판의 공용 부품).
옛 Selenium판 fedex_ship_watcher.py는 2026-12-01 백업 폴더로 이동(사용 중지).
로그 파일 이름(fedex_ship_watcher.log)과 Edge owner 이름은 기존 그대로 유지한다
(헬스체크/전용 Edge 프로필이 이 이름을 본다).
"""
# -*- coding: utf-8 -*-

from __future__ import annotations

import os
import tempfile
import re
import sys
import glob
import json
import time
import shutil
import argparse
from datetime import datetime

ICBL_DIR = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\10. 수입\인천관세법인 C.I 확인"
)
sys.path.insert(0, ICBL_DIR)
# 2026-12-01: 옛 Selenium판 icbl_ci_watcher 대신 Playwright판에서 가져온다(같은 함수).
# 예전 여기서 하던 Selenium set_edge_owner("fedex_ship_watcher")는 오라클 Tracking 기입용이었는데,
# 그 기입도 같은 날 Playwright판(oracle_shipment_tracking_playwright.py, FedEx Edge 직접 사용)으로 바뀌어 불필요.
# Playwright판 owner는 건드리지 않는다(각 스크립트가 EDGE_OWNER를 명시해서 씀).
from icbl_ci_watcher_playwright import exc_detail  # noqa: E402

ROOT = os.path.dirname(__file__)
LOG_PATH = os.path.join(ROOT, "fedex_ship_watcher.log")
LOCK_FILE_PATH = os.path.join(ROOT, "_fedex_ship.lock")

FEDEX_TRACKING_URL = "https://www.fedex.com/ko-kr/tracking.html"

# 2026-08-24 사용자 제공 계정. 비밀번호는 코드에 하드코딩하지 않고 환경변수로 받는다
# (2026-09-22, 포트폴리오 공개 저장소에 평문 노출됐던 사고 이후 수정).
# setx FEDEX_PASSWORD "실제비밀번호" 로 1회 등록해두면 작업 스케줄러 실행 시에도 읽힌다.
FEDEX_USER_ID = "sckorea1234"
FEDEX_PASSWORD = os.environ["FEDEX_PASSWORD"]

# 국가별 담당자가 적힌 엑셀(2026-08-24 사용자 지정 경로).
CONTACT_TEMPLATE_PATH = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\12. 수출\Rebalance Invoice form_Ship from Korea.xlsx"
)
# 2026-11-12: 위 원본 파일이 폴더에서 사라져 FedEx 발송이 FileNotFoundError로 멈춤.
# rebalance_watcher가 쓰는 _excel 버전에도 같은 국가 시트/SHIP TO 블록이 있으므로
# 원본이 없으면 그쪽을 읽는다(전 국가 담당자 조회 동일 결과 확인).
if not os.path.exists(CONTACT_TEMPLATE_PATH):
    _alt = CONTACT_TEMPLATE_PATH.replace("Korea.xlsx", "Korea_excel.xlsx")
    if os.path.exists(_alt):
        CONTACT_TEMPLATE_PATH = _alt

# CI 실제값(단가/금액/원산지/HS) 조회용 수출신고실적 - rebalance_watcher.py가
# append하는 그 파일. 2026-08-25 사용자 지시: FedEx 물품 등록의 가격/원산지는
# CI(=수출신고실적에 기입된 값)를 참조한다.
EXPORT_DECLARATION_PATH = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\12. 수출\수출신고실적20260126~.xlsx"
)

# 최종 CI가 저장되는 폴더(rebalance_watcher.save_final_invoice_to_ci_folder).
# FedEx 상업송장 업로드(전자통관문서)에 이 PDF를 쓴다.
CI_FOLDER_PATH = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\12. 수출\CI"
)

# 서비스 선택 규칙(2026-08-25 사용자 지시):
# - 코드 실행 시각이 오후 1시 이전이면 발송날짜=당일, 이후면 다음 영업일.
# - 도착일은 최대한 빠른 날, 같은 도착일이면 최저가.
# - 도착일을 아예 계산 안 해주는 목적지가 있음(2026-08-25 ILH/홍콩 실측:
#   FedEx가 "--"/undefined 표시) - 그 경우 **전체 후보 중 최저가**를 선택한다
#   (사용자 확인: "도착일을 계산 안해주는 경우는 제일 싼걸로").
# - 토/일 제외(영업일 기준). FedEx 날짜 옵션 자체가 영업일만 나오므로 주말은
#   자동 제외된다. 휴일은 아래 목록을 매년 업데이트한다(공휴일에 픽업/발송 불가).
FEDEX_HOLIDAYS = {
    # ---- 2026년 대한민국 공휴일(매년 사용자가 확인/갱신할 것) ----
    "2026-01-01",   # 신정
    "2026-02-16", "2026-02-17", "2026-02-18",   # 설날(전날/당일/다음날)
    "2026-03-01",   # 삼일절
    "2026-05-05",   # 어린이날
    "2026-06-06",   # 현충일
    "2026-08-15",   # 광복절
    "2026-09-24", "2026-09-25", "2026-09-26",   # 추석(전날/당일/다음날)
    "2026-10-03",   # 개천절
    "2026-10-09",   # 한글날
    "2026-12-25",   # 성탄절
}
SERVICE_CUTOFF_HOUR = 13   # 이 시각 이전이면 당일 발송, 이후면 다음 영업일(2026-08-25 사용자 지시: 12시->13시)

# ---- 픽업 시간대 (2026-09-04 사용자 지시) ----
# "용마 픽업 마감은 17시야 그래서 1시 이후면 페덱스에서 예약할때 13시부터
#  16시30분 사이에 잡도록해야해"
#
# 지금까지 이 값들을 **읽어서 로그만 찍고 설정하지 않았다** - FedEx 기본값이
# 그대로 들어갔고, 실측(2026-08-27 TO 7876705)에서 픽업 창이 11:30~18:00으로
# 잡혔다. 18시는 용마 마감을 한 시간 넘긴 시각이라 그 창으로는 트럭이 이미 떠난
# 뒤다. 그래서 이제 실제로 선택한다.
YONGMA_PICKUP_DEADLINE_HOUR = 17      # 용마 픽업 마감
PICKUP_LATEST_MIN = 16 * 60 + 30      # 가장 늦은 시간 = 16:30 (마감 30분 전)
PICKUP_AFTERNOON_EARLIEST_MIN = 13 * 60   # 13시 이후 실행이면 가장 이른 시간 = 13:00
PICKUP_NEXTDAY_EARLIEST_MIN = 8 * 60      # 픽업이 다음날이면 08:00부터

# 수출신고실적의 원산지 2자 코드 -> FedEx 제조국 select의 영문 옵션명.
# (실측: 옵션은 "South Korea"/"Mexico"처럼 영문 국가명이다)
ORIGIN_CODE_TO_FEDEX = {
    "MX": "Mexico", "KR": "South Korea", "CN": "China", "US": "United States",
    "JP": "Japan", "HK": "Hong Kong SAR, China", "TW": "Taiwan",
    "SG": "Singapore", "MY": "Malaysia", "TH": "Thailand", "VN": "Vietnam",
    "PH": "Philippines", "ID": "Indonesia", "IN": "India",
    "DE": "Germany", "DK": "Denmark", "CH": "Switzerland", "GB": "United Kingdom",
    "FR": "France", "IT": "Italy", "NL": "Netherlands", "BE": "Belgium",
    "AT": "Austria", "SE": "Sweden", "FI": "Finland", "NO": "Norway",
    "PT": "Portugal", "PL": "Poland", "CZ": "Czech Republic", "HU": "Hungary",
    "GR": "Greece", "IE": "Ireland", "ES": "Spain", "TR": "Turkey",
    "RU": "Russia", "CA": "Canada", "BR": "Brazil", "AU": "Australia",
    "NZ": "New Zealand", "ZA": "South Africa", "AE": "United Arab Emirates",
    "SA": "Saudi Arabia", "IL": "Israel", "AR": "Argentina", "CL": "Chile",
}

# FedEx 물품 HS 코드는 앞 6자리만 쓴다(2026-08-25 사용자 지시: "9000은 없을거야
# 뒤에 4자리는 빼면 될듯" - 실측: 자동완성 옵션도 "9018.90" 6자리 점 표기).
HTS_DIGITS_FOR_FEDEX = 6

# 주소록에서 연락처를 고른 뒤 수취인 상세 정보가 채워질 때까지 기다리는 한도.
# 2026-09-04 추가 - 단발 확인이라 화면이 느린 회차에 그대로 실패했다.
RECIPIENT_FILL_TIMEOUT_SEC = 45


# 2026-09-04 사용자 지시: "HTS/HS code 없으면 901890/9018909000으로 해줘".
# 수입 이력에 없는 파트의 기본 HS code. FedEx는 앞 6자리(901890)만 쓴다
# (HTS_DIGITS_FOR_FEDEX). 2026-08-05에는 이 값이 특정 건 한정이라 범용
# 기본값으로 쓰지 말라고 정리했었는데, 이번에 범용 기본값으로 확정됐다.
HTS_CODE_FALLBACK = "9018909000"


# rebalance_watcher.py와 같은 매핑(RBS/FBS는 FBC로 통일, WAY는 US 시트, RMA 3종은
# FA LAB 하나로 모은다 - 이 자동화도 RMA 건 발송을 같이 맡게 될 것을 대비).
COUNTRY_SHEET_MAP = {
    "AUP": "AUP",
    "ILH": "ILH",
    "CHP": "CHP",
    "JPP": "JPP",
    "WAY": "US",
    "FBS": "FBC",
    "FBC": "FBC",
    # 2026-11-24 사용자 지시: 영국(GBP) 첫 건(TO 8029553). 템플릿에 GBP 시트 추가
    # (Syneron Candela (U.K.) Limited, Kings Norton Business Park, Birmingham B30 3HZ,
    # Ship To Contact: Lewis Gibson).
    "GBP": "GBP",
    "FA LAB": "FA LAB",
}

ALERT_MAIL_TO = "yoongil.chae@candelamedical.com"

# 2026-11-11 사용자 지시: RMA(FA LAB/Refurb) FedEx arrange는 주소록에서
# Robert Lazaros(WAY/US 시트 담당자)를 골라 **주소는 그대로** 쓰고, 수취인
# 연락처 이름만 Laurence Parker로, 이메일은 Laurence 주소로 바꾼다.
# 수입자(수취인) 부담 FedEx 고객번호도 102856023으로 고정.
RMA_ADDRESS_BOOK_COUNTRY = "WAY"          # 주소록 검색어(Bob Lazaros)를 US 시트에서 가져온다
RMA_RECIPIENT_CONTACT_NAME = "Laurence Parker"
RMA_RECIPIENT_EMAIL = "laurence.parker@candelamedical.com"
RMA_FEDEX_ACCOUNT = "102856023"

# 홍콩(ILH) 주소록에는 "Nick"이 두 개다 - 결과가 여러 개일 때 이 키워드가 들어간
# 행을 우선 고른다(2026-08-24 사용자 지시: "홍콩은 Nick이 두개 New로 진행").
PREFER_RESULT_KEYWORD = "New"

# ==============================================================
# 국가코드 정규화 (rebalance_watcher.normalize_destination와 같은 규칙)
# ==============================================================
# 사람이 부르는 이름/트리거 메일 표기를 시트 매핑 키로 맞춘다.
# - "US"/"USA"는 내부 코드 WAY(미국)로 통일한다(COUNTRY_SHEET_MAP이 WAY를 쓴다).
# - RMA 3종(FA LAB/Refurb Center/PURCHASING)은 전부 본사 행이라 FA LAB 하나로
#   모은다 - 인보이스 쪽(rebalance_watcher.py)과 같은 방식이다.
# 2026-11-23: "KRP-FA-LAB"(하이픈)도 RMA로 잡도록 rebalance_watcher와 같은 패턴으로 맞춤
# (예전엔 'FA-LAB'으로 떨어져 Laurence Parker 수취인 덮어쓰기가 안 될 수 있었다).
_RMA_DEST_PATTERN = r"FA[\s-]*LAB|Refurb\s*Cent(?:er|re)|Purchasing"


def normalize_country_code(raw: str) -> str:
    # 트리거 메일은 "KRP - AUP"/"KRP-FA LAB"처럼 KRP 접두어를 붙여 온다.
    s = re.sub(r"^KRP\s*-?\s*", "", re.sub(r"\s+", " ", str(raw or "").strip()),
               flags=re.IGNORECASE)
    if re.fullmatch(_RMA_DEST_PATTERN, s, re.IGNORECASE):
        return "FA LAB"
    u = s.upper()
    return {"US": "WAY", "USA": "WAY", "UNITED STATES": "WAY"}.get(u, u)

LOGIN_SETTLE_TIMEOUT_SEC = 20   # 로그인 후 내비게이션이 바뀔 때까지의 한도


def log(msg: str):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    try:
        print(line)
    except UnicodeEncodeError:
        # 작업 스케줄러/cp949 콘솔에서는 '₩' 같은 문자를 못 찍는다. 로그 파일은
        # utf-8이라 멀쩡하므로, 화면 출력 때문에 자동화가 죽지 않게 대체 출력한다
        # (2026-08-27: 서비스 요금 로그에서 UnicodeEncodeError로 중단됐다).
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        print(line.encode(enc, "replace").decode(enc, "replace"))
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


# 2026-10-06 사용자 요청: 실패 알림만 오면 나중에 성공했는지 또 조회해야 한다 -
# 실패 알림을 보낸 건을 기록해두고, 같은 건이 성공하면 "복구 완료" 알림을 남긴다.
# rebalance_watcher.py / fedex_ship_watcher.py가 같은 파일(_alert_failures.json)을 쓴다.
_ALERT_FAIL_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "_alert_failures.json")


def _alert_fail_load() -> dict:
    import json as _j
    try:
        with open(_ALERT_FAIL_PATH, "r", encoding="utf-8") as f:
            return _j.load(f)
    except Exception:
        return {}


def _alert_fail_save(d: dict) -> None:
    import json as _j
    tmp = _ALERT_FAIL_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        _j.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, _ALERT_FAIL_PATH)


def _alert_fail_mark(key: str, desc: str) -> None:
    """실패 알림을 보낸 직후 호출. 같은 key는 최초 실패 시각을 유지한다."""
    try:
        d = _alert_fail_load()
        d.setdefault(key, {"first_failed": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
        d[key]["desc"] = desc
        _alert_fail_save(d)
    except Exception as e:
        log(f"[정보] 실패 기록 저장 생략({e})")


def _alert_fail_recovered(key: str, subject: str, body: str) -> None:
    """성공 지점에서 호출. 앞서 실패 알림을 보낸 key일 때만 복구 알림을 남기고 기록을 지운다."""
    try:
        d = _alert_fail_load()
        if key not in d:
            return
        first = d[key].get("first_failed", "")
        send_alert(subject, f"앞서 실패 알림이 났던 건이 성공했습니다(최초 실패: {first}).\n"
                            f"더 조회하실 필요 없습니다.\n\n{body}")
        d.pop(key, None)
        _alert_fail_save(d)
    except Exception as e:
        log(f"[정보] 복구 알림 생략({e})")


def send_alert(subject: str, body: str):
    """기존 자동화들과 동일 - 알림은 초안만 저장한다."""
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = ALERT_MAIL_TO
    mail.Subject = subject
    mail.Body = body
    mail.Save()
    log(f"알림 메일 초안 저장: {subject}")


def _acquire_singleton_lock():
    """rebalance_watcher/pick_release_watcher와 같은 파일 락. 겹치는 실행 방지."""
    return _acquire_lock_file(LOCK_FILE_PATH)


def _acquire_lock_file(path: str):
    """지정 경로의 파일 락 획득(실패 시 None). watch 감시자 전용 락 등 공용."""
    import msvcrt
    f = open(path, "a+")
    try:
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


# ==============================================================
# 5단계 준비) 엑셀에서 국가별 담당자 읽기 (완전 구현 - 바로 테스트 가능)
# ==============================================================
# 국가별 FedEx 주소록 검색어 고정값(엑셀 SHIP TO 이름과 FedEx 저장 연락처 이름이 다를 때)
FEDEX_ADDRESS_BOOK_SEARCH_OVERRIDE = {
    "CHP": "Eric",   # FedEx 저장 연락처 'Eric Cui' (Syneron/Candela Beijing)
}
# 국가별 FedEx 수취인 이메일 고정값(주소록 연락처에 이메일이 없을 때 대비)
FEDEX_RECIPIENT_EMAIL_OVERRIDE = {
    "CHP": "gemini.liu@candelamedical.com",   # 2026-12-04 사용자 지시
}


def lookup_ship_to_contact(country_code: str) -> dict:
    """`Rebalance Invoice form_Ship from Korea.xlsx`의 국가 시트 SHIP TO 블록(M열,
    10~19행)에서 담당자 정보를 뽑는다.

    시트마다 줄 구성이 조금씩 다르지만 공통 구조는
      [회사명, 주소..., 국가, **담당자 이름**, 전화, 이메일]
    이다. 그래서 뒤에서부터 이메일(@) -> 전화(숫자/+/-/( ) -> 이름 순으로 뗀다.
    이 판독 방식은 rebalance_watcher.get_country_contact_lines()에서 실측으로
    검증된 것("이름/이메일/전화" 순서, US 시트로 검증)과 같다.

    주소록 검색창에 넣을 검색어는 '이름' 하나이므로:
    - US 시트처럼 "Attn: Bob Lazaros"면 접두어를 뗀다.
    - FA LAB 시트처럼 "Zachery Lee, Debra Gilbert"로 두 명이 한 줄에 있으면
      **첫 사람만** 검색어로 쓴다(주소록은 사람 단위라고 가정 - 두 명을 한 번에
      검색하면 못 찾는다. 실측에서 어긋나면 여기를 고친다).

    반환: {"name", "search_name", "email", "phone", "sheet", "all_lines"}"""
    import openpyxl

    country_code = normalize_country_code(country_code)
    sheet_name = COUNTRY_SHEET_MAP.get(country_code)
    if sheet_name is None:
        raise ValueError(f"국가 코드 {country_code}에 해당하는 시트 매핑이 없음")

    wb = openpyxl.load_workbook(CONTACT_TEMPLATE_PATH, data_only=True, read_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"'{os.path.basename(CONTACT_TEMPLATE_PATH)}'에 '{sheet_name}' 시트가 없음")
    ws = wb[sheet_name]

    lines = []
    for row in range(10, 20):          # SHIP TO 라벨이 M9, 내용은 10행부터
        v = ws.cell(row=row, column=13).value   # M열=13
        if v is None or str(v).strip() == "":
            continue
        s = str(v).strip()
        if s.upper().startswith("PAYMENT TERMS"):
            break
        lines.append(s)
    # 2026-12-04: SHIP TO에 이메일 줄이 없을 때(CHP 시트 11/12~) FedEx 수취인 이메일 필수라
    # 멈췄다(TO 8038748) - 같은 시트 BILL TO 블록(A열)의 이메일을 대신 쓴다.
    bill_to_email = None
    for row in range(10, 20):
        v = ws.cell(row=row, column=1).value
        if v and "@" in str(v) and " " not in str(v).strip():
            bill_to_email = str(v).strip()
            break
    wb.close()
    if not lines:
        raise ValueError(f"{sheet_name} 시트 SHIP TO 블록을 못 읽음")

    # 뒤에서부터 이메일/전화 줄이 몇 개든(FA LAB 시트는 이메일 두 줄) 계속 떼고,
    # 더 이상 아니면 그 자리의 줄이 담당자 이름이다.
    def _is_phone(s: str) -> bool:
        return bool(re.fullmatch(r"[\d\s()+\-/#.]+", s)) and any(c.isdigit() for c in s)

    def _is_email(s: str) -> bool:
        return "@" in s and " " not in s

    # 2026-12-04: CHP 시트에 이름/전화 뒤로 중국어 회사명·주소 줄이 붙어(11/12~) 그 주소가
    # 담당자 이름으로 잡혀 FedEx 주소록 검색이 실패했다(TO 8038748). 한자/한글 줄은
    # 이름 후보가 아니므로 뒤에서부터 건너뛴다.
    def _is_cjk(s: str) -> bool:
        return any("぀" <= c <= "鿿" or "가" <= c <= "힣"
                   or "＀" <= c <= "￯" for c in s)

    email = phone = None
    rest = list(lines)
    while rest:
        last = rest[-1].strip()
        if _is_cjk(last):
            rest.pop()
        elif _is_email(last):
            email = rest.pop().strip()
        elif _is_phone(last):
            phone = last
            rest.pop()
        else:
            break

    name = rest[-1].strip() if rest else ""
    # 2026-11-24: GBP 시트는 사용자 지정 형식 그대로 "Lewis Gibson 07885 914120"(이름+전화
    # 한 줄)이다 - 끝의 전화번호를 떼어 이름만 주소록 검색어로 쓴다.
    m = re.fullmatch(r"(.*?[A-Za-z].*?)\s+(\+?[\d()][\d\s()+\-]{6,})", name)
    if m:
        name = m.group(1).strip()
        phone = phone or m.group(2).strip()
    if not name or "@" in name:
        raise ValueError(f"{sheet_name} 시트에서 담당자 이름을 못 찾음(줄들: {lines})")
    search_name = re.sub(r"^Attn\s*:\s*", "", name, flags=re.IGNORECASE)
    # 여러 명이 한 줄에 있으면 첫 사람만(위 docstring 참고).
    multi = None
    if "," in search_name:
        multi = [p.strip() for p in search_name.split(",") if p.strip()]
        search_name = multi[0]
    # 2026-12-04: FedEx 주소록 검색어는 엑셀 SHIP TO(=C.I 표기 담당자)와 다를 수 있다.
    # CHP는 C.I엔 Gemini Liu(10/13 지시)지만 FedEx 저장 연락처는 'Eric Cui'(11/10 성공).
    # 2026-12-04 사용자 지시: CHP FedEx 수취인 이메일은 gemini.liu@ 로 넣는다(고정).
    _em = FEDEX_RECIPIENT_EMAIL_OVERRIDE.get(country_code)
    if _em:
        email = _em
    if not email and bill_to_email:
        email = bill_to_email
        log(f"[엑셀] {country_code}: SHIP TO에 이메일 없음 - BILL TO 이메일 사용: {email}")
    _ov = FEDEX_ADDRESS_BOOK_SEARCH_OVERRIDE.get(country_code)
    if _ov and _ov != search_name:
        log(f"[엑셀] {country_code}: FedEx 주소록 검색어를 '{search_name}' 대신 '{_ov}'로 사용(고정값)")
        search_name = _ov

    result = {
        "name": name,
        "search_name": search_name.strip(),
        "email": email,
        "phone": phone,
        "sheet": sheet_name,
        "all_lines": lines,
    }
    log(f"[엑셀] {country_code}(시트 {sheet_name}) 담당자: "
        f"name={result['name']!r}, search={result['search_name']!r}, "
        f"email={email!r}, phone={phone!r}"
        + (f", 추가 인원={multi[1:]}" if multi else ""))
    return result


# ==============================================================
# 6단계 준비) 용마 회신에서 제원(박스 무게/크기) 파싱 (골격 - 실제 회신으로 다듬기)
# ==============================================================
# 용마 회신은 자유서식이다(rebalance_watcher YONGMA_LOCATION_PATTERN 주석 참고).
# 위치정보("파트넘버 로케이터 수량EA")는 이미 거기서 파싱하니, 여기는 그 밖의
# **박스 물리 정보**만 뽑는다. 아래 정규식은 흔한 표기 3종에 대한 최소 커버리지며,
# 실제 회신을 몇 건 모아 보고 반드시 확장할 것:
#   크기: "50x40x30cm" / "500 X 400 X 300 mm" / "50*40*30"
#   무게: "12kg" / "12.5 KG" / "12 키로"
#   박스 수: "박스 2개" / "BOX 2" / "2 boxes"
_BOX_SIZE_PATTERN = re.compile(
    r"(?P<l>\d{1,4})\s*[xX×*]\s*(?P<w>\d{1,4})\s*[xX×*]\s*(?P<h>\d{1,4})\s*(?P<unit>cm|mm|CM|MM)?")
_WEIGHT_PATTERN = re.compile(r"(?P<w>\d+(?:\.\d+)?)\s*(?:kg|KG|Kg|키로)")
# 박스 수는 어느 쪽 순서든 온다: "2 boxes" / "박스 2개" / "BOX 2" - 둘 다 본다.
# 2026-09-16 실측 버그 수정: \s*는 개행도 건너뛰어서 "FA LAB : 2box\n\n58 X 55
# X 51..."처럼 목적지별로 구간을 나눠 보낸 RMA 회신(TO 7881992)에서 "box" 뒤
# 개행 두 줄 너머의 치수 첫 숫자("58")까지 "박스 58개"로 잘못 붙어 읽혔다
# (n_boxes가 4가 아니라 60으로 계산됨 - 마지막 박스 값이 60개 가까이 복제될
# 뻔했다). 같은 줄 안의 공백/탭만 허용하도록 [ \t]*로 좁혀서 줄 경계를 넘지
# 않게 한다.
_BOX_COUNT_PATTERNS = (
    re.compile(r"(?P<n>\d+)[ \t]*(?:박스|box)", re.IGNORECASE),
    re.compile(r"(?:박스|box)[ \t]*(?P<n>\d+)[ \t]*개?", re.IGNORECASE),
)


def _find_yongma_reply_mail(to_number: str):
    """용마 폴더에서 이 TO#의 회신 **메일 아이템**을 돌려준다(없으면 None).

    주의(2026-09-04 실측): Outlook COM은 .Items를 접근할 때마다 새 컬렉션을
    주기 때문에 `folder.Items.Sort(...)` 뒤 `folder.Items.Item(i)`로 쓰면
    정렬이 풀린다 - 한 번만 바인딩해서 쓴다."""
    import win32com.client

    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(6)
    op = next((f for f in inbox.Folders if str(f.Name).strip() == "Operation"), None)
    if op is None:
        return None
    yongma = next((f for f in op.Folders if str(f.Name).strip() == "Yongma"), None)
    if yongma is None:
        return None
    items = yongma.Items
    items.Sort("[ReceivedTime]", True)
    for i in range(1, min(items.Count, 100) + 1):
        try:
            mail = items.Item(i)
            if getattr(mail, "Class", None) != 43:
                continue
            if str(to_number) in str(mail.Subject or ""):
                return mail
        except Exception:
            continue
    return None


def _send_as_fresh_reply(to_number, draft, subject: str, label_name: str) -> None:
    """인라인 답장이라 못 보낸 초안을, 원본에서 만든 새 답장으로 대신 보낸다."""
    original = _find_yongma_reply_mail(to_number)
    if original is None:
        raise RuntimeError(
            f"인라인 초안을 대신할 원본 용마 회신을 못 찾음(TO {to_number}) - "
            f"임시보관함의 '{subject}' 초안을 직접 보내주세요")

    tmp = os.path.join(tempfile.gettempdir(), f"_yongma_reply_{to_number}")
    os.makedirs(tmp, exist_ok=True)
    saved = []
    for k in range(draft.Attachments.Count):
        a = draft.Attachments.Item(k + 1)
        name = str(a.FileName)
        # 서명 이미지는 새 답장에도 서명으로 다시 들어가므로 옮기지 않는다
        if name.lower().startswith("image") and name.lower().endswith(
                (".png", ".jpg", ".jpeg", ".gif")):
            continue
        path = os.path.join(tmp, name)
        a.SaveAsFile(path)
        saved.append(path)

    html = str(getattr(draft, "HTMLBody", "") or "")
    reply = original.ReplyAll()
    if html:
        reply.HTMLBody = html
    for path in saved:
        reply.Attachments.Add(path)
    reply.Send()
    log(f"[용마] 답장 발송(원본에서 새로 작성): '{subject}' + 라벨 {label_name}")

    # 2026-09-10 사용자 승인: 새 답장이 나간 뒤 **원본 초안을 지운다**.
    # 본사 앞 메일 쪽에서 초안을 남겨뒀다가 사용자가 그걸 또 보내 같은 메일이
    # 2통 나간 사고가 있었다(같은 구조라 여기도 함께 적용). 발송 성공 후에만 지운다.
    try:
        draft.Delete()
        log("  원본 인라인 초안 삭제(같은 내용이 이미 발송됨 - 중복 발송 방지)")
    except Exception as e:
        log(f"  [경고] 원본 초안을 지우지 못했습니다({e}) - 임시보관함에서 직접 "
            f"지워주세요. 그대로 두면 중복 발송될 수 있습니다")


def _find_yongma_reply_body(to_number: str) -> str | None:
    """용마 폴더(받은편지함 > Operation > Yongma)에서 이 TO#의 회신 본문을
    찾는다(rebalance_watcher와 같은 폴더/조건). 없으면 None."""
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)
    op = next((f for f in inbox.Folders if str(f.Name).strip() == "Operation"), None)
    if op is None:
        return None
    yongma = next((f for f in op.Folders if str(f.Name).strip() == "Yongma"), None)
    if yongma is None:
        return None
    items = yongma.Items
    items.Sort("[ReceivedTime]", True)
    for i in range(1, min(items.Count, 100) + 1):
        try:
            mail = items.Item(i)
        except Exception:
            continue
        if getattr(mail, "Class", None) != 43:
            continue
        subj = str(mail.Subject or "")
        if str(to_number) in subj and ("Rebalance" in subj or "RMA" in subj.upper()):
            return str(mail.Body or "")
    return None


def parse_yongma_dims(body: str) -> list[dict] | None:
    """용마 회신 본문에서 박스별 [무게kg, 가로, 세로, 높이(cm)]를 best-effort로 뽑는다.

    반환: [{"weight": float, "L": float, "W": float, "H": float}, ...] 또는 None.
    - mm로 쓰인 경우 cm로 환산한다(FedEx 입력 단위가 cm/kg라고 가정 - 실측에서
      화면 단위 확인 필요).
    - 박스가 여러 개인데 크기/무게가 한 세트만 있는 경우(전 박스 동일하다는 뜻으로
      해석) 박스 수만큼 값을 복제한다 - **추측이 들어간 부분**이므로, 파싱 결과는
      항상 로그로 남기고 나중에 사람 알림에 같이 보여준다."""
    text = str(body or "")
    # 2026-11-27: 인용된 원본 요청 메일 아래는 보지 않는다(회신 본문만).
    for marker in ("----- 원본 메시지 -----", "-----Original Message-----", "From: Yoon Gil Chae",
                   "보낸 사람: Yoon Gil Chae"):
        k = text.find(marker)
        if k > 0:
            text = text[:k]

    # 2026-11-27 실측 버그 수정(RMA TO 8029525): 용마가 표로 "크기 / 무게 / 수량(1box,
    # 17box, 2box)"을 행마다 적어 보냈는데, 예전 로직은 행별 수량을 무시하고 서로 다른 박스
    # 11종을 1개씩만 잡은 뒤 총 28box를 맞추려고 **마지막 박스(0.54kg)를 17개 복제**했다.
    # -> 각 크기 뒤(다음 크기 전까지) 구간에서 무게와 수량을 행 단위로 읽는다. 모든 행에
    # 수량이 있고, 총 수량 표기가 있으면 합계가 맞을 때만 이 방식을 쓴다(아니면 예전 방식).
    size_ms = list(_BOX_SIZE_PATTERN.finditer(text))
    if size_ms:
        row_pkgs, rows_ok = [], True
        for i, m in enumerate(size_ms):
            seg = text[m.end(): size_ms[i + 1].start() if i + 1 < len(size_ms) else len(text)]
            wm = _WEIGHT_PATTERN.search(seg)
            cm = re.search(r"(?<![\d.])(\d{1,3})[ \t]*(?:box|boxes|박스|ctn|개)", seg, re.IGNORECASE)
            if not wm or not cm or cm.start() < wm.start():
                rows_ok = False
                break
            l, w, h = (float(m.group(k)) for k in ("l", "w", "h"))
            if (m.group("unit") or "cm").lower() == "mm":
                l, w, h = l / 10.0, w / 10.0, h / 10.0
            for _ in range(int(cm.group(1))):
                row_pkgs.append({"weight": float(wm.group("w")), "L": l, "W": w, "H": h})
        if rows_ok and row_pkgs:
            total = 0
            for pat in _BOX_COUNT_PATTERNS:
                for mm_ in pat.finditer(text):
                    total = max(total, int(mm_.group("n")))
            # 총 수량 표기가 행 합계보다 크면 빠진 행이 있다는 뜻 -> 거절. 같거나 작으면
            # (소계/행 수량만 있는 경우) 행별 합계를 믿는다.
            if total <= len(row_pkgs):
                log(f"[용마파싱] 행별 수량 표 형식 - 박스 {len(row_pkgs)}개: {row_pkgs}")
                return row_pkgs
            log(f"[용마파싱] 행별 수량 합계({len(row_pkgs)})가 총 수량({total})과 달라 "
                f"행별 방식 미사용 - 기존 방식으로 추정")

    sizes = []
    for m in _BOX_SIZE_PATTERN.finditer(text):
        l, w, h = (float(m.group(k)) for k in ("l", "w", "h"))
        unit = (m.group("unit") or "cm").lower()
        if unit == "mm":
            l, w, h = l / 10.0, w / 10.0, h / 10.0
        sizes.append({"L": l, "W": w, "H": h})
    weights = [float(m.group("w")) for m in _WEIGHT_PATTERN.finditer(text)]
    n_boxes = 0
    for pat in _BOX_COUNT_PATTERNS:
        for m in pat.finditer(text):
            n_boxes = max(n_boxes, int(m.group("n")))
    n_boxes = n_boxes or max(len(sizes), len(weights))

    if not sizes and not weights:
        return None

    packages = []
    for i in range(max(n_boxes, 1)):
        size = sizes[min(i, len(sizes) - 1)] if sizes else {"L": None, "W": None, "H": None}
        weight = weights[min(i, len(weights) - 1)] if weights else None
        packages.append({"weight": weight, "L": size["L"], "W": size["W"], "H": size["H"]})

    log(f"[용마파싱] 박스 {len(packages)}개 추정: {packages}")
    return packages


# ==============================================================
# FedEx 화면 조작 (1~6단계) - 셀렉터는 전부 실측 전 추정
# ==============================================================


# 2026-08-24 3차 실측 확정: FedEx 쿠키 배너는 Usercentrics CMP로, 본문이
# <aside id="usercentrics-cmp-ui">의 **섀도우 DOM** 안에 있다(일반 XPath로는
# 안 잡힘). 게다가 이 aside가 페이지 전체 클릭을 가로채서(ElementClickInterceptedException,
# 실측: "Other element would receive the click: <aside id=usercentrics-cmp-ui>")
# 배너를 안 닫으면 이후 모든 클릭이 먹지 않는다. 섀도우 루트 안의 버튼을
# 직접 찾아 누른다 - '수락'이 없으면 '거부'로라도 닫는다(목적은 오버레이 제거).
_JS_DISMISS_COOKIE_BANNER = r"""
var host = document.querySelector('#usercentrics-cmp-ui');
if (!host) return 'no-banner';
if (host.shadowRoot) {
  var btns = host.shadowRoot.querySelectorAll('button');
  var accept = null, deny = null;
  for (var i = 0; i < btns.length; i++) {
    var sig = ((btns[i].textContent || '') + ' ' + (btns[i].id || '') + ' '
               + (btns[i].className || ''));
    if (/수락|accept/i.test(sig)) accept = accept || btns[i];
    if (/거부|deny/i.test(sig)) deny = deny || btns[i];
  }
  var b = accept || deny;
  if (b) { b.click(); return 'clicked:' + (b.id || (b.textContent || '').trim()); }
  return 'no-button-in-shadow';
}
return 'no-shadow';
"""


# ==============================================================
# CI 실제값 조회 (수출신고실적에서 TO#로)
# ==============================================================
# CI PDF 품목 줄(2026-08-27 실측, KRP-WAY 9976055 / KRP-ILH 9976957):
#   7876545 1 7123-00-0593 Kit, Pico 532 HE Resolve HP MX 9018909000 1 0 1 ₩5,134,780 ₩5,134,780
#   7877405 1 FIN101958 GMPP Modified LSDS Options Kit for DCD US 1 0 1 ₩8,222,028 ₩8,222,028
# 열 순서: SO / SO라인 / 파트넘버 / 품명 / 원산지(2자) / HTS(10자리, **없는 줄도 있다**)
#          / ORDERED / BACK ORD / SHIPPED / 단가 / 금액.
# 품명 안에도 대문자 2글자 토큰이 있지만(HE, HP) 그 뒤가 숫자열+₩ 형태가 아니라
# 원산지로 오인되지 않는다(비탐욕 매칭 + 뒤쪽 형태 제약).
_CI_ITEM_LINE = re.compile(
    r"^(?P<so>\d{6,8})\s+(?P<line>\d+)\s+(?P<part>[A-Z0-9][A-Z0-9\-]+)\s+"
    # 2026-10-01 추가(TO 7881992 실측): RMA건은 HTS를 "9801.00.1090"처럼 점
    # 구분 포맷으로 기입한다(일반 CI는 이 칸이 비어있거나 순수 숫자였음) -
    # 순수 숫자만 받던 패턴이라 매칭 자체가 실패했음.
    r"(?P<desc>.*?)\s+(?P<origin>[A-Z]{2})\s+(?:(?P<hts>\d{4}\.\d{2}\.\d{4}|\d{8,10})\s+)?"
    r"(?P<ordered>\d+)\s+(?P<back>\d+)\s+(?P<shipped>\d+)\s+"
    # 2026-10-01 추가(TO 7881992 실측): RMA 금액 10% 조정본은 소수점 1자리가
    # 남는다("₩567,021.1") - 정수만 받던 패턴이라 매칭 자체가 실패했음.
    r"₩(?P<unit>[\d,]+(?:\.\d+)?)\s+₩(?P<ext>[\d,]+(?:\.\d+)?)\s*$")


def parse_ci_pdf_items(ci_paths: list[str]) -> list[dict]:
    """CI PDF(들)에서 FedEx 물품 등록에 쓸 품목을 뽑는다.

    2026-08-27에 소스를 수출신고실적 -> **CI PDF**로 바꿨다. 사용자 지시가
    "가격 및 원산지는 CI에 있으니 참조해서 해줘"인데, 실제로 실적 파일이 CI와
    어긋나는 사례를 확인했기 때문이다:
      - TO 7877405: CI는 FIN101958 2대(₩16,444,056)인데 실적은 1대만
      - TO 7876545: 실적의 7123-00-0593 행에 금액/원산지가 비어 있음(CI엔 MX/₩5,134,780)
    잘못된 금액으로 세관 신고가 나가는 걸 막으려면 CI가 정답이어야 한다.

    같은 파트가 여러 줄이면(S/N만 다른 경우) 수량/금액을 합쳐 한 물품으로 만든다.
    반환: [{"part_no","description","qty","amount","hs_code","origin"}, ...]"""
    import pdfplumber

    merged: dict = {}
    for path in ci_paths:
        if not os.path.exists(path):
            raise FileNotFoundError(f"CI PDF가 없음: {path}")
        found = 0
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                for raw in (page.extract_text() or "").splitlines():
                    m = _CI_ITEM_LINE.match(raw.strip())
                    if not m:
                        continue
                    found += 1
                    hts = "".join(ch for ch in (m.group("hts") or "") if ch.isdigit())
                    key = (m.group("part"), m.group("origin"))
                    item = merged.setdefault(key, {
                        "part_no": m.group("part"),
                        "description": m.group("desc").strip(),
                        "qty": 0,
                        "amount": 0,
                        "hs_code": None,
                        "origin": m.group("origin"),
                    })
                    item["qty"] += int(m.group("shipped"))
                    item["amount"] += round(float(m.group("ext").replace(",", "")))
                    if hts and not item["hs_code"]:
                        # 2026-10-01 추가(TO 7881992 실측): 챕터 98(미국 세관
                        # 특례조항, 예: RMA 9801.00.10.10)은 국제 HS6와 다른
                        # 체계라 6자리로 잘라 넣으면 FedEx 자동완성에서 매칭되는
                        # 옵션이 없어 "HS 코드가 잘못되었습니다"로 거부된다 -
                        # 이 경우만 10자리 전체를 넘겨야 한다.
                        item["hs_code"] = hts if hts.startswith("98") else hts[:HTS_DIGITS_FOR_FEDEX]
        if not found:
            raise ValueError(f"CI PDF에서 품목 줄을 못 읽음: {os.path.basename(path)} - "
                             f"양식이 바뀌었는지 확인 필요(추측 기입 금지)")
        log(f"[CI] {os.path.basename(path)}: 품목 줄 {found}건 파싱")

    rows = list(merged.values())
    for r in rows:
        if not r["hs_code"]:
            # 2026-09-04 사용자 지시: 없으면 기본값. 예전엔 여기서 중단해
            # 어레인지 전체가 멈췄다(실측: TO 7878369의 7122-00-9592 - 그 파트가
            # 수입 이력이 없어 CI의 HS 칸도 비어 있었다).
            r["hs_code"] = HTS_CODE_FALLBACK[:HTS_DIGITS_FOR_FEDEX]
            log(f"  [정보] CI에 {r['part_no']}의 HS 코드가 없어 기본값 "
                f"{r['hs_code']} 적용")
    log("[CI] FedEx 물품 등록 대상 " + str(len(rows)) + "건: "
        + "; ".join(f"{r['part_no']} x{r['qty']} {r['origin']} ₩{r['amount']:,} HS{r['hs_code']}"
                    for r in rows))
    return rows


def crosscheck_export_declaration(to_number: str, ci_rows: list[dict]) -> list[str]:
    """CI에서 뽑은 값과 수출신고실적을 비교해 **차이만 알려준다**(진행은 막지 않음).

    실적은 사후 정정이 가능한 기록이고 FedEx에 들어가는 값은 CI가 정답이므로,
    여기서 멈추지 않고 경고만 남겨 알림 메일에 함께 보낸다."""
    warnings = []
    try:
        decl = lookup_ci_data_for_to(to_number)
    except Exception as e:
        return [f"수출신고실적 대조 실패: {e}"]
    by_part: dict = {}
    for d in decl:
        cur = by_part.setdefault(d["part_no"], {"qty": 0, "amount": 0.0})
        cur["qty"] += int(d["qty"] or 0)
        cur["amount"] += float(d["amount"] or 0)
    for r in ci_rows:
        d = by_part.get(r["part_no"])
        if d is None:
            warnings.append(f"{r['part_no']}: CI에는 있는데 수출신고실적에 없음")
            continue
        # 2026-11-27 오탐 수정(RMA TO 8029525): RMA 금액은 10%라 소수 1자리(예 3,522,008.8)인데,
        # 실적은 int()로 버림, CI는 S/N 행마다 round 후 합산이라 ₩1~3씩 어긋나 "불일치"로 떴다
        # (실제 엑셀 값은 CI PDF 숫자와 정확히 같았음). 행별 반올림 오차(행당 최대 0.5)만큼 허용.
        tol = 0.5 * max(int(r["qty"] or 0), 1) + 1
        if abs(d["amount"] - float(r["amount"] or 0)) > tol or d["qty"] != r["qty"]:
            warnings.append(
                f"{r['part_no']}: CI {r['qty']}개/₩{r['amount']:,} vs "
                f"실적 {d['qty']}개/₩{d['amount']:,.1f}")
    for w in warnings:
        log(f"  [경고] 수출신고실적 불일치 - {w}")
    return warnings


def lookup_ci_data_for_to(to_number: str) -> list[dict]:
    """수출신고실적에서 이 TO의 행을 찾아 FedEx 물품 등록에 쓸 값을 돌려준다.

    2026-08-25 사용자 지시: "가격 및 원산지는 CI에 있으니 참조해서 해줘" -
    CI에 찍히는 단가/금액/원산지/HS는 수출신고실적에 같은 값으로 기입돼 있으므로
    여기서 읽는다(rebalance_watcher.append_export_declaration이 쓰는 그 파일).

    반환: [{"part_no", "description", "qty", "amount", "hs_code", "origin"}, ...]
    - hs_code는 FedEx용으로 앞 6자리만 둔다(HTS_DIGITS_FOR_FEDEX)."""
    import openpyxl

    wb = openpyxl.load_workbook(EXPORT_DECLARATION_PATH, data_only=True, read_only=True)
    ws = wb["Sheet1"]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())

    def _col(*names):
        for idx, h in enumerate(header):
            if h is None:
                continue
            norm = str(h).strip().lower().replace(" ", "")
            for n in names:
                if norm == n.lower().replace(" ", ""):
                    return idx
        return None

    part_i = _col("자재코드")
    desc_i = _col("자재명")
    qty_i = _col("수량")
    amount_i = _col("금액")
    hs_i = _col("HS code")
    origin_i = _col("원산지")
    so_i = _col("SO")
    wb.close()
    if so_i is None:
        raise ValueError("수출신고실적에서 SO 컬럼을 못 찾음")

    rows = []
    wb = openpyxl.load_workbook(EXPORT_DECLARATION_PATH, data_only=True, read_only=True)
    ws = wb["Sheet1"]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if so_i >= len(row) or row[so_i] is None:
            continue
        if str(row[so_i]).strip() != str(to_number).strip():
            continue

        def _get(i):
            return row[i] if i is not None and i < len(row) else None

        hs = _get(hs_i)
        hs_digits = "".join(ch for ch in str(hs or "") if ch.isdigit())
        origin = _get(origin_i)
        rows.append({
            "part_no": str(_get(part_i) or "").strip(),
            "description": str(_get(desc_i) or "").strip(),
            "qty": _get(qty_i),
            "amount": _get(amount_i),
            "hs_code": hs_digits[:HTS_DIGITS_FOR_FEDEX] or None,
            "origin": str(origin or "").strip().upper() or None,
        })
    wb.close()
    if not rows:
        raise ValueError(f"수출신고실적에서 TO {to_number} 행을 못 찾음 - CI 기입이 먼저 필요")
    log(f"[엑셀] TO {to_number} CI 데이터 {len(rows)}건: "
        + "; ".join(f"{r['part_no']}/{r['hs_code']}/{r['origin']}/{r['amount']}" for r in rows))
    return rows


# ==============================================================
# 7단계) 발송날짜 + 서비스 선택 (컷오프 13시/최고빠른 도착/최저가)
# ==============================================================
def _next_business_day(dt):
    """토/일/휴일(FEDEX_HOLIDAYS)을 건너뛴 다음 영업일."""
    from datetime import timedelta
    cur = dt
    while True:
        cur += timedelta(days=1)
        if cur.weekday() >= 5:
            continue
        if cur.strftime("%Y-%m-%d") in FEDEX_HOLIDAYS:
            continue
        return cur


def _kr_date_option(dt):
    """FedEx 발송날짜 select 옵션 형식('2026년 8월 25일 화요일')으로 바꾼다."""
    wd = ["월요일", "화요일", "수요일", "목요일", "금요일", "토요일", "일요일"][dt.weekday()]
    return f"{dt.year}년 {dt.month}월 {dt.day}일 {wd}"


# ==============================================================
# 8단계) 패키지 내용물 (물품 등록 + 상업송장 업로드)
# ==============================================================
# 2026-08-27 사용자 지시: "품목설명란에 Medical Device Part도 항상 추가해줘
# 모든 항목에". 통관에서 품목 성격이 드러나야 하기 때문이라, CI의 품명 뒤에
# 항상 이 문구를 붙인다(이미 들어 있으면 중복해서 붙이지 않는다).
ITEM_DESC_SUFFIX = "Medical Device Part"


MERGED_CI_DIR = os.path.join(ROOT, "병합CI")


def _merge_pdfs(paths: list[str]) -> str:
    """여러 CI PDF를 한 파일로 합친다(FedEx 상업송장 슬롯이 1개라서).
    원본은 건드리지 않고 `병합CI` 폴더에 새 파일을 만든다."""
    from pypdf import PdfWriter

    os.makedirs(MERGED_CI_DIR, exist_ok=True)
    stems = [os.path.splitext(os.path.basename(p))[0] for p in paths]
    out = os.path.join(MERGED_CI_DIR, f"{stems[0]}+{'+'.join(s.split()[-1] for s in stems[1:])}.pdf")
    writer = PdfWriter()
    for p in paths:
        writer.append(p)
    with open(out, "wb") as fh:
        writer.write(fh)
    writer.close()
    log(f"[CI] {len(paths)}장을 한 파일로 합침: {os.path.basename(out)}")
    return out


def _item_description(row: dict) -> str:
    base = (row.get("description") or "").strip()
    if not base:
        return ITEM_DESC_SUFFIX
    if ITEM_DESC_SUFFIX.lower() in base.lower():
        return base
    return f"{base}, {ITEM_DESC_SUFFIX}"


# ==============================================================
# 9단계) 픽업 예약
# ==============================================================
def _parse_kr_time(text: str):
    """'오후 4:30' / '오전 11:30' -> 분(0~1439). 못 읽으면 None."""
    m = re.search(r"(오전|오후)\s*(\d{1,2}):(\d{2})", str(text or ""))
    if not m:
        return None
    ampm, h, mi = m.group(1), int(m.group(2)), int(m.group(3))
    if ampm == "오전":
        h = 0 if h == 12 else h
    else:
        h = 12 if h == 12 else h + 12
    return h * 60 + mi


# ==============================================================
# 9-2단계) 청구서 세부정보 (운송비 청구 대상=수취인 + FedEx 고객번호)
# ==============================================================
def lookup_fedex_account(country_code: str) -> str:
    """Address 시트에서 이 목적지의 FedEx 고객번호(H열)를 읽는다.

    2026-08-25 사용자 지시: 청구서 세부정보의 운송비 청구 대상을 수취인으로
    하고, 여기서 번호를 가져와 FEDEX 고객번호 칸에 기입한다.
    시트 실측(2026-08-25): A열=국가코드, H열=FedEx, I열=DHL.
    - EMEA 행은 "FBC: 626499830 / FBS: 680928975"처럼 한 칸에 둘이 있어
      국가코드(FBC/FBS)로 골라낸다.
    - RMA(FA LAB/Refurb)는 목적지가 본사(미국)라 WAY 번호를 쓴다."""
    import openpyxl

    cc = normalize_country_code(country_code)
    if cc == "FA LAB":          # 본사 반송 = 미국 수취인, 번호 고정(2026-11-11 사용자 지시)
        log(f"[FedEx] RMA 수입자 부담 FedEx 고객번호: {RMA_FEDEX_ACCOUNT}")
        return RMA_FEDEX_ACCOUNT
    # Address 시트에는 FBC/FBS 행이 없고 EMEA 한 행에 "FBC: .../FBS: ..."로
    # 들어 있다(2026-08-25 실측) - 행 키를 EMEA로 바꾸고 아래에서 접두어로 고른다.
    row_key = "EMEA" if cc in ("FBC", "FBS") else cc

    wb = openpyxl.load_workbook(CONTACT_TEMPLATE_PATH, data_only=True, read_only=True)
    if "Address" not in wb.sheetnames:
        raise ValueError("Address 시트가 없음")
    ws = wb["Address"]
    result = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        if str(row[0]).strip().upper() != row_key:
            continue
        raw = row[7]   # H열 = FedEx
        if raw is None or not str(raw).strip():
            continue
        raw = str(raw).strip()
        if ":" in raw:
            # "FBC: 626499830\nFBS: 680928975" 형태 - 국가코드로 고른다
            for part in raw.split("\n"):
                if ":" not in part:
                    continue
                key, _, num = part.partition(":")
                if key.strip().upper() == cc:
                    result = num.strip()
                    break
        else:
            result = raw
        if result:
            break
    wb.close()
    if not result:
        raise ValueError(f"Address 시트에서 {cc}의 FedEx 고객번호를 못 찾음")
    log(f"[엑셀] {cc} FedEx 고객번호: {result}")
    return result


# ==============================================================
# 10-2단계) 최종 생성('완료') + 라벨 PDF 확보 + Tracking 번호
# ==============================================================
# 2026-08-27 사용자 지시("실제로 발송물도 만들어줘 ... 라벨까지 첨부해서 메일
# 보내야지")로 자동화 범위를 요약 보기 -> **최종 생성**까지 넓혔다.
# 그 전까지는 되돌릴 수 없다는 이유로 의도적으로 사람이 눌렀다.
LABEL_FOLDER_PATH = (
    r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation"
    r"\12. 수출\FedEx 라벨"
)
DOWNLOAD_DIR = os.path.join(os.path.expanduser("~"), "Downloads")
# FedEx 트래킹 번호는 12자리가 기본이다(예: 876034602894).
_TRACKING_RE = re.compile(r"\b(\d{12})\b")


def _pdf_snapshot(folder: str) -> set:
    try:
        return {f for f in os.listdir(folder) if f.lower().endswith(".pdf")}
    except Exception:
        return set()


# ==============================================================
# 11단계) Tracking 번호 후처리 (SharePoint + 수출신고실적)
# ==============================================================
# FedEx arrange(라벨 생성)가 끝나면:
#   1. SharePoint APAC Stock Movements의 해당 TO 행들에 Tracking Number 기입
#   2. 수출신고실적의 B/L번호 칸에 같은 번호 기입
# 2026-08-25 사용자 지시. 라벨이 나온 뒤 사람이 실행한다:
#   python fedex_ship_watcher.py track <TO#> <FedEx Tracking번호>
# (rebalance_watcher 쪽 코드는 건드리지 않는다 - 이 파일에 독립 구현)

SHAREPOINT_SITE_PATH = "/sites/APACOperation"
SHAREPOINT_LIST_TITLE = "APAC Stock Movements"
SHAREPOINT_STOCK_MOVEMENTS_URL = (
    "https://syneron.sharepoint.com/sites/APACOperation/Lists/"
    "APAC%20Stock%20Movements/AllItems.aspx"
)

# SharePoint REST 기입(브라우저 세션의 fetch 사용 - rebalance_watcher의
# Delivery# 기입과 같은 방식). Tracking 컬럼의 내부 이름은 시트마다 다를 수
# 있어 먼저 리스트 필드에서 Title에 'Tracking'이 들어가는 것을 찾아 쓴다.
# 숫자형 컬럼이면 Number로 변환해 보낸다.


# 출고 완료 시 SharePoint Status에 넣는 값(실측 확인된 선택지: New/@Warehouse/Shipped)
SHAREPOINT_SHIPPED_STATUS = "Shipped"


def _backup_before_write(path: str) -> str:
    """엑셀 수정 전 백업 사본(.bak_타임스탬프)을 만들고 오래된 것은 3개만 남긴다
    (rebalance_watcher의 같은 이름 함수와 같은 규칙 - 이 파일에 독립 구현)."""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = f"{path}.bak_{ts}"
    shutil.copy2(path, backup_path)
    log(f"백업 생성: {backup_path}")
    try:
        folder = os.path.dirname(path) or "."
        prefix = os.path.basename(path) + ".bak_"
        olds = sorted(
            f for f in os.listdir(folder)
            if f.startswith(prefix) and re.fullmatch(r"\d{8}_\d{6}", f[len(prefix):])
        )
        for name in olds[:-3]:
            os.remove(os.path.join(folder, name))
            log(f"오래된 백업 정리: {name}")
    except Exception as e:
        log(f"[정보] 백업 정리 생략({e})")
    return backup_path


# 2026-09-11 도입 시 "RMA 포함, Purpose는 안 가림"이라고 문서화됐지만 실제
# 조건은 Destination=="WAY"뿐이었다. RMA(본사 반송)는 수출신고실적에
# Destination="FA LAB"로 기입되므로([[rebalance-rma-branch]]) 그 조건으로는
# 절대 안 걸린다 - 2026-09-16 코드 감사로 발견(실사례 없이 문서만 사실이던
# 경우, ship_confirm 확인 누락 사고와 같은 패턴). RMA도 목적지가 미국
# 본사(Marlborough)라 오라클 Tracking# 기입 대상이 맞으므로 여기에 포함한다.
# 2026-11-27: RMA 실적 Destination이 품번별(FA LAB/Refurb Center/Purchasing)로 나뉘어
# 기입되므로 나머지 둘도 포함(rebalance_watcher_playwright.RMA_DECLARATION_DESTINATIONS).
_ORACLE_TRACKING_DESTINATIONS = {"WAY", "FA LAB", "Refurb Center", "Purchasing"}


def update_export_declaration_bl(to_number: str, tracking_no: str) -> tuple[int, set[str]]:
    """수출신고실적에서 SO=TO# 행 전부의 B/L번호 칸을 tracking_no로 채운다.
    반환: (수정한 행 수(0이면 예외), 이 중 Destination이 WAY/FA LAB(RMA)인
    행들의 Delivery Number 집합 - 오라클 Manage Shipments Tracking # 후속
    기입 대상 판단용, 2026-09-11 사용자 지시)."""
    import openpyxl

    _backup_before_write(EXPORT_DECLARATION_PATH)
    wb = openpyxl.load_workbook(EXPORT_DECLARATION_PATH)
    ws = wb["Sheet1"]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())

    def _col(*names):
        for idx, h in enumerate(header):
            if h is None:
                continue
            norm = str(h).strip().lower().replace(" ", "")
            for n in names:
                if norm == n.lower().replace(" ", ""):
                    return idx
        return None

    so_i = _col("SO")
    bl_i = _col("B/L번호", "BL번호", "B_L번호")
    dest_i = _col("Destination")
    dn_i = _col("Delivery Number", "DeliveryNumber")
    if so_i is None or bl_i is None:
        raise ValueError(f"수출신고실적 컬럼을 못 찾음(SO={so_i}, B/L번호={bl_i})")

    updated = 0
    way_shipment_nos: set[str] = set()
    for row in ws.iter_rows(min_row=2):
        if so_i >= len(row):
            continue
        v = row[so_i].value
        if v is None or str(v).strip() != str(to_number).strip():
            continue
        ws.cell(row=row[0].row, column=bl_i + 1, value=str(tracking_no))
        updated += 1
        if dest_i is not None and dn_i is not None and dest_i < len(row) and dn_i < len(row):
            dest = str(row[dest_i].value or "").strip()
            dn_raw = str(row[dn_i].value or "").strip()
            if dest in _ORACLE_TRACKING_DESTINATIONS and dn_raw:
                for dn in re.split(r"[\/,]", dn_raw):
                    dn = dn.strip()
                    if dn:
                        way_shipment_nos.add(dn)
    if not updated:
        wb.close()
        raise ValueError(f"수출신고실적에서 TO {to_number} 행을 못 찾음 - "
                         f"B/L번호 기입 실패(행이 없음)")
    wb.save(EXPORT_DECLARATION_PATH)
    log(f"[엑셀] 수출신고실적 TO {to_number} {updated}행 B/L번호={tracking_no} 기입")
    return updated, way_shipment_nos


# ==============================================================
# 10단계) 라벨 -> 용마 답장 초안에 첨부/발송 (라벨 생성 후 호출)
# ==============================================================
def send_label_to_yongma_draft(to_number: str, label_pdf_path: str, *, send: bool = False):
    """발송 라벨을 **기존 용마 답장 초안**(rebalance_watcher가 CI 첨부까지 해서
    Drafts에 저장해둔 것)에 붙여 넣는다.

    2026-08-25 사용자 지시: "예약 잡는거 다 되면 발송라벨 용마 답장에 넣어서
    답장해주면 돼. 초안으로 저장되어있는거 발송해주면 될듯. 보통은 CI만
    들어가있으니까."

    - 초안 찾기: Outlook 임시보관함에서 제목에 TO#가 있는 메일.
    - 동작: 라벨 PDF 첨부 추가. send=True면 발송, False면 초안 갱신만(기본).
      외부 발송이므로 기본은 초안 갱신만 두고, 실측 후 자동 발송으로 전환한다."""
    import win32com.client

    if not os.path.exists(label_pdf_path):
        raise FileNotFoundError(f"라벨 파일이 없음: {label_pdf_path}")

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    # 2026-09-09 사고: 매칭 조건이 "제목에 TO#가 있고 Rebalance/RMA가 들어감"
    # 뿐이라, **알림 메일 초안**("[Rebalance TO 7881469] HTS Code 기본값 적용...")
    # 이 먼저 걸려 거기에 라벨이 붙어 발송됐다(수신자가 본인이라 외부 유출은
    # 없었지만 용마는 라벨을 못 받았다). 알림 초안은 제목이 '['로 시작하고
    # 수신자가 내부(ALERT_MAIL_TO)라 그 둘로 걸러낸다. 용마 답장 초안은 회신이라
    # 제목이 RE:로 시작한다.
    drafts = ns.GetDefaultFolder(16)   # 16 = olFolderDrafts
    items = drafts.Items               # .Items를 매번 새로 받으면 정렬/인덱스가 흔들린다
    target = None
    skipped = []
    for i in range(1, min(items.Count, 200) + 1):
        try:
            mail = items.Item(i)
        except Exception:
            continue
        if getattr(mail, "Class", None) != 43:
            continue
        subj = str(mail.Subject or "")
        if str(to_number) not in subj:
            continue
        if not ("Rebalance" in subj or "RMA" in subj.upper()):
            continue
        if subj.lstrip().startswith("["):
            skipped.append(subj[:50])      # 알림/진단 초안
            continue
        to_line = str(getattr(mail, "To", "") or "")
        if "candelamedical.com" in to_line.lower() and "@" not in to_line.replace(
                "candelamedical.com", ""):
            skipped.append(subj[:50])      # 사내 수신자만 있는 초안
            continue
        target = mail
        break
    if target is None:
        raise RuntimeError(
            f"임시보관함에서 TO {to_number}의 용마 답장 초안을 못 찾음 - "
            f"용마 CI 답장 초안이 만들어졌는지 확인 필요"
            + (f" (알림 초안으로 보고 건너뛴 것: {skipped})" if skipped else ""))
    if skipped:
        log(f"  [정보] 알림 초안 {len(skipped)}건은 건너뛰고 용마 답장을 골랐습니다")

    # 이미 붙어 있으면 다시 붙이지 않는다(발송 실패 후 재시도 시 중복 첨부 방지).
    label_name = os.path.basename(label_pdf_path)
    already = False
    try:
        for j in range(1, target.Attachments.Count + 1):
            if str(target.Attachments.Item(j).FileName) == label_name:
                already = True
                break
    except Exception:
        pass
    if already:
        log(f"[용마] 라벨이 이미 첨부돼 있음 - 재첨부 생략({label_name})")
    else:
        target.Attachments.Add(label_pdf_path)
        try:
            target.Save()
        except Exception:
            pass
    if send:
        # Send() 직후에는 아이템이 보낸편지함으로 옮겨져 Subject/EntryID 접근이
        # "The item has been moved or deleted."로 실패한다(2026-08-27 실측) -
        # 보내기 **전에** 로그에 쓸 값을 미리 읽어둔다.
        entry_id = target.EntryID
        subject = str(target.Subject or "")
        try:
            target.Send()
        except Exception as e:
            # 2026-08-27 실측: Outlook 읽기창에서 인라인 답장으로 열려 있는 초안은
            # COM Send가 막힌다("This method can't be used with an inline response
            # mail item."). 복사본은 일반 MailItem이라 발송된다 - 원본 초안은
            # 남으므로(임의 삭제 안 함) 사람이 나중에 지우면 된다.
            if "inline response" not in str(e):
                raise
            # 2026-09-04 실측: Copy()를 떠도 **복사본 역시 인라인 답장**이라
            # 같은 오류로 막힌다(TO 7878369에서 폴백까지 실패). 그래서 원본
            # 회신에서 ReplyAll로 **새 메일을 만들어** 초안의 본문/첨부를 옮겨
            # 담아 보낸다. 인라인 여부는 Outlook 읽기창 상태에 달려 있어서
            # 초안을 만드는 시점에는 막을 수 없다.
            log("  [정보] 인라인 답장이라 직접 발송 불가 - 원본에서 새 답장을 "
                "만들어 보냅니다")
            _send_as_fresh_reply(to_number, target, subject, label_name)
            return entry_id
        log(f"[용마] 답장 초안 발송: '{subject}' + 라벨 {label_name}")
        return entry_id
    target.Save()
    log(f"[용마] 답장 초안에 라벨 첨부(미발송): '{target.Subject}' + "
        f"{os.path.basename(label_pdf_path)}")
    return target.EntryID


# ==============================================================
# 파이프라인 + CLI
# ==============================================================


def _parse_boxes_arg(raw: str) -> list[dict]:
    """--boxes 값을 파싱한다. JSON이 정석이지만 PowerShell/CMD에서 큰따옴표를
    escape하기 번거로워 사용자가 작은따옴표로 넣는 경우가 잦다
    (예: "[{'weight':0.81,'L':61,'W':47,'H':8}]") - 그 표기도 받아준다."""
    try:
        packages = json.loads(raw)
    except Exception:
        import ast
        packages = ast.literal_eval(raw)
    if isinstance(packages, dict):
        packages = [packages]
    if not isinstance(packages, list) or not packages:
        raise ValueError(f"--boxes 형식이 잘못됨: {raw!r}")
    for p in packages:
        if not isinstance(p, dict) or not p.get("weight"):
            raise ValueError(f"--boxes 각 박스에 weight(kg)가 있어야 함: {p!r}")
    return packages


def _resolve_packages(args) -> list[dict]:
    """ship 모드에서 쓸 박스 제원을 정한다.

    2026-08-27: 예전에는 --boxes가 없으면 목업 제원(12kg/50x40x30)으로 그냥
    진행했는데, 그 값이 그대로 FedEx 발송물에 올라가는 구조라 위험하다
    (요금/서비스 계산도 무게로 달라진다). 이제는
      1) --boxes가 있으면 그 값
      2) 없고 --to가 있으면 용마 회신을 찾아 parse_yongma_dims로 추출
      3) 둘 다 안 되면 **진행하지 않고 중단**
    으로 바꿨다. 자동 트리거 경로(rebalance_watcher._start_fedex_arrangement)와
    같은 데이터를 쓰게 되므로 수동/자동 결과가 어긋나지 않는다."""
    if args.boxes:
        packages = _parse_boxes_arg(args.boxes)
        log(f"[정보] --boxes 제원 사용: {packages}")
        return packages
    if args.stop in ("login", "shipnow", "address"):
        # 6단계 전에 멈추는 실측용 실행은 제원이 필요 없다.
        return []
    if not args.to:
        raise ValueError("박스 제원이 없습니다 - --boxes로 직접 넣거나 "
                         "--to <TO번호>로 용마 회신에서 자동 추출하세요")
    body = _find_yongma_reply_body(args.to)
    if not body:
        raise ValueError(f"용마 폴더에서 TO {args.to} 회신을 못 찾음 - "
                         f"--boxes로 제원을 직접 넣어주세요")
    packages = parse_yongma_dims(body)
    if not packages:
        raise ValueError(f"TO {args.to} 용마 회신에서 박스 무게/크기를 못 뽑음 - "
                         f"--boxes로 제원을 직접 넣어주세요")
    if any(p.get("weight") is None for p in packages):
        raise ValueError(f"용마 회신 파싱 결과에 무게 없는 박스가 있음({packages}) - "
                         f"--boxes로 제원을 직접 넣어주세요")
    log(f"[정보] --boxes 미지정 - 용마 회신에서 추출한 제원 사용: {packages}")
    return packages


