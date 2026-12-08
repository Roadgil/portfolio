import os
import re
import json
import shutil
import hashlib
from collections import defaultdict
from datetime import datetime, timedelta

import pdfplumber
from openpyxl import load_workbook

# 영업일 계산용 한국 공휴일: holidays 라이브러리 있으면 자동(설·추석·대체공휴일 포함),
# 없으면 주말만 제외하도록 안전하게 fallback
try:
    import holidays as _holidays
    _yr = datetime.now().year
    _KR_HOLIDAYS = _holidays.SouthKorea(years=range(_yr - 1, _yr + 3))
except Exception:
    _KR_HOLIDAYS = set()


# =========================================================
# ✅ 설정
# =========================================================
PDF_DIR = r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\10. 수입\수입신고필증_자동화"
EXCEL_FILE = r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\10. 수입\수입신고실적(20260211)자동화.xlsx"
SHEET_NAME = r"수입신고실적(20260211)"
BACKUP_DIR = r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\10. 수입\백업"

PROCESSED_DB = os.path.join(os.path.dirname(EXCEL_FILE), "_processed_pdfs.json")

WINDOW_DAYS = 14
SKIP_IF_AMBIGUOUS = False
PROTECTED_COLS = {"본사선적일자", "자재코드", "자재명", "수량"}
# 2026-07-07: "용마입고"(+2영업일 추정치) 컬럼은 "용마 실제 입고"로 개명되어
# 이제 otbi_receipt_updater.py가 Fusion 실데이터로만 채운다. 이 스크립트는
# 더 이상 이 컬럼에 쓰지 않는다(추정치 로직은 검증 기간 동안 잠시 남겨두되
# 결과를 엑셀에 반영하지 않음 — OTBI 파이프라인이 안정화되면 완전히 제거 예정).
PROTECTED_COLS.add("용마입고")

# 2026-10-01: TO/오라클 배송(Delivery Number) 플로우를 안 타는 "직접발송" 특례 건.
# fill_new_rows의 매칭 키(Delivery Number+자재코드)가 아예 없어서 평소엔 조용히
# 스킵되는 케이스 -> B/L(AWB/HAWB)번호로 식별해서 빈 행 채움 대신 새 행을 직접 추가한다.
# 키: normalize_bl_no()로 정규화한 B/L(AWB/HAWB)번호.
# item_codes: 이 건에서 나올 거라 예상되는 자재코드(없는 코드가 섞여 나오면 스킵하고 경고 로그).
DIRECT_ARRANGE_OVERRIDES = {
    "K233899": {
        "ship_from": "SHA",
        "item_codes": {"9914-00-9092"},
        # 2026-10-08: Commercial Invoice의 SO NO.(7로 시작)=TO, NUMBER/DELIVERY=Delivery Number
        "so_number": 7882253,
        "delivery_number": 9982955,
        "remark": "SPOT_ICN_21893 / HAWB K233899, 말레이시아발 직접발송(EXW), TO/Delivery는 Invoice 기준",
    },
}

# 2026-11-24: 관세법인이 필증 비고란 DELIVERY NO.를 잘못 적어 (Delivery+자재코드) 매칭이
# 영영 안 되는 건의 정정표. 키: 하이픈 뺀 신고번호, 값: 실적 빈칸 행의 실제 Delivery Number 목록.
# - 4482026722291M(BRU00008655, VBEAM PERFECTA S/N 8430/8431/8435): 필증엔 10083776(11/3 선적
#   4482026722132M의 번호)으로 적힘 → 실제는 10092664 (SO 7986014, 11/17 선적)
DELIVERY_FIX_BY_DECL = {
    "4482026722291M": ["10092664"],
}

# 2026-10-14: 독일 Zimmer(Cryo 7 완제품·부품) 직수입. 오라클 TO가 아니라 Zimmer에 직접 PO를 내는
# 건이라 Delivery Number가 없어 fill_new_rows 매칭에 안 걸리고 조용히 스킵됐다.
# 무역거래처가 ZIMMER인 필증은 직접발송 특례처럼 품목마다 새 행을 신고일자 순서 자리에 넣는다.
# - 단가/금액: 필증이 EUR라 필증 56번 환율로 원화 환산해 기입(다른 행과 같은 KRW 기준),
#   원래 EUR 값과 환율은 REMARK에 남긴다.
# - PO 번호는 필증에 없다 -> ZIMMER_AWB_PO_FILE(B/L -> PO 메모)에 있으면 REMARK에 붙인다.
#   FedEx 어레인지할 때 AWB가 정해지면 이 파일에 한 줄 추가해 두면 된다.
ZIMMER_SHIP_FROM = "ZIMMER"
ZIMMER_AWB_PO_FILE = os.path.join(os.path.dirname(EXCEL_FILE), "_zimmer_awb_po.json")
ZIMMER_TRADER_RE = re.compile(r"14\s*무역거래처\s*ZIMMER", re.I)
_ZIM_QTY_RE = re.compile(r"(?<![\w.])(\d[\d,]*)\s+([A-Z]{1,4})\s+(\d[\d,]*(?:\.\d+)?)\s+(\d[\d,]*(?:\.\d+)?)\s*$")
_ZIM_SN_RE = re.compile(r"(?:S/N\s*:?|SN#)\s*(\S+)", re.I)
_ZIM_STOP_RE = re.compile(r"^(?:\(NO\.|38\s*세번부호|==|발 행 번|\* 본|세관\.과|1란|\d+란 을지)")
_ZIM_PAY_RE = re.compile(r"[A-Z]{3}-([A-Z]{3})-(\d[\d,]*(?:\.\d+)?)-")

# 2026-10-19: SJ관세사무소(sjc@sjcus.co.kr) 통관 건 - 주로 DCD 캔(FIN101110, 미국 Precision Impacts 직수입, DHL DDP).
# outlook_imp_pdf_saver.py가 "발신 도메인 sjcus.co.kr + 본문에 '수입신고필증' + PDF 첨부" 메일의 PDF를
# `_SJ_<수신일시>_<원본파일명>.pdf` 로 저장한다. 원본 파일명은 IMP_...가 아닐 수도 있다(스캔본 S28BW-... 등).
# 인천관세법인 필증과 서식이 달라(란번호/총란수 구조·Delivery No 없음) 일반 경로에선 품목이 안 읽히고,
# Delivery Number가 없어 빈 행 채움에도 안 걸린다 -> Zimmer처럼 품목(란)마다 새 행을 신고일자 순서 자리에 넣는다.
# - 단가/금액: 필증이 USD라 필증 56번 환율로 원화 환산(다른 행과 같은 KRW 기준), 외화 원값·환율은 REMARK에 남김.
# - 텍스트가 없는 스캔 PDF는 easyocr로 읽고, 합계 검증(결제금액/총과세가격)이 안 맞으면 추측 기입 없이 수동 확인.
SJ_FILE_PREFIX = "_SJ_"
SJ_SHIP_FROM = "PRECISION"
SJ_TRADER_DEFAULT = "PRECISION IMPACTS LLC (US) / USPRECIS0262G"
SJ_KNOWN_NAMES = {"FIN101110": "CANISTER HFO-R1234 ZE/950G, ALUM,15 PACK"}
_SJ_ITEM_RE = re.compile(
    r"^\s*(\S+)\s+(.*?)\s*(\d[\d,]*)\s+([A-Z]{2,4})\s+(\d[\d,]*(?:\.\d+)?)\s+(\d[\d,]*(?:\.\d+)?)\s*$")


# =========================================================
# ✅ 통관 알림 메일 설정
# =========================================================

# 자재코드(normalize 후) → 이메일에 표시할 제품명
# 9SYS7751-CNDL은 normalize_item_code()가 -CNDL을 제거하므로 키는 9SYS7751
ALERT_CODE_NAMES = {
    "9914-CE-9036": "GMPP",
    "9914-VT-0300": "Vbeam",
    "9SYS7751":     "놀리스",
    "9914-JB-9060": "피코웨이",
}

ALERT_TO = [
    "ckserviceteam@candelamedical.com",
    "CKSalesTeam@candelamedical.com",
    "CK_clinical@syneron.onmicrosoft.com",
]

ALERT_CC = [
    "CK-Operation@syneron.onmicrosoft.com",
]

# 발송 이력 저장 파일 (중복 발송 방지 — 신고번호 기준)
ALERT_SENT_DB = os.path.join(os.path.dirname(EXCEL_FILE), "_alert_sent.json")

# 2026-11-23 사용자 요청: 수정신고가 실적 파일에 반영되면(REMARK '수정신고 반영') 재무
# Younjin Lee 이사님께 안내 메일 '초안'을 만든다(자동발송 안 함, 필증 PDF 첨부).
# 중복 방지 키는 ALERT_SENT_DB에 "수정신고:<신고번호>:<PDF sha>"로 같이 저장한다
# (같은 신고번호라도 정정 필증이 또 바뀌면 sha가 달라져 새 초안이 생긴다).
CORRECTION_MAIL_TO = ["younjinl@candelamedical.com"]
CORRECTION_MAIL_CC = []

# 2026-11-26 사용자 요청: Zimmer 직수입 필증이 실적 파일에 처음 반영되면(=통관 완료) 용마
# 김기훈·유용호님께 "이 PO 번호(+PR 번호)로 입고 잡아달라" 메일을 보낸다.
# - PO: _zimmer_awb_po.json(AWB→PO 메모) → 없으면 Zimmer PO 건별 폴더명에서 AWB로 찾음
# - PR: _zimmer_po_pr.json(PO→PR) → 없으면 폴더명 'PR KRR… - PO KR…'에서 찾음
# - PO·PR을 전부 찾았으면 바로 발송, 하나라도 못 찾으면 '초안'만 저장(틀린 번호 발송 방지)
# - 중복 방지 키: ALERT_SENT_DB "Zimmer용마입고:<신고번호>" + 보낸편지함 같은 AWB 제목 확인
ZIMMER_YONGMA_TO = ["y7221063@yongmalogis.co.kr", "y7225055@yongmalogis.co.kr"]  # 김기훈, 유용호
ZIMMER_YONGMA_CC = ["miaej@candelamedical.com"]  # 장미애 (Zimmer 건 공통 CC)
ZIMMER_YONGMA_SEND_MODE = "send"  # "send"=PO/PR 다 찾으면 바로 발송, "draft"=항상 초안
ZIMMER_PO_PR_FILE = os.path.join(os.path.dirname(EXCEL_FILE), "_zimmer_po_pr.json")
ZIMMER_PO_ROOT = r"C:\Users\yoongil.chae\OneDrive - Candela\Syneron-Candela Korea - Operation\08. Zimmer PO"

# 2026-08-10 사용자 요청: 자동 발송/초안 메일 글꼴을 굴림 -> 맑은 고딕으로 통일.
# 평문(.Body)으로 만들면 Outlook의 평문 기본 글꼴을 따라가므로 HTML로 만든다.
MAIL_FONT_CSS = "font-family:'맑은 고딕',Malgun Gothic,sans-serif;font-size:10.0pt"


def mail_text_to_html(text: str) -> str:
    """평문 본문을 맑은 고딕 HTML로 감싼다.
    HTML은 연속 공백을 하나로 줄이므로, 품목 목록의 정렬이 뭉개지지 않도록
    2칸 이상 연속 공백은 &nbsp;로 보존한다."""
    import html as html_module
    import re as re_module
    esc = html_module.escape(str(text or ""))
    esc = esc.replace("\r\n", "\n").replace("\r", "\n")
    esc = re_module.sub(r"  +", lambda mm: "&nbsp;" * len(mm.group()), esc)
    esc = esc.replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
    return f'<div style="{MAIL_FONT_CSS}">' + esc.replace("\n", "<br>") + "</div>"


# =========================================================
# 유틸
# =========================================================
def log(msg):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    try:
        print(line)
    except UnicodeEncodeError:  # cp949 콘솔/파이프에서 ⚠️ 등 출력 시 멈추지 않게(2026-11-24)
        import sys
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        print(line.encode(enc, errors="replace").decode(enc, errors="replace"))

def safe_float(x):
    try:
        if x is None:
            return 0.0
        s = str(x).strip()
        if s == "":
            return 0.0
        return float(s.replace(",", ""))
    except:
        return 0.0

def safe_int(x):
    try:
        if x is None:
            return 0
        s = str(x).strip()
        if s == "":
            return 0
        return int(s.replace(",", ""))
    except:
        return 0

def parse_ymd(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()

    s = str(value).strip()
    if not s:
        return None

    m = re.match(r"(\d{4})[-/](\d{2})[-/](\d{2})", s)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))).date()
        except:
            return None
    return None

def add_business_days(start_date, n, holidays=_KR_HOLIDAYS):
    """start_date 다음 영업일(주말·공휴일 제외)로 n일 뒤 날짜 반환.
    예: 신고일이 목요일이면 +2영업일 → 다음 주 월요일
    """
    d = start_date
    added = 0
    while added < n:
        d += timedelta(days=1)
        if d.weekday() >= 5:   # 토(5)·일(6)
            continue
        if d in holidays:      # 공휴일
            continue
        added += 1
    return d

def backup_excel():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = os.path.join(BACKUP_DIR, f"backup_{ts}.xlsx")
    shutil.copy(EXCEL_FILE, backup_path)
    log(f"백업 완료: {backup_path}")

def load_processed_db():
    if os.path.exists(PROCESSED_DB):
        try:
            with open(PROCESSED_DB, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_processed_db(db):
    with open(PROCESSED_DB, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, indent=2)

def file_fingerprint(path):
    st = os.stat(path)
    size = st.st_size
    mtime = int(st.st_mtime)

    h = hashlib.sha256()
    with open(path, "rb") as f:
        chunk = f.read(2 * 1024 * 1024)
        h.update(chunk)

    return {"size": size, "mtime": mtime, "sha256_2mb": h.hexdigest()}

def normalize_decl_no(decl_no: str) -> str:
    return (decl_no or "").replace("-", "").strip()

def is_valid_decl_no(x: str) -> bool:
    """신고번호처럼 보이는 값만 True.
    예: 44820-26-720326M / 4482026720326M
    """
    s = normalize_decl_no(x or "")
    return bool(re.fullmatch(r"\d{13,14}[A-Z]", s))

def normalize_item_code(code) -> str:
    """자재코드(Item Code) 매칭용 정규화."""
    if code is None:
        return ""
    # 리스트가 들어오는 경우 방어 처리
    if isinstance(code, list):
        code = code[0] if code else ""
    s = str(code).strip().upper()
    if not s:
        return ""
    if s.startswith("'"):
        s = s[1:]
    s = s.replace("–", "-").replace("—", "-").replace("−", "-")
    parts = s.split()
    if not parts:
        return ""
    s = parts[0]
    for suf in ("-CNDL",):
        if s.endswith(suf):
            s = s[: -len(suf)]
    return s

def append_remark(existing, msg):
    existing = "" if existing is None else str(existing).strip()
    msg = str(msg).strip()
    if not existing:
        return msg
    if msg in existing:
        return existing
    return existing + " | " + msg


# =========================================================
# ✅ 통관 알림 메일 — 발송 이력 관리
# =========================================================
def load_alert_sent_db() -> set:
    if os.path.exists(ALERT_SENT_DB):
        try:
            with open(ALERT_SENT_DB, "r", encoding="utf-8") as f:
                return set(json.load(f))
        except:
            return set()
    return set()

def save_alert_sent_db(sent: set) -> None:
    with open(ALERT_SENT_DB, "w", encoding="utf-8") as f:
        json.dump(sorted(sent), f, ensure_ascii=False, indent=2)


# =========================================================
# ✅ 통관 알림 메일 — 발송 함수
# =========================================================
def send_customs_alert(pdf_filename: str, matched_items: list, sent_db: set) -> bool:
    """
    matched_items: [{"자재코드": ..., "제품명": ..., "수량": float, "신고번호": ...,
                     "용마입고": ..., "AWB": ...}, ...]
    - 신고번호 단위로 메일 1통 발송 (감시 코드 여러 개여도 한 통에 묶음)
    - 품목을 AWB(B/L(AWB)번호)별 섹션으로 묶어 표시 → 동일 품목이 여러 건
      들어와도 AWB로 구분 가능 (예: 10대 + 10대를 20대로 오인하지 않음)
    - 중복 방지: sent_db에 신고번호가 있으면 스킵
    - 발송 성공 시 sent_db에 신고번호 추가
    """
    if not matched_items:
        return False

    신고번호 = matched_items[0]["신고번호"]

    # ✅ 중복 방지
    if 신고번호 in sent_db:
        log(f"[SKIP 메일] 이미 발송한 신고번호: {신고번호}")
        return False

    # AWB → 자재코드별 수량 합산 (AWB 등장 순서 / 코드 등장 순서 유지)
    from collections import OrderedDict
    by_awb = OrderedDict()
    for it in matched_items:
        awb = (str(it.get("AWB") or "").strip()) or "(AWB 미상)"
        code = it["자재코드"]
        if awb not in by_awb:
            by_awb[awb] = OrderedDict()
        if code not in by_awb[awb]:
            by_awb[awb][code] = {"제품명": it["제품명"], "수량": 0.0}
        by_awb[awb][code]["제품명"] = it["제품명"]
        by_awb[awb][code]["수량"] += it["수량"]

    # AWB별 섹션 구성
    sections = []
    grouped_codes = []  # 로그용
    for awb, codes in by_awb.items():
        lines = [f"[AWB: {awb}]"]
        for code, info in codes.items():
            grouped_codes.append(code)
            qty_val = info["수량"]
            qty_str = str(int(qty_val)) if qty_val == int(qty_val) else str(qty_val)
            lines.append(f"  • {info['제품명']} ({code}) : {qty_str}대")
        sections.append("\n".join(lines))

    # 섹션 사이를 구분선으로 연결 (AWB가 2개 이상이면 자연스럽게 분리)
    divider = "─────────────────────"
    item_block = f"\n{divider}\n".join(sections)

    try:
        import win32com.client as _win32
        outlook = _win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem

        mail.To = "; ".join(ALERT_TO)
        mail.CC = "; ".join(ALERT_CC)
        용마입고 = matched_items[0].get("용마입고", "")

        mail.Subject = "[통관 완료] 입고 안내"
        mail.HTMLBody = mail_text_to_html(
            f"Dear all,\n\n"
            f"아래 제품이 통관 완료되었습니다.\n"
            f"용마에 {용마입고} 입고되니 업무에 참고 부탁드립니다.\n\n"
            f"{divider}\n"
            f"{item_block}\n"
            f"{divider}\n\n"
            f"감사합니다.\n"
            f"채윤길 드림"
        )
        # 자동 발송하지 않고 임시보관함(Drafts)에 초안으로 저장한다 — 검토 후 직접 [보내기].
        mail.Save()

        sent_db.add(신고번호)  # ✅ 초안 생성 이력 등록(중복 생성 방지)
        log(f"✉️ 알림 메일 초안 저장(검토 후 직접 발송): {grouped_codes} | "
            f"AWB {list(by_awb.keys())} | 신고번호 {신고번호}")
        return True

    except Exception as e:
        log(f"⚠️ 알림 메일 초안 저장 실패: {e}")
        return False


# =========================================================
# ✅ 수정신고 안내 메일 초안 (재무 Younjin Lee 이사님) - 2026-11-23
# =========================================================
def _fmt_val(v):
    if v is None or str(v).strip() == "":
        return "(빈칸)"
    if isinstance(v, float) and v == int(v):
        v = int(v)
    if isinstance(v, int):
        return f"{v:,}"
    if isinstance(v, datetime):
        return v.strftime("%Y/%m/%d")
    return str(v).strip()


def build_correction_mail_body(info: dict) -> str:
    """info: {신고번호, B/L번호, 신고일자, pdf_file, rows_updated, changes:[{자재코드, 자재명, 항목, 전, 후}]}"""
    divider = "─────────────────────"
    lines = [
        "이사님 안녕하세요,",
        "",
        "아래 수입신고 건이 수정신고(정정)되어 수입신고실적 파일에 반영했습니다.",
        "업무에 참고 부탁드립니다.",
        "",
        divider,
        f"  • 수입신고번호 : {info.get('신고번호', '')}",
        f"  • B/L(AWB)번호 : {info.get('B/L번호', '') or '-'}",
        f"  • 신고일자     : {info.get('신고일자', '') or '-'}",
        f"  • 반영 행 수   : {info.get('rows_updated', 0)}행",
        f"  • 수정 필증    : {info.get('pdf_file', '')} (첨부)",
        divider,
        "",
    ]
    changes = info.get("changes") or []
    if changes:
        lines.append("[실적 파일 변경 내역]")
        for c in changes:
            name = f" {c['자재명']}" if c.get("자재명") else ""
            lines.append(f"  • {c['자재코드']}{name} / {c['항목']} : {_fmt_val(c['전'])} → {_fmt_val(c['후'])}")
    else:
        lines.append("※ 실적 파일 기준으로 값이 바뀐 항목은 없습니다 (금액·HS·세율 등 동일, 필증만 재발행).")
    lines += ["", "감사합니다.", "채윤길 드림"]
    return "\n".join(lines)


def create_correction_draft(info: dict, sent_db: set, save: bool = True) -> bool:
    """수정신고 안내 초안 생성. save=False면 만들어 보고 저장 없이 닫는다(테스트용)."""
    key = f"수정신고:{info.get('신고번호_norm') or info.get('신고번호')}:{info.get('sha', '')}"
    if save and key in sent_db:
        log(f"[SKIP 수정신고 메일] 이미 초안 만든 건: {info.get('신고번호')}")
        return False
    try:
        import win32com.client as _win32
        outlook = _win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = "; ".join(CORRECTION_MAIL_TO)
        if CORRECTION_MAIL_CC:
            mail.CC = "; ".join(CORRECTION_MAIL_CC)
        bl = info.get("B/L번호") or ""
        mail.Subject = f"[수정신고] 수입신고 {info.get('신고번호', '')}" + (f" (AWB {bl})" if bl else "") + " 정정 반영 안내"
        mail.HTMLBody = mail_text_to_html(build_correction_mail_body(info))
        pdf_path = info.get("pdf_path")
        if pdf_path and os.path.exists(pdf_path):
            mail.Attachments.Add(pdf_path)
        if not save:
            mail.Close(1)  # olDiscard
            return True
        mail.Save()  # 자동발송 안 함 - 임시보관함 초안
        sent_db.add(key)
        log(f"✉️ 수정신고 안내 초안 저장(Younjin Lee 이사님, 검토 후 직접 발송): "
            f"신고번호 {info.get('신고번호')} / 변경 {len(info.get('changes') or [])}건")
        return True
    except Exception as e:
        log(f"⚠️ 수정신고 안내 초안 저장 실패({info.get('신고번호')}): {e}")
        return False


# =========================================================
# ✅ 헤더(컬럼명) 행 자동 탐지
# =========================================================
def find_header_row(ws, required_headers, max_scan_rows=30):
    best_row = None
    best_score = -1

    req = [str(x).strip() for x in required_headers]

    for r in range(1, min(max_scan_rows, ws.max_row) + 1):
        values = []
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            values.append(str(v).strip())

        if not values:
            continue

        score = sum(1 for h in req if h in values)
        if score > best_score:
            best_score = score
            best_row = r

    if best_row is None or best_score < 4:
        raise ValueError(
            f"헤더 행을 찾지 못했습니다. (스캔 1~{max_scan_rows}행, 매칭최대={best_score})\n"
            f"엑셀 상단에 컬럼명이 있는 행을 확인해 주세요."
        )

    return best_row

def build_header_map(ws, header_row):
    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v is None:
            continue
        name = str(v).strip()
        if name:
            col_map[name] = c
    return col_map


# =========================================================
# PDF 파싱
# =========================================================
def extract_text_all_pages(pdf_path):
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text += t + "\n"
    return text

def _is_plausible_bl(s: str) -> bool:
    if not s:
        return False
    s = s.strip().upper()
    if not re.fullmatch(r"[0-9A-Z\-]+", s):
        return False
    if len(s) >= 6:
        return True
    if "-" in s and len(s) >= 5:
        return True
    return False

def _split_bl_suffix(token: str):
    """B/L 토큰에서 (분할:A) 같은 접미사를 분리. 반환: (base_upper, suffix)
    예: '7386645372(분할:A)' → ('7386645372', '(분할:A)')
    """
    token = token.strip()
    m = re.match(r"([0-9A-Za-z\-]+)(\(.*\))?$", token)
    if m:
        return m.group(1).upper(), (m.group(2) or "")
    return token.upper(), ""

def extract_bl_number(text: str) -> str:
    m = re.search(r"4\s*B/L\(AWB\)번호[^\n]*\n\s*(\S+)", text)
    if m:
        base, suffix = _split_bl_suffix(m.group(1))
        if _is_plausible_bl(base):
            return base + suffix

    m2 = re.search(r"4\s*B/L\(AWB\)번호\s+(\S+)", text)
    if m2:
        base, suffix = _split_bl_suffix(m2.group(1))
        if base != "5" and _is_plausible_bl(base):
            return base + suffix

    m3 = re.search(r"27\s*MASTER\s*B/L번호\s*([0-9A-Z\-]+)", text)
    if m3:
        cand = m3.group(1).strip().upper()
        if _is_plausible_bl(cand):
            return cand

    return ""

def parse_pdf(pdf_path):
    text = extract_text_all_pages(pdf_path)

    decl_m = re.search(r"\b(\d{5}-\d{2}-\d{6,7}[A-Z])\b", text)
    신고번호_raw = decl_m.group(1).strip() if decl_m else ""
    신고번호 = normalize_decl_no(신고번호_raw)

    decl_date_m2 = re.search(r"2\s*신고일.*?(\d{4}/\d{2}/\d{2})", text, re.DOTALL)
    decl_date_m = re.search(r"\b(\d{4}/\d{2}/\d{2})\b", text)
    신고일자 = decl_date_m2.group(1).strip() if decl_date_m2 else (decl_date_m.group(1).strip() if decl_date_m else "")

    신고일_dt = None
    if 신고일자:
        try:
            신고일_dt = datetime.strptime(신고일자, "%Y/%m/%d").date()
        except:
            신고일_dt = None

    arr_m = re.search(r"6\s*입항일\s*([0-9]{4}/[0-9]{2}/[0-9]{2})", text)
    입항일 = arr_m.group(1).strip() if arr_m else ""
    입항일_dt = None
    if 입항일:
        try:
            입항일_dt = datetime.strptime(입항일, "%Y/%m/%d").date()
        except:
            입항일_dt = None

    용마입고 = ""
    if 신고일_dt:
        용마입고 = add_business_days(신고일_dt, 2).strftime("%Y/%m/%d")

    bl_final = extract_bl_number(text)

    hs_m = re.search(r"38\s*세번부호\s*([0-9\.\-]+)", text)
    hs_code = hs_m.group(1).strip() if hs_m else ""

    trade_m = re.search(r"14\s*무역거래처\s+(.+)", text)
    trade_partner = trade_m.group(1).strip() if trade_m else ""

    export_m = re.search(r"25\s*적출국\s+([A-Z]{2})", text)
    export_country = export_m.group(1).strip() if export_m else ""

    duty_rate_m = re.search(r"\n관\s+([0-9]+\.[0-9]+)", text)
    duty_rate = duty_rate_m.group(1).strip() if duty_rate_m else ""

    origin_m = re.search(r"46\s*원산지\s+([A-Z]{2})", text)
    origin_code = origin_m.group(1).strip() if origin_m else ""

    # ============================================================
    # 🌟 추가 1: 세관기재란에서 Delivery Number(복수 가능) 추출
    # - 예: DELIVERY NO.9865516,9863830  (2개/3개/그 이상 가능)
    # - 콤마/공백/줄바꿈 섞여도 숫자 토큰을 모두 추출
    # ============================================================
    del_m = re.search(r"DELIVERY\s*NO\.?\s*([0-9,\s]+)", text, re.IGNORECASE)
    raw_dn = del_m.group(1) if del_m else ""
    delivery_numbers = re.findall(r"\d+", raw_dn) if raw_dn else []
    # 하위호환: 기존 단일 필드도 유지(첫 번째 값)
    pdf_delivery = delivery_numbers[0] if delivery_numbers else ""

    # ============================================================
    # 🌟 수입요건확인(48번 항목) 추출 로직
    #
    # PDF 텍스트 실제 구조:
    #   72-2305012600316303          ← 발급서류번호 (수입요건확인 바로 윗 줄)
    #   수입요건확인 표준통관예정보고서(의료기기)
    #   48
    #   (발급서류명)
    #
    # → 발급서류번호(윗 줄)와 발급서류명(같은 줄)을 모두 추출
    # ============================================================
    requirement = "N"

    # ① 수입요건확인 바로 윗 줄에서 발급서류번호 추출 (숫자+하이픈만 있는 줄)
    doc_num = ""
    m_doc_num = re.search(r"([\d][\d\-]+)\n수입요건확인", text)
    if m_doc_num:
        cand = m_doc_num.group(1).strip()
        if re.match(r"^\d[\d\-]+$", cand) and "-" in cand and len(cand) >= 8:
            doc_num = cand

    # ② 수입요건확인 ~ (발급서류명) 사이에서 발급서류명 추출
    doc_name = ""
    m_req = re.search(r"수입요건확인(.*?)\(발급서류명\)", text, re.DOTALL)
    if m_req:
        raw_val = m_req.group(1)
        val = re.sub(r"\s+", " ", raw_val).strip()
        val = re.sub(r"\b48\b|\b49\b", "", val).strip()
        if val:
            doc_name = val

    # ③ 두 값 조합
    parts = [p for p in [doc_num, doc_name] if p]
    if parts:
        requirement = "\n".join(parts)
    # ============================================================

    # ---------- Item parsing (robust; pdf text order may vary) ----------
    items = []
    
    block_pat = re.compile(r"\(NO\.\s*\d+\)\s*", re.IGNORECASE)
    code_pat = re.compile(r"\b\d{4}-\d{2}-\d{4}\b")
    # FIN101204, SBA101506, 9APP7748-CNDL 같은 변형 코드 대응
    line_code_pat = re.compile(r"(?m)^[ \t]*([0-9A-Z][0-9A-Z\-]{3,25})\s*=")
    numline_pat = re.compile(r"(?P<qty>\d+(?:\.\d+)?)\s+(?P<uom>[A-Z]{1,5})\s+(?P<unit_price>[\d,]+)\s+(?P<amount>[\d,]+)")

    # 1. '란(Section)' 단위로 텍스트 묶기 (여러 페이지에 걸친 동일 '란' 병합)
    lan_dict = {}
    lan_parts = re.split(r"란번호\s*/\s*총란수\s*:\s*(\d{3})\s*/\s*\d{3}", text)
    if len(lan_parts) > 1:
        for i in range(1, len(lan_parts), 2):
            lan_num = lan_parts[i]
            lan_text = lan_parts[i+1]
            if lan_num not in lan_dict:
                lan_dict[lan_num] = ""
            lan_dict[lan_num] += lan_text
    else:
        lan_dict["001"] = text

    for lan_num, lan_text in lan_dict.items():
        # 2. 란 단위의 원산지 추출
        lan_origin = ""
        m_lan_ori = re.search(r"원산지[\s\S]{0,50}?([A-Z]{2})-[A-Z]", lan_text)
        if m_lan_ori:
            lan_origin = m_lan_ori.group(1)
        else:
            m_lan_ori2 = re.search(r"원산지\s*([A-Z]{2})\b", lan_text)
            if m_lan_ori2:
                lan_origin = m_lan_ori2.group(1)

        # 🌟 란 단위 수입요건확인(48번) 추출
        # PDF 구조: 발급서류번호(윗 줄) + 수입요건확인 발급서류명(같은 줄) + (발급서류명)
        lan_requirement = "N"

        # ① 발급서류번호: 수입요건확인 바로 윗 줄 (숫자+하이픈으로만 구성)
        lan_doc_num = ""
        m_doc_num_lan = re.search(r"([\d][\d\-]+)\n수입요건확인", lan_text)
        if m_doc_num_lan:
            cand = m_doc_num_lan.group(1).strip()
            # 발급서류번호는 반드시 하이픈 포함 + 8자 이상 (예: 72-2305012600319107)
            # "00", "48" 같은 짧은 숫자(특수세액 0.00의 끝자리, 필드번호 등)는 제외
            if re.match(r"^\d[\d\-]+$", cand) and "-" in cand and len(cand) >= 8:
                lan_doc_num = cand

        # ② 발급서류명: 수입요건확인 ~ (발급서류명) 사이
        lan_doc_name = ""
        m_req_lan = re.search(r"수입요건확인(.*?)\(발급서류명\)", lan_text, re.DOTALL)
        if m_req_lan:
            raw_val = m_req_lan.group(1)
            lines = [l.strip() for l in raw_val.splitlines() if l.strip()]
            lines = [re.sub(r"^\d+$", "", l).strip() for l in lines]
            lines = [l for l in lines if l]
            if lines:
                lan_doc_name = "\n".join(lines)

        # ③ 두 값 조합
        lan_parts = [p for p in [lan_doc_num, lan_doc_name] if p]
        if lan_parts:
            lan_requirement = "\n".join(lan_parts)

        # 🌟 란 단위 세번부호(HS code) 추출 - 란마다 세번이 다를 수 있음
        # PDF 구조: "38 세번부호 9018.90-9000" 또는 "세번부호\n9018.90-9000"
        lan_hs_code = ""
        m_lan_hs = re.search(r"38\s*세번부호\s*([0-9]{4}\.[0-9]{2}-[0-9]{4})", lan_text)
        if m_lan_hs:
            lan_hs_code = m_lan_hs.group(1).strip()

        # 🌟 란 단위 관세율종가 추출 - 란마다 관세율이 다를 수 있음
        # PDF 구조: "관  6.50 (C가가)" / "관  0.00 (C1가가)" / "관  8.00 (A기가)"
        lan_duty_rate = ""
        m_lan_duty = re.search(r"(?m)^관\s+([0-9]+\.[0-9]+)", lan_text)
        if not m_lan_duty:
            m_lan_duty = re.search(r"\n관\s+([0-9]+\.[0-9]+)", lan_text)
        if m_lan_duty:
            lan_duty_rate = m_lan_duty.group(1).strip()

        # 3. 란 텍스트 내에서 아이템 단위로 파싱
        blocks = block_pat.split(lan_text)
        if len(blocks) > 1:
            blocks = blocks[1:]
        else:
            continue
            
        for blk in blocks:
            blk = blk.strip()
            if not blk:
                continue
            
            mcode = (line_code_pat.search(blk) or code_pat.search(blk))
            if not mcode:
                continue
            code = (mcode.group(1) if mcode.lastindex else mcode.group(0)).strip()
            
            desc = ""
            for line in blk.splitlines():
                if code in line and '=' in line:
                    desc = line.split('=',1)[1].strip()
                    break
                    
            qty = None
            uom = None
            unit_price = None
            amount = None
            for line in blk.splitlines():
                mnum = numline_pat.search(line.replace('\t',' '))
                if mnum:
                    qty = mnum.group('qty')
                    uom = mnum.group('uom')
                    unit_price = mnum.group('unit_price')
                    amount = mnum.group('amount')
                    break
                    
            if qty is None:
                tokens = [t for t in re.split(r"\s+", blk) if t]
                for j,tok in enumerate(tokens):
                    if re.fullmatch(r"[A-Z]{1,5}", tok):
                        cand_nums = []
                        for k in range(max(0,j-6), min(len(tokens), j+7)):
                            if re.fullmatch(r"\d+(?:\.\d+)?", tokens[k]) or re.fullmatch(r"[\d,]+", tokens[k]):
                                cand_nums.append(tokens[k])
                        pure = [n for n in cand_nums if re.fullmatch(r"\d+(?:\.\d+)?", n)]
                        money = [n for n in cand_nums if re.fullmatch(r"[\d,]+", n)]
                        if pure:
                            qty = pure[0]
                            uom = tok
                            if len(money) >= 2:
                                unit_price = money[0]
                                amount = money[1]
                            break
                            
            origin_item = None
            m_ori = re.search(r"46\s*원산지\s*([A-Z]{2})\b", blk)
            if not m_ori:
                m_ori = re.search(r"원산지\s*([A-Z]{2})\b", blk)
            if m_ori:
                origin_item = m_ori.group(1)
                
            items.append({
                '자재코드': code,
                '자재명': desc,
                '수량': qty,
                '수량단위': uom,
                '단가': unit_price,
                '금액': amount,
                '원산지코드': (origin_item or lan_origin or origin_code or ''),
                '요건대상여부': lan_requirement,  # 🌟 란별 수입요건확인 - 품목마다 다를 수 있음
                'Hs code': (lan_hs_code or hs_code),       # 🌟 란별 세번부호 - 란마다 다를 수 있음
                '관세율종가': (lan_duty_rate or duty_rate), # 🌟 란별 관세율 - 란마다 다를 수 있음
            })

    return {
        "신고번호": 신고번호,
        "Delivery Numbers": delivery_numbers,
        "Delivery Number": pdf_delivery,  # 🌟 추가 2: (하위호환) 첫 Delivery Number 저장
        "신고일자": 신고일자,
        "입항일": 입항일,
        "용마입고": 용마입고,
        "B/L번호": bl_final,
        "Hs code": hs_code,
        "무역거래처상호": trade_partner,
        "적출국코드": export_country,
        "관세율종가": duty_rate,
        "원산지코드": origin_code,
        "요건대상여부": requirement,
        "items": items,
        "_신고일_dt": 신고일_dt,
        "_입항일_dt": 입항일_dt
    }


# =========================================================
# 엑셀 업데이트 (서식/필터 유지)
# =========================================================
def cell_value(ws, r, col_map, name):
    return ws.cell(r, col_map[name]).value

def set_cell(ws, r, col_map, name, value):
    ws.cell(r, col_map[name]).value = value


def build_existing_decl_set(ws, header_row, col_map):
    """엑셀에 이미 존재하는 신고번호(정규화)를 한 번에 set으로 구축 (O(N) 1회).
    - ws.cell 루프 대신 iter_rows(values_only=True)로 빠르게 읽음
    """
    decl_col = col_map["신고번호"]
    s = set()
    # values_only=True: 셀 객체가 아니라 값만 받아서 훨씬 빠름
    for (v,) in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row,
                             min_col=decl_col, max_col=decl_col, values_only=True):
        norm = normalize_decl_no(str(v or ""))
        if norm and is_valid_decl_no(norm):
            s.add(norm)
    return s

UNMAPPED_REPORT = os.path.join(os.path.dirname(EXCEL_FILE), "_unmapped_declarations.json")
UNMAPPED_NO_SUSPECT_DAYS = 2   # 의심 행이 없는 건은 필증이 행보다 먼저 온 경우가 흔해서 2일 지나야 보고
UNMAPPED_NO_SUSPECT_MAX_DAYS = 14
UNMAPPED_SUSPECT_LOOKBACK = 60  # 의심 행 = 같은 자재코드 + 신고번호 빈칸 + 본사선적일이 신고일 60일 이내


def write_unmapped_report(ws, header_row, col_map, pending_new, existing_decl_after):
    """2026-11-24: 필증은 처리했는데 실적에 신고번호가 안 들어간 건(Delivery/AWB 둘 다 안 맞음)을
    사람이 알 수 있게 _unmapped_declarations.json에 남긴다(아침 브리핑이 읽음). 매 실행 덮어쓰되
    first_seen은 유지. 의심 행(같은 자재코드의 빈칸 행)이 있으면 바로, 없으면 N일 지난 뒤 보고."""
    prev = {}
    try:
        with open(UNMAPPED_REPORT, "r", encoding="utf-8") as fh:
            prev = {x["신고번호_norm"]: x for x in json.load(fh).get("tracking", [])}
    except Exception:
        pass

    keys = ["신고번호", "자재코드", "본사선적일자", "Delivery Number", "B/L번호"]
    extra = [k for k in ("SO Number", "From Serial Number") if k in col_map]
    cache = build_row_cache(ws, header_row + 1, ws.max_row, col_map, keys + extra)
    blank_rows = []
    for i in range(len(cache["신고번호"])):
        if is_valid_decl_no(cache["신고번호"][i]):
            continue
        code = normalize_item_code(cache["자재코드"][i] or "")
        if code:
            blank_rows.append((header_row + 1 + i, code, i))

    now = datetime.now()
    tracking, report = [], []
    for dn, info in pending_new.items():
        if dn in existing_decl_after:
            continue
        first_seen = (prev.get(dn) or {}).get("first_seen") or now.isoformat(timespec="seconds")
        decl_dt = parse_ymd(info.get("신고일자"))
        codes = set(info.get("자재코드") or [])
        suspects = []
        for r, code, i in blank_rows:
            if code not in codes:
                continue
            sd = parse_ymd(cache["본사선적일자"][i])
            if decl_dt and sd and not (0 <= (decl_dt - sd).days <= UNMAPPED_SUSPECT_LOOKBACK):
                continue
            suspects.append({
                "행": r, "자재코드": code, "Delivery": str(cache["Delivery Number"][i] or ""),
                "B/L": str(cache["B/L번호"][i] or ""),
                "SO": str(cache["SO Number"][i] or "") if "SO Number" in cache else "",
                "S/N": str(cache["From Serial Number"][i] or "") if "From Serial Number" in cache else "",
            })
        item = dict(info, 신고번호_norm=dn, first_seen=first_seen, 의심행=suspects[:15])
        tracking.append(item)
        # 의심 행 없는 건은 신고일 기준 2~14일 사이만 보고(그보다 오래된 건 비TO 물품 등 고질 미반영이라 소음)
        age_days = (now.date() - decl_dt).days if decl_dt else (now - datetime.fromisoformat(first_seen)).days
        if suspects:
            item["사유"] = "같은 자재코드 빈칸 행이 있는데 Delivery/AWB가 안 맞음 → 필증 기재 오류 의심"
            report.append(item)
        elif UNMAPPED_NO_SUSPECT_DAYS <= age_days <= UNMAPPED_NO_SUSPECT_MAX_DAYS:
            item["사유"] = f"신고 {age_days}일째 매칭되는 실적 행 없음(Intransit 미반영 또는 자재코드 불일치)"
            report.append(item)

    for it in report:
        rows = ", ".join(f"{s['행']}행(Delivery {s['Delivery']}, B/L {s['B/L']})" for s in it["의심행"]) or "없음"
        log(f"⚠️ [매핑 실패] 신고번호 {it['신고번호']} / 필증 Delivery {it['필증_Delivery']} / "
            f"B/L {it['B/L번호']} - {it['사유']} / 의심 행: {rows}")

    with open(UNMAPPED_REPORT, "w", encoding="utf-8") as fh:
        json.dump({
            "updated_at": now.isoformat(timespec="seconds"),
            "설명": "필증은 왔는데 실적파일에 신고번호가 안 들어간 건. 확인 후 pdf_auto_updater.py "
                  "DELIVERY_FIX_BY_DECL에 '신고번호: [실제 Delivery]' 추가하면 다음 정각에 반영",
            "report": report, "tracking": tracking,
        }, fh, ensure_ascii=False, indent=2, default=str)


def build_row_cache(ws, start_row, end_row, col_map, keys):
    """지정한 컬럼(keys) 값들을 한 번에 읽어 캐싱.
    반환: {key: [row별 값]}  (리스트 인덱스 0 == start_row)
    - openpyxl ws.cell 반복 호출을 크게 줄여 대용량에서 속도 개선
    """
    if end_row < start_row:
        return {k: [] for k in keys}

    cols = [col_map[k] for k in keys]
    minc, maxc = min(cols), max(cols)
    offsets = {k: col_map[k] - minc for k in keys}

    cache = {k: [] for k in keys}
    for row_vals in ws.iter_rows(min_row=start_row, max_row=end_row,
                                 min_col=minc, max_col=maxc, values_only=True):
        for k in keys:
            cache[k].append(row_vals[offsets[k]])
    return cache


def normalize_delivery_no(x) -> str:
    """Delivery Number 정규화.
    - 엑셀에서 9865290.0 형태로 저장되는 값을 9865290으로 통일
    - 공백/콤마 제거
    """
    if x is None:
        return ""
    s = str(x).strip().replace(",", "")
    if not s:
        return ""
    if re.fullmatch(r"\d+(?:\.0+)?", s):
        try:
            return str(int(float(s)))
        except:
            return s
    return s


def normalize_delivery_tokens(x):
    """엑셀/텍스트에 Delivery No가 '9865516,9863830' 같이 여러개 들어올 수 있어
    숫자 토큰들을 리스트로 반환한다. (매칭 키는 토큰 단위로만 사용)
    """
    if x is None:
        return []
    s = str(x).strip()
    if not s:
        return []
    # 콤마/공백/줄바꿈 섞여도 숫자만 추출
    nums = re.findall(r"\d+", s.replace(",", " "))
    out = []
    for n in nums:
        nn = normalize_delivery_no(n)
        if nn:
            out.append(nn)
    # 중복 제거(순서 유지)
    seen = set()
    uniq = []
    for n in out:
        if n not in seen:
            seen.add(n)
            uniq.append(n)
    return uniq

def is_valid_decl_no(x) -> bool:
    """신고번호가 '실제 신고번호' 형태인지 검사.
    예: 44820-26-720326M
    '2' 같은 찌꺼기 값은 False 처리하여 빈칸 채움 대상에서 제외되지 않도록 함.
    """
    if x is None:
        return False
    s = str(x).strip()
    if not s:
        return False
    # 하이픈 제거한 뒤에도 최소 길이/형태 체크
    s_norm = normalize_decl_no(s)
    # 대표 패턴: 5자리-2자리-영숫자(보통 6~8자리 + 문자 0~2)
    return bool(re.fullmatch(r"\d{5}\d{2}[A-Z0-9]{5,}", s_norm, flags=re.I))

def normalize_bl_no(x) -> str:
    if x is None:
        return ""
    return str(x).strip().upper().replace(" ", "")


def awb_key(x) -> str:
    """2026-11-24 AWB 보정 매칭용 키. 공백/하이픈 제거 후 영숫자 8자 이상 + 숫자 6자리 이상이어야
    진짜 AWB로 본다. 실적 B/L칸의 '목록통관', 'logical return', '-' 같은 값은 ''(매칭 안 함)."""
    s = re.sub(r"[\s\-]", "", str(x or "")).upper()
    if len(s) < 8 or not re.fullmatch(r"[A-Z0-9]+", s) or not re.search(r"\d{6,}", s):
        return ""
    return s


def log_ambiguous_candidates(row_num, ship_dt, code, candidates):
    ship_s = ship_dt.isoformat() if ship_dt else "None"
    log(f"[AMBIGUOUS → SKIP] row={row_num} 자재코드={code} 본사선적일자={ship_s} 후보={len(candidates)}개")
    for cand in candidates:
        base_dt = cand.get("_입항일_dt") or cand.get("_신고일_dt")
        diff = abs((base_dt - ship_dt).days) if (ship_dt and base_dt) else None
        log(
            f"  - 신고번호={cand.get('신고번호','')} 신고일={cand.get('신고일자','')} "
            f"입항일={cand.get('입항일','')} BL={cand.get('B/L번호','')} diff_days={diff}"
        )

# 🌟 추가 3: Delivery Number 비교 로직 추가 (기존 날짜 매칭은 2순위로 유지)
def choose_best_candidate_for_row(row_ship_dt, excel_delivery, candidates):
    # 1순위: Delivery Number 완벽 매칭
    if excel_delivery:
        matched = []
        ex = normalize_delivery_no(excel_delivery)
        for c in candidates:
            nums = c.get('Delivery Numbers') or [c.get('Delivery Number')]
            nums_norm = [normalize_delivery_no(n) for n in nums if n]
            if ex and ex in nums_norm:
                matched.append(c)
        if matched:
            return matched[0], matched

    # 2순위: 기존 선적일자 기반 매칭 (안전망)
    usable = []
    for cand in candidates:
        base_dt = cand.get("_입항일_dt") or cand.get("_신고일_dt")
        
        if row_ship_dt and base_dt:
            if row_ship_dt > base_dt:
                continue
                
            diff = abs((base_dt - row_ship_dt).days)
            if diff <= WINDOW_DAYS:
                usable.append((diff, cand))
        else:
            usable.append((999999, cand))

    if not usable:
        return None, []

    usable.sort(key=lambda x: x[0])
    best_diff = usable[0][0]
    tied = [c for d, c in usable if d == best_diff]

    if len(tied) == 1:
        return tied[0], tied

    def cand_decl_dt(c):
        dt = c.get("_신고일_dt")
        return dt if dt else datetime.min.date()

    tied.sort(key=cand_decl_dt, reverse=True)
    return tied[0], tied


def build_candidate_index(candidates_by_code):
    """PDF 후보들을 (자재코드 -> Delivery -> [cand]) + (자재코드 -> [cand]) 로 인덱싱.
    ✅ PDF에 Delivery No가 2~3개(콤마 구분) 있어도 각 번호로 모두 인덱싱한다.
    """
    by_code_delivery = {}
    by_code_list = {}
    for code, cands in candidates_by_code.items():
        by_code_list[code] = list(cands)
        dmap = {}
        for c in cands:
            nums = c.get("Delivery Numbers")
            if not nums:
                nums = [c.get("Delivery Number", "")]
            for n in nums:
                d = normalize_delivery_no(n)
                if d:
                    dmap.setdefault(d, []).append(c)
        by_code_delivery[code] = dmap
    return by_code_delivery, by_code_list

def take_candidate(code, ship_dt, excel_delivery, by_code_delivery, by_code_list):
    """
    한 엑셀 행에 대해 최적 후보를 선택.

    ✅ 매칭 키: (Delivery Number + 자재코드) ONLY
    ❌ 날짜 기반 fallback 완전 제거
    """

    code = normalize_item_code(code)
    if not code:
        return None, []

    # 1️⃣ Delivery Number 완전 일치 매칭
    d = normalize_delivery_no(excel_delivery)

    if d:
        cands = by_code_delivery.get(code, {}).get(d, [])
        if cands:
            # Delivery가 같으면 그 안에서만 선택
            best, tied = choose_best_candidate_for_row(ship_dt, d, cands)
            return best, tied

    # 2️⃣ Delivery 불일치 시 절대 안채움
    return None, []

def _same_val(a, b):
    """변경 여부 비교용 - 숫자는 숫자로, 나머지는 공백 제거 문자열로."""
    if (a is None or str(a).strip() == "") and (b is None or str(b).strip() == ""):
        return True
    try:
        return abs(float(str(a).replace(",", "")) - float(str(b).replace(",", ""))) < 1e-6
    except (TypeError, ValueError):
        pass
    if isinstance(a, datetime):
        a = a.strftime("%Y/%m/%d")
    if isinstance(b, datetime):
        b = b.strftime("%Y/%m/%d")
    return str(a).strip() == str(b).strip()


def overwrite_correction_rows(ws, header_row, col_map, decl_no_norm, pdf_data_by_code, now_stamp, changes=None):
    """수정신고: 같은 신고번호 + 같은 자재코드 행을 업데이트 (기존 행만 수정)
    changes(list)를 넘기면 실제로 값이 바뀐 칸을 {자재코드, 자재명, 항목, 전, 후}로 모은다(안내 메일용)."""
    updated = 0
    start_row = header_row + 1
    end_row = ws.max_row

    overwrite_cols = [
        "신고일자", "용마입고", "B/L번호", "Hs code", "요건대상여부",
        "수량단위", "단가", "금액",
        "무역거래처상호", "적출국코드", "관세율종가", "원산지코드"
    ]

    # ✅ 캐싱(읽기용): 신고번호/자재코드/본사선적일자/수량/REMARK
    cache = build_row_cache(
        ws, start_row, end_row, col_map,
        keys=["신고번호", "자재코드", "본사선적일자", "수량", "REMARK"]
    )
    decl_list = cache["신고번호"]
    code_list = cache["자재코드"]
    ship_list = cache["본사선적일자"]
    qty_list = cache["수량"]
    remark_list = cache["REMARK"]

    for i in range(end_row - start_row + 1):
        r = start_row + i

        existing_decl = normalize_decl_no(str(decl_list[i] or ""))
        if existing_decl != decl_no_norm:
            continue

        code = normalize_item_code(code_list[i] or "")
        if not code:
            continue

        item = pdf_data_by_code.get(code)
        if not item:
            continue

        ship_dt = parse_ymd(ship_list[i])
        decl_dt = None
        try:
            if item.get("신고일자"):
                decl_dt = datetime.strptime(item["신고일자"], "%Y/%m/%d").date()
        except:
            decl_dt = None

        # 선적일이 신고일보다 늦으면(이상치) 스킵
        if ship_dt and decl_dt and ship_dt > decl_dt:
            continue

        for col in overwrite_cols:
            if col in PROTECTED_COLS:
                continue

            if col == "금액":
                excel_qty = safe_float(qty_list[i])
                unit_price = safe_float(item.get("단가", 0))
                new_val = int(excel_qty * unit_price)
            elif col == "단가":
                new_val = item.get("단가", "")
            else:
                new_val = item.get(col, "")

            if changes is not None and col in col_map:
                old_val = cell_value(ws, r, col_map, col)
                if not _same_val(old_val, new_val):
                    changes.append({
                        "자재코드": code,
                        "자재명": cell_value(ws, r, col_map, "자재명") if "자재명" in col_map else "",
                        "항목": col, "전": old_val, "후": new_val,
                    })
            set_cell(ws, r, col_map, col, new_val)

        old = remark_list[i]
        new = append_remark(old, f"수정신고 반영({now_stamp})")
        set_cell(ws, r, col_map, "REMARK", new)

        updated += 1

    return updated

def fill_new_rows(ws, header_row, col_map, candidates_by_code_new):
    """엑셀의 '신고번호 빈칸' 행을 채움.

    ✅ 매칭 키: (Delivery Number + 자재코드) ONLY
    ✅ '쪼개진 행' 대응: 같은 Shipment 블록 안에서 (Delivery+자재코드)가 같으면
       PDF 후보를 재사용하여 동일 값으로 채움 (수량/금액 계산에 수량을 쓰는 건 기존대로 유지하되,
       매칭 판단에는 수량을 절대 쓰지 않음)

    Shipment 블록 정의(안전):
    - 아래 앵커 컬럼 중 하나라도 '비어있지 않게' 다시 등장하면서
      (Delivery / 신고번호 / B/L번호 / 신고일자) 값이 이전 컨텍스트와 달라지면 새 블록으로 간주
    - 앵커가 비어있는 연속 행(쪼개진 행)은 이전 블록으로 간주
    """
    updated = 0
    start_row = header_row + 1
    end_row = ws.max_row

    fill_cols = [
        "신고일자", "용마입고", "B/L번호", "신고번호", "Hs code", "요건대상여부",
        "수량단위", "단가", "금액",
        "무역거래처상호", "적출국코드", "관세율종가", "원산지코드"
    ]

    by_code_delivery, by_code_list = build_candidate_index(candidates_by_code_new)

    # 2026-11-24 2순위(보정) 키: (AWB + 자재코드). Delivery 매칭 실패 행에만 쓴다.
    by_code_awb = {}
    for _code, _cands in candidates_by_code_new.items():
        for _c in _cands:
            _a = awb_key(_c.get("B/L번호", ""))
            if _a:
                by_code_awb.setdefault(_code, {}).setdefault(_a, []).append(_c)

    # ✅ 캐싱(읽기용)
    cache = build_row_cache(
        ws, start_row, end_row, col_map,
        keys=["신고번호", "자재코드", "본사선적일자", "Delivery Number", "수량", "B/L번호", "신고일자"]
    )
    decl_list = cache["신고번호"]
    code_list = cache["자재코드"]
    ship_list = cache["본사선적일자"]
    delivery_list = cache["Delivery Number"]
    qty_list = cache["수량"]
    bl_list = cache["B/L번호"]
    decldate_list = cache["신고일자"]

    # Shipment block state
    block_id = 0
    cur_delivery = ""
    cur_decl = ""
    cur_bl = ""
    cur_decl_date = ""

    # 현재 블록에서 (delivery, code) -> candidate 캐시
    block_candidate_cache = {}

    for i in range(end_row - start_row + 1):
        r = start_row + i

        # --- 현재 행의 앵커 값 추출/정규화
        row_deliveries = normalize_delivery_tokens(delivery_list[i])
        row_delivery = row_deliveries[0] if row_deliveries else ""
        row_decl_raw = decl_list[i]
        row_decl_valid = is_valid_decl_no(row_decl_raw)
        row_decl_norm = normalize_decl_no(str(row_decl_raw).strip()) if row_decl_valid else ""

        row_bl = normalize_bl_no(bl_list[i])
        row_decl_date = (str(decldate_list[i]).strip() if decldate_list[i] is not None else "")
        # (신고일자 셀은 날짜형일 수도 있으니 parse_ymd로 안정화)
        dd = parse_ymd(decldate_list[i])
        if dd:
            row_decl_date = dd.isoformat()

        anchors_present = bool(row_delivery or row_decl_norm or row_bl or row_decl_date)

        # --- 블록 시작 판정
        if anchors_present:
            changed = False
            if row_delivery and row_delivery != cur_delivery:
                changed = True
            if row_decl_norm and row_decl_norm != cur_decl:
                changed = True
            if row_bl and row_bl != cur_bl:
                changed = True
            if row_decl_date and row_decl_date != cur_decl_date:
                changed = True

            if changed:
                block_id += 1
                block_candidate_cache = {}

            # 컨텍스트 업데이트(비어있지 않은 것만)
            if row_delivery:
                cur_delivery = row_delivery
            if row_decl_norm:
                cur_decl = row_decl_norm
            if row_bl:
                cur_bl = row_bl
            if row_decl_date:
                cur_decl_date = row_decl_date

        # --- 채움 대상 여부 (신고번호가 '진짜 신고번호'면 스킵, 아니면 빈칸 취급)
        existing_decl = decl_list[i]
        if is_valid_decl_no(existing_decl):
            continue

        code = normalize_item_code(code_list[i] or "")
        if not code:
            continue

        ship_dt = parse_ymd(ship_list[i])

        # ✅ 1순위 매칭 키: delivery+code.
        delivery_norms = row_deliveries
        row_awb = awb_key(bl_list[i])

        # Excel 셀에 Delivery가 여러 개면, 실제로 매칭되는 번호를 찾는다(키는 여전히 1개 Delivery 토큰 단위).
        best = None
        key = None
        for dn in delivery_norms:
            k = (dn, code)
            if k in block_candidate_cache:
                best = block_candidate_cache[k]
                key = k
                break
        if best is None and not delivery_norms and row_awb:
            best = block_candidate_cache.get(("AWB:" + row_awb, code))
        if best is None:
            for dn in delivery_norms:
                cand, tied = take_candidate(code, ship_dt, dn, by_code_delivery, by_code_list)
                if cand:
                    best = cand
                    key = (dn, code)
                    block_candidate_cache[key] = best
                    break

        # ✅ 2순위(보정, 2026-11-24): Delivery로 못 찾으면 (AWB + 자재코드). 필증 비고란 Delivery를
        # 관세법인이 잘못 적거나 빠뜨린 건 대응. 후보가 '신고번호 1개'로 모일 때만 채우고, 여러 신고번호면
        # 추측하지 않고 스킵. 실적 B/L칸이 '목록통관' 등 비AWB 값이면 awb_key가 ''라 시도 안 함.
        if best is None and row_awb:
            acands = by_code_awb.get(code, {}).get(row_awb, [])
            a_decls = {normalize_decl_no(str(c.get("신고번호", ""))) for c in acands}
            if len(a_decls) == 1:
                best = dict(acands[0])
                pdf_dn = ", ".join(str(n) for n in (best.get("Delivery Numbers") or []) if n) or "없음"
                row_dn = ", ".join(delivery_norms) or "없음"
                best["_awb_note"] = f"AWB 보정 매핑(필증 Delivery {pdf_dn} ≠ 실적 {row_dn}, AWB {row_awb})"
                key = ((delivery_norms[0] if delivery_norms else "AWB:" + row_awb), code)
                block_candidate_cache[key] = best
                log(f"[AWB 보정] row={r} 자재코드={code} AWB={row_awb} → 신고번호={best.get('신고번호','')} "
                    f"(필증 Delivery {pdf_dn} / 실적 Delivery {row_dn})")
            elif len(a_decls) > 1:
                log(f"[AWB 보정 SKIP] row={r} 자재코드={code} AWB={row_awb}: 신고번호 {len(a_decls)}개 "
                    f"{sorted(a_decls)} - 추측 안 함, 수동 확인 필요")
        if not best:
            continue

        # --- 쓰기
        for col in fill_cols:
            if col in PROTECTED_COLS:
                continue

            if col == "금액":
                excel_qty = safe_float(qty_list[i])
                unit_price = safe_float(best.get("단가", 0))
                set_cell(ws, r, col_map, "금액", int(excel_qty * unit_price))
            elif col == "단가":
                set_cell(ws, r, col_map, "단가", best.get("단가", ""))
            else:
                set_cell(ws, r, col_map, col, best.get(col, ""))

        for _nk in ("_remark_note", "_awb_note"):
            if best.get(_nk):
                old_rm = ws.cell(r, col_map["REMARK"]).value
                set_cell(ws, r, col_map, "REMARK", append_remark(old_rm, best[_nk]))

        updated += 1

    return updated

def copy_row_format(ws, src_row, dst_row, col_map):
    """src_row의 셀 서식(폰트/테두리/숫자서식 등)을 dst_row로 복사.
    openpyxl의 _style은 불변 StyleArray라 그대로 참조 공유해도 안전하다."""
    for col in col_map.values():
        src_cell = ws.cell(src_row, col)
        dst_cell = ws.cell(dst_row, col)
        if src_cell.has_style:
            dst_cell._style = src_cell._style


def find_direct_arrange_insert_row(ws, header_row, col_map, decl_date_str):
    """신고일자 오름차순을 유지하기 위한 삽입 위치를 찾는다.
    - 신고일자가 있는 행만 비교 대상으로 삼고(빈 행은 건너뜀),
      new_dt보다 신고일자가 늦은 첫 행 '앞'에 삽입할 위치를 반환한다.
    - 비교 가능한 날짜가 전혀 없으면 맨 끝(기존 append와 동일)에 넣는다."""
    new_dt = parse_ymd(decl_date_str)
    start_row = header_row + 1
    end_row = ws.max_row
    if not new_dt or end_row < start_row:
        return end_row + 1

    decl_col = col_map["신고일자"]
    for offset, (v,) in enumerate(ws.iter_rows(
            min_row=start_row, max_row=end_row,
            min_col=decl_col, max_col=decl_col, values_only=True)):
        row_dt = parse_ymd(v)
        if row_dt and row_dt > new_dt:
            return start_row + offset
    return end_row + 1


def append_direct_arrange_row(ws, header_row, col_map, item, shipment_data, override, now_stamp):
    """DIRECT_ARRANGE_OVERRIDES에 등록된 B/L(AWB) 건을 새 행으로 추가.
    맨 아래가 아니라 신고일자 오름차순 기준 위치에 끼워 넣는다(아래 행들은 한 칸씩 밀림).
    Ship From은 override 값으로 강제, SO Number/Delivery Number는 override의
    so_number/delivery_number(Invoice 기준)가 있으면 기입, REMARK에 사유를 남긴다."""
    last_row = ws.max_row
    insert_row = find_direct_arrange_insert_row(ws, header_row, col_map,
                                                 shipment_data.get("신고일자", ""))

    if insert_row <= last_row:
        ws.insert_rows(insert_row)          # insert_row 자리를 비우고 그 이하를 한 칸씩 내림
        style_src_row = insert_row + 1      # 밀려난 원래 그 행에서 서식을 가져옴
    else:
        style_src_row = last_row if last_row >= header_row + 1 else header_row

    copy_row_format(ws, style_src_row, insert_row, col_map)

    qty = safe_float(item.get("수량", 0))
    unit_price = safe_float(item.get("단가", 0))

    values = {
        "Ship From": override.get("ship_from", ""),
        "신고일자": shipment_data.get("신고일자", ""),
        "B/L번호": shipment_data.get("B/L번호", ""),
        "신고번호": shipment_data.get("신고번호", ""),
        "Hs code": item.get("Hs code") or shipment_data.get("Hs code", ""),
        "요건대상여부": item.get("요건대상여부") or shipment_data.get("요건대상여부", "N"),
        "자재코드": item.get("자재코드", ""),
        "자재명": item.get("자재명", ""),
        "수량": qty,
        "수량단위": item.get("수량단위", ""),
        "단가": unit_price,
        "금액": int(qty * unit_price),
        "무역거래처상호": shipment_data.get("무역거래처상호", ""),
        "적출국코드": shipment_data.get("적출국코드", ""),
        "관세율종가": item.get("관세율종가") or shipment_data.get("관세율종가", ""),
        "원산지코드": item.get("원산지코드") or shipment_data.get("원산지코드", ""),
        "REMARK": f"{override.get('remark', '')} | 직접발송 자동반영({now_stamp})",
    }
    if override.get("so_number"):
        values["SO Number"] = override["so_number"]
    if override.get("delivery_number"):
        values["Delivery Number"] = override["delivery_number"]
    for col_name, val in values.items():
        if col_name in col_map:
            set_cell(ws, insert_row, col_map, col_name, val)
    return insert_row


def _zim_num(s):
    try:
        return float(str(s).replace(",", ""))
    except Exception:
        return None


def is_zimmer_declaration(text: str) -> bool:
    return bool(ZIMMER_TRADER_RE.search(text or ""))


def parse_zimmer_declaration(text: str) -> dict:
    """Zimmer 직수입 필증 전용 품목 파서.
    parse_pdf의 품목 파서는 소수 단가(34.05 등)나 '코드=설명 수량 단위 단가 금액'이 한 줄에 붙은
    레이아웃을 잘못 읽어서(예: 수량 7/단가 7/금액 2) 따로 둔다. 2026-10-14 과거 Zimmer 필증 7건 전부
    품목 금액 합계가 54번 결제금액과 일치하는 것으로 검증.
    반환: {"rate", "currency", "pay_amount", "items": [{자재코드, 자재명, SN, 수량, 수량단위,
           단가_외화, 금액_외화, Hs code, 원산지코드, 관세율종가}]}"""
    rate_m = re.search(r"(?<!러)환\s*율\s+(\d[\d,]*\.\d{2,4})", text)
    cur_m = re.search(r"36\s*단가\(([A-Z]{3})\)", text)
    pay_m = _ZIM_PAY_RE.search(text)

    # 란별 HS/원산지/관세율. 같은 란이 을지에서 이어지면 HS 줄이 없으니 첫 등장값을 같이 쓴다.
    lan_info, item_lines = {}, []
    for blk in re.split(r"란번호/총란수\s*:\s*", text)[1:]:
        lm = re.match(r"(\d{3})/", blk)
        if not lm:
            continue
        lan = lm.group(1)
        info = lan_info.setdefault(lan, {})
        hs = re.search(r"세번부호\s*(\d{4}\.\d{2}-\d{4})", blk)
        org = re.search(r"46\s*원산지\s*([A-Z]{2})-", blk)
        duty = re.search(r"\n관\s+(\d+(?:\.\d+)?)\s*\(", blk)
        if hs and "hs" not in info:
            info["hs"] = hs.group(1)
        if org and "origin" not in info:
            info["origin"] = org.group(1)
        if duty and "duty" not in info:
            info["duty"] = duty.group(1)
        lines = blk.splitlines()
        i = 0
        while i < len(lines):
            if re.match(r"\s*\(NO\.\s*\d+\)", lines[i]):
                j = i + 1
                chunk = []
                while j < len(lines) and not _ZIM_STOP_RE.match(lines[j].strip()):
                    chunk.append(lines[j].strip())
                    j += 1
                item_lines.append((lan, chunk))
                i = j
            else:
                i += 1

    items = []
    for lan, chunk in item_lines:
        code, desc_parts, qty = "", [], None
        for ln in chunk:
            qm = _ZIM_QTY_RE.search(ln)
            rest = ln[:qm.start()].strip() if qm else ln
            if qm and qty is None:
                qty = qm.groups()
            if "=" in rest and not code:
                code, d = rest.split("=", 1)
                code = code.strip()
                desc_parts.append(d.strip())
            elif rest:
                desc_parts.append(rest)
        if not qty:
            continue
        desc = " ".join(p for p in desc_parts if p)
        sn = ""
        snm = _ZIM_SN_RE.search(desc)
        if snm:
            # 여러 대의 S/N 목록은 줄바꿈에서 잘려 불완전하므로 단일 S/N일 때만 남긴다
            sn = snm.group(1) if "," not in snm.group(1) else ""
            desc = desc[:snm.start()].strip()
        info = lan_info.get(lan, {})
        items.append({
            "자재코드": code,
            "자재명": desc,
            "SN": sn,
            "수량": _zim_num(qty[0]),
            "수량단위": qty[1],
            "단가_외화": _zim_num(qty[2]),
            "금액_외화": _zim_num(qty[3]),
            "Hs code": info.get("hs", ""),
            "원산지코드": info.get("origin", ""),
            "관세율종가": info.get("duty", ""),
        })
    return {
        "rate": _zim_num(rate_m.group(1)) if rate_m else None,
        "currency": cur_m.group(1) if cur_m else (pay_m.group(1) if pay_m else ""),
        "pay_amount": _zim_num(pay_m.group(2)) if pay_m else None,
        "items": items,
    }


def load_zimmer_awb_po() -> dict:
    try:
        with open(ZIMMER_AWB_PO_FILE, "r", encoding="utf-8") as fh:
            return {normalize_bl_no(k): v for k, v in json.load(fh).items()}
    except Exception:
        return {}


_PO_NO_RE = re.compile(r"(?<![A-Z])(?:KR|PO[_\s]*(?:KR)?)\s*(1\d{7})(?!\d)", re.I)
_PR_NO_RE = re.compile(r"KRR\s*(1\d{7})(?!\d)", re.I)


def _zimmer_case_folders() -> list:
    """08. Zimmer PO 아래 연도별 건 폴더 이름 목록(이름만 보고 파일은 안 읽는다)."""
    names = []
    try:
        for year in os.listdir(ZIMMER_PO_ROOT):
            yp = os.path.join(ZIMMER_PO_ROOT, year)
            if os.path.isdir(yp):
                names += [n for n in os.listdir(yp) if os.path.isdir(os.path.join(yp, n))]
    except Exception as e:
        log(f"⚠️ [Zimmer 용마입고] PO 폴더 목록 읽기 실패: {e}")
    return names


def resolve_zimmer_po_pr(bl_no: str, po_note: str) -> list:
    """AWB → [(PO, PR 또는 '')]. 순서 유지·중복 제거."""
    folders = _zimmer_case_folders()
    pos = ["KR" + m for m in _PO_NO_RE.findall(po_note or "")]
    if not pos and bl_no:
        for n in folders:
            if bl_no in re.sub(r"\s", "", n):
                pos += ["KR" + m for m in _PO_NO_RE.findall(n)]
    pos = list(dict.fromkeys(pos))
    try:
        with open(ZIMMER_PO_PR_FILE, "r", encoding="utf-8") as fh:
            po_pr = {k.upper().replace(" ", ""): v for k, v in json.load(fh).items()}
    except Exception:
        po_pr = {}
    out = []
    for po in pos:
        pr = po_pr.get(po, "")
        if not pr:
            for n in folders:
                if po[2:] in n:
                    prs = _PR_NO_RE.findall(n)
                    if len(prs) == 1:
                        pr = "KRR" + prs[0]
                        break
        out.append((po, pr))
    return out


def _sent_items_has_subject(outlook, needle: str, days: int = 60) -> bool:
    try:
        sent = outlook.GetNamespace("MAPI").GetDefaultFolder(5)  # olFolderSentMail
        since = (datetime.now() - timedelta(days=days)).strftime("%m/%d/%Y %H:%M")
        items = sent.Items.Restrict(f"[SentOn] >= '{since}'")
        items = items.Restrict(
            "@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + needle.replace("'", "''") + "%'")
        return items.Count > 0
    except Exception as e:
        log(f"⚠️ [Zimmer 용마입고] 보낸편지함 확인 실패(계속 진행): {e}")
        return False


def build_zimmer_yongma_mail(info: dict):
    """info: {신고번호, B/L번호, items, po_pr:[(PO,PR)]} → (subject, body, complete)"""
    po_pr = info.get("po_pr") or []
    complete = bool(po_pr) and all(pr for _, pr in po_pr)
    bl = info.get("B/L번호") or ""
    divider = "─────────────────────"
    po_lines = [f"  • PO : {po} (PR : {pr or '★확인 필요★'})" for po, pr in po_pr] \
        or ["  • PO : ★확인 필요★ (PR : ★확인 필요★)"]
    lines = [
        "기훈님 용호님,",
        "",
        "Zimmer 수입 건 통관 완료되었습니다.",
        "아래 PO 번호로 입고 잡아주시면 됩니다.",
        "",
        divider,
        *po_lines,
        f"  • AWB : {bl or '-'}",
        f"  • 수입신고번호 : {info.get('신고번호', '')}",
        divider,
    ]
    items = info.get("items") or []
    if items:
        lines += ["", "[품목 - 수입신고필증 기준]"]
        for it in items:
            q = it.get("수량")
            q = int(q) if isinstance(q, float) and q == int(q) else q
            code = f"{it.get('자재코드')} " if it.get("자재코드") else ""
            lines.append(f"  • {code}{(it.get('자재명') or '')[:60]} : {q} {it.get('수량단위') or ''}".rstrip())
    # 스크립트로 바로 Send()하면 Outlook 서명이 안 붙으므로 맺음말을 본문에 직접 넣는다(2026-11-26 사용자 지적)
    lines += ["", "감사합니다", "채윤길드림"]
    po_str = " / ".join(po for po, _ in po_pr) or "PO 확인 필요"
    subject = f"[Zimmer 입고 요청] {po_str} - AWB {bl}"
    return subject, "\n".join(lines), complete


def send_zimmer_yongma_mail(info: dict, sent_db: set, dry_run: bool = False) -> bool:
    key = f"Zimmer용마입고:{normalize_decl_no(info.get('신고번호', ''))}"
    if not dry_run and key in sent_db:
        log(f"[SKIP Zimmer 용마입고] 이미 처리한 신고번호: {info.get('신고번호')}")
        return False
    subject, body, complete = build_zimmer_yongma_mail(info)
    if dry_run:
        print(f"SUBJECT: {subject}\nCOMPLETE(PO/PR 전부 확인): {complete}\n{body}")
        return True
    try:
        import win32com.client as _win32
        outlook = _win32.Dispatch("Outlook.Application")
        bl = info.get("B/L번호") or ""
        if bl and _sent_items_has_subject(outlook, f"[Zimmer 입고 요청]%AWB {bl}"):
            sent_db.add(key)
            log(f"[SKIP Zimmer 용마입고] 보낸편지함에 이미 AWB {bl} 입고 요청 메일 있음")
            return False
        mail = outlook.CreateItem(0)
        mail.To = "; ".join(ZIMMER_YONGMA_TO)
        if ZIMMER_YONGMA_CC:
            mail.CC = "; ".join(ZIMMER_YONGMA_CC)
        mail.Subject = subject
        mail.HTMLBody = mail_text_to_html(body)
        # 필증은 용마에 보내지 않는다(2026-11-26 사용자 지시) - 첨부 없음
        if complete and ZIMMER_YONGMA_SEND_MODE == "send":
            mail.Send()
            log(f"✉️ Zimmer 입고 요청 메일 발송(기훈님·용호님): {subject}")
        else:
            mail.Save()
            log(f"⚠️ Zimmer 입고 요청 메일 '초안'만 저장 - PO/PR 확인 필요(★표시 채워서 직접 발송): {subject}")
        sent_db.add(key)
        return True
    except Exception as e:
        log(f"⚠️ Zimmer 입고 요청 메일 실패({info.get('신고번호')}): {e}")
        return False


def append_zimmer_row(ws, header_row, col_map, zit, shipment_data, rate, currency, po_note, now_stamp):
    """Zimmer 필증 품목 1개를 새 행으로 신고일자 순서 자리에 넣는다(append_direct_arrange_row와 같은 방식).
    단가/금액은 필증 환율로 원화 환산, 외화 원값은 REMARK에 남긴다."""
    last_row = ws.max_row
    insert_row = find_direct_arrange_insert_row(ws, header_row, col_map,
                                                 shipment_data.get("신고일자", ""))
    if insert_row <= last_row:
        ws.insert_rows(insert_row)
        style_src_row = insert_row + 1
    else:
        style_src_row = last_row if last_row >= header_row + 1 else header_row
    copy_row_format(ws, style_src_row, insert_row, col_map)

    unit_fx = zit.get("단가_외화") or 0
    amt_fx = zit.get("금액_외화") or 0
    remark = (f"Zimmer 직수입 자동반영({now_stamp}) | {currency} 단가 {unit_fx:,g} / 금액 {amt_fx:,g}"
              f" x 환율 {rate:,.4f}")
    if po_note:
        remark += f" | {po_note}"

    values = {
        "Ship From": ZIMMER_SHIP_FROM,
        "신고일자": shipment_data.get("신고일자", ""),
        "B/L번호": shipment_data.get("B/L번호", ""),
        "신고번호": shipment_data.get("신고번호", ""),
        "Hs code": zit.get("Hs code") or shipment_data.get("Hs code", ""),
        "요건대상여부": shipment_data.get("요건대상여부", "N"),
        "자재코드": zit.get("자재코드", ""),
        "자재명": zit.get("자재명", ""),
        "수량": zit.get("수량"),
        "수량단위": zit.get("수량단위", ""),
        "단가": int(round(unit_fx * rate)),
        "금액": int(round(amt_fx * rate)),
        "무역거래처상호": shipment_data.get("무역거래처상호", ""),
        "적출국코드": shipment_data.get("적출국코드", ""),
        "관세율종가": zit.get("관세율종가") or shipment_data.get("관세율종가", ""),
        "원산지코드": zit.get("원산지코드") or shipment_data.get("원산지코드", ""),
        "REMARK": remark,
    }
    if zit.get("SN"):
        values["SN/Lot"] = zit["SN"]
    for col_name, val in values.items():
        if col_name in col_map:
            set_cell(ws, insert_row, col_map, col_name, val)
    return insert_row


def ocr_pdf_text(path) -> str:
    """텍스트 레이어가 없는 스캔 PDF를 easyocr(영문)로 읽어 '줄 단위 텍스트'로 돌려준다.
    한글 라벨은 못 읽어도 상관없다 - 필요한 건 신고번호/날짜/B/L/품목 줄/환율 같은 영문·숫자뿐."""
    import numpy as np
    import pypdfium2 as pdfium
    import easyocr
    reader = easyocr.Reader(["en"], gpu=False, verbose=False)
    pdf = pdfium.PdfDocument(path)
    out = []
    for i in range(len(pdf)):
        img = np.array(pdf[i].render(scale=3.0).to_pil().convert("RGB"))
        boxes = sorted(((b[0][1] + b[2][1]) / 2, b[0][0], t) for b, t, _c in reader.readtext(img, detail=1))
        cur, cy = [], None
        for y, x, t in boxes:
            if cy is None or abs(y - cy) < 18:
                cur.append((x, t))
                cy = y if cy is None else (cy + y) / 2
            else:
                out.append(" ".join(t for _x, t in sorted(cur)))
                cur, cy = [(x, t)], y
        if cur:
            out.append(" ".join(t for _x, t in sorted(cur)))
    return "\n".join(out)


def parse_sj_declaration(text: str) -> dict:
    """SJ관세사무소 필증 파서(텍스트/OCR 공용). 품목은 `(NO. nn)` 다음 줄의
    `코드 품명 수량 단위 단가 금액` 형태. 반환 dict의 items가 비면 실패로 본다."""
    d = {}
    m = re.search(r"\b(\d{5}-\d{2}-\d{6,7}[A-Z])\b", text)
    d["신고번호"] = normalize_decl_no(m.group(1)) if m else ""
    m = re.search(r"\d{5}-\d{2}-\d{6,7}[A-Z]\s+(\d{4}/\d{2}/\d{2})", text)
    d["신고일자"] = m.group(1) if m else ""
    m = re.search(r"B/L\(AWB\)[^\n]*\n\s*([0-9A-Z]{6,})", text)
    d["B/L번호"] = m.group(1).upper() if m else ""
    m = re.search(r"(?<!러)환\s*율\s+(\d[\d,]*\.\d{2,4})", text) or \
        re.search(r"-TT[^\n]*?(\d[\d,]*\.\d{4})", text)
    d["rate"] = _zim_num(m.group(1)) if m else None
    m = _ZIM_PAY_RE.search(text)
    d["currency"] = m.group(1) if m else ""
    d["pay_amount"] = _zim_num(m.group(2)) if m else None
    m = re.search(r"[￦₩W]\s*(\d[\d,]{8,})", text)
    d["cif_krw"] = _zim_num(m.group(1)) if m else None
    m = re.search(r"\b(\d{4}\.\d{2}-\d{4})\b", text)
    d["Hs code"] = m.group(1) if m else ""
    m = re.search(r"\b([A-Z]{2})-[A-Z]-[A-Z]-", text)
    d["원산지코드"] = m.group(1) if m else ""
    # 49~51: `관 5.50 (C가가) 0.00 9,311,841` - 세율 뒤에 괄호(구분)와 감면율이 오는 첫 줄(관세). OCR 잡음 줄은 감면율이 없어 걸러진다.
    m = re.search(r"(?<![\d.])(\d{1,2}\.\d{2})\s*\([^\s)]*\)?\s+\d+\.\d{2}(?!\d)", text)
    d["관세율종가"] = m.group(1) if m else ""
    m = re.search(r"14\s*무역거래처\s+([^\n]+)", text)
    d["무역거래처상호"] = m.group(1).strip() if m else (SJ_TRADER_DEFAULT if "PRECISION IMPACTS" in text.upper() else "")
    m = re.search(r"25\s*적출국\s+([A-Z]{2})", text) or re.search(r"(?<![A-Z])([A-Z]{2})\s+U\.?S\.?A\b", text)
    d["적출국코드"] = m.group(1) if m else d["원산지코드"]

    lines = text.splitlines()
    items = []
    for i, ln in enumerate(lines):
        mn = re.search(r"\(NO\.\s*(\d+)\)", ln)
        if not mn:
            continue
        chunk = []
        for nxt in lines[i + 1:i + 4]:
            if re.search(r"\(NO\.\s*\d+\)", nxt) or re.match(r"\s*(?:\d+란|==|\d{2}\s*세번부호|발 행 번)", nxt):
                break
            chunk.append(nxt.strip())
        qm = None
        for k, c in enumerate(chunk):
            qm = _SJ_ITEM_RE.match(c)
            if qm:
                cont = " ".join(x for x in chunk[k + 1:] if x)
                break
        if not qm:
            continue
        code, desc = qm.group(1), qm.group(2)
        if re.fullmatch(r"FIN[0-9OIl]{6}", code):          # OCR: 0↔O, 1↔I/l 오인 보정
            code = "FIN" + code[3:].replace("O", "0").replace("I", "1").replace("l", "1")
        name = re.sub(r"/\s+", "/", f"{desc} {cont}".strip())
        items.append({
            "no": int(mn.group(1)),
            "자재코드": code,
            "자재명": SJ_KNOWN_NAMES.get(code, name),
            "수량": _zim_num(qm.group(3)),
            "수량단위": qm.group(4),
            "단가_외화": _zim_num(qm.group(5)),
            "금액_외화": _zim_num(qm.group(6)),
        })
    d["items"] = items
    return d


def validate_sj_declaration(d: dict):
    """합계 검증. 통과하면 None, 실패하면 사유 문자열. (추측 기입 방지)"""
    if not d.get("신고번호") or not d.get("신고일자"):
        return "신고번호/신고일자 추출 실패"
    if not d.get("B/L번호"):
        return "B/L번호 추출 실패"
    if not d.get("items"):
        return "품목 추출 실패"
    if not d.get("rate"):
        return "환율 추출 실패"
    nos = [it["no"] for it in d["items"]]
    if len(set(nos)) != len(nos):
        return f"품목 란번호 중복 {nos}"
    amt_sum = round(sum(it["금액_외화"] for it in d["items"]), 2)
    if d.get("pay_amount") is not None and abs(amt_sum - d["pay_amount"]) > 1:
        return f"품목 합계 {amt_sum:,} != 결제금액 {d['pay_amount']:,} ({d.get('currency')})"
    krw_sum = sum(round(it["금액_외화"] * d["rate"]) for it in d["items"])
    if d.get("cif_krw") and abs(krw_sum - d["cif_krw"]) > 100:
        return f"원화 환산 합계 {krw_sum:,} != 총과세가격 {int(d['cif_krw']):,}"
    for it in d["items"]:
        if abs(it["수량"] * it["단가_외화"] - it["금액_외화"]) > 1:
            return f"란 {it['no']}: 수량x단가 {it['수량'] * it['단가_외화']:,.2f} != 금액 {it['금액_외화']:,}"
    return None


def append_sj_row(ws, header_row, col_map, d, it, now_stamp, ocr_used):
    """SJ 필증 품목(란) 1개를 새 행으로 신고일자 순서 자리에 넣는다(append_zimmer_row와 같은 방식)."""
    last_row = ws.max_row
    insert_row = find_direct_arrange_insert_row(ws, header_row, col_map, d["신고일자"])
    if insert_row <= last_row:
        ws.insert_rows(insert_row)
        style_src_row = insert_row + 1
    else:
        style_src_row = last_row if last_row >= header_row + 1 else header_row
    copy_row_format(ws, style_src_row, insert_row, col_map)

    rate = d["rate"]
    remark = (f"SJ관세사무소 필증 자동반영({now_stamp}) | {d.get('currency') or 'USD'} 단가 {it['단가_외화']:,g}"
              f" / 금액 {it['금액_외화']:,g} x 환율 {rate:,.4f} | 란 NO.{it['no']:02d}")
    if ocr_used:
        remark += " | 스캔본 OCR 판독(합계 검증 통과)"
    values = {
        "Ship From": SJ_SHIP_FROM,
        "신고일자": d["신고일자"],
        "B/L번호": d["B/L번호"],
        "신고번호": d["신고번호"],
        "Hs code": d.get("Hs code", ""),
        "요건대상여부": "N",
        "자재코드": it["자재코드"],
        "자재명": it["자재명"],
        "수량": it["수량"],
        "수량단위": it["수량단위"],
        "단가": int(round(it["단가_외화"] * rate)),
        "금액": int(round(it["금액_외화"] * rate)),
        "무역거래처상호": d.get("무역거래처상호", ""),
        "적출국코드": d.get("적출국코드", ""),
        "관세율종가": d.get("관세율종가", ""),
        "원산지코드": d.get("원산지코드", ""),
        "REMARK": remark,
    }
    for col_name, val in values.items():
        if col_name in col_map:
            set_cell(ws, insert_row, col_map, col_name, val)
    return insert_row


def process_sj_pdf(f, path, fp, ws, header_row, col_map, existing_decl_set, db, now_stamp):
    """`_SJ_*.pdf` 1개 처리. 반환: 새로 추가한 행 수.
    db[f]['sj_done']=True 가 되면 같은 파일은 다시 처리하지 않는다(실패/검증불통과는 done 안 찍어 재시도+경고)."""
    text = extract_text_all_pages(path)
    ocr_used = False
    if len(text.strip()) < 80:
        try:
            text = ocr_pdf_text(path)
            ocr_used = True
        except Exception as e:
            log(f"⚠️ [SJ 필증] {f}: 텍스트 없음 + OCR 실패({type(e).__name__}: {e}) - 수동 확인 필요")
            return 0

    d = parse_sj_declaration(text)
    if not d.get("신고번호"):
        # 필증이 아닌 첨부(슬립지 등)로 보인다. 계속 경고하지 않도록 한 번만 알리고 완료 처리.
        log(f"⚠️ [SJ 필증] {f}: 신고번호 없음 - 필증이 아닌 첨부로 보고 건너뜀(필증이면 수동 확인)")
        fp["sj_done"] = True
        fp["decl_no"] = ""
        fp["deliveries"] = []
        fp["processed_at"] = datetime.now().isoformat(timespec="seconds")
        db[f] = fp
        return 0

    why = validate_sj_declaration(d)
    if why:
        log(f"⚠️ [SJ 필증] {f}: 신고번호 {d['신고번호']} 검증 실패({why}){' [OCR]' if ocr_used else ''} "
            f"- 추측 기입 안 함, 수동 확인 필요")
        return 0

    fp["decl_no"] = d["신고번호"]
    fp["deliveries"] = []
    fp["processed_at"] = datetime.now().isoformat(timespec="seconds")
    fp["sj_done"] = True
    if d["신고번호"] in existing_decl_set:
        log(f"[SJ 필증] {f}: 신고번호 {d['신고번호']} 이미 반영됨 - 건너뜀(정정 필증이면 수동 확인)")
        db[f] = fp
        return 0

    for it in d["items"]:
        append_sj_row(ws, header_row, col_map, d, it, now_stamp, ocr_used)
    total_fx = round(sum(it["금액_외화"] for it in d["items"]), 2)
    log(f"[SJ 필증] {f}: 신고번호={d['신고번호']} 신고일={d['신고일자']} B/L={d['B/L번호']} → {len(d['items'])}행 신규 추가 "
        f"({d.get('currency')} {total_fx:,} x {d['rate']:,.4f}){' [OCR]' if ocr_used else ''}")
    existing_decl_set.add(d["신고번호"])
    db[f] = fp
    return len(d["items"])


def update_excel():
    log("자동 업데이트 시작")

    if not os.path.exists(PDF_DIR):
        log(f"❌ PDF 폴더가 존재하지 않습니다: {PDF_DIR}")
        return

    backup_excel()

    wb = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"시트 '{SHEET_NAME}' 를 찾을 수 없습니다. 현재 시트: {wb.sheetnames}")
    ws = wb[SHEET_NAME]

    # 🌟 추가 6: Delivery Number를 헤더 스캔 목록에 추가
    required_for_header_scan = [
        "본사선적일자", "신고일자", "용마 실제 입고", "B/L번호", "신고번호",
        "자재코드", "자재명", "수량", "REMARK", "Delivery Number"
    ]
    header_row = find_header_row(ws, required_for_header_scan, max_scan_rows=30)
    col_map = build_header_map(ws, header_row)

    log(f"헤더 행: {header_row}")
    log("=== 엑셀 실제 컬럼명 ===")
    log(str(list(col_map.keys())))
    log("========================")

    # 🌟 추가 7: Delivery Number를 필수 컬럼 목록에 추가
    required_cols = [
        "본사선적일자", "신고일자", "용마 실제 입고", "B/L번호", "신고번호", "Hs code", "요건대상여부",
        "자재코드", "자재명", "수량", "수량단위", "단가", "금액",
        "무역거래처상호", "적출국코드", "관세율종가", "원산지코드",
        "REMARK", "Delivery Number"
    ]
    for c in required_cols:
        if c not in col_map:
            raise ValueError(f"엑셀에 '{c}' 컬럼이 없습니다. 현재 컬럼: {list(col_map.keys())}")

    # ✅ 속도 개선: 엑셀의 기존 신고번호를 set으로 한 번만 구축
    existing_decl_set = build_existing_decl_set(ws, header_row, col_map)

    # ✅ 부분 반영 누락 방지(2026-09-28, 44820-26-721797M / Delivery 9985857 사례):
    # 한 필증에 Delivery가 여러 개일 때, PDF 처리 시점에 일부 Delivery 행만 엑셀에
    # 있으면 그 행만 채워지고 신고번호가 '반영됨'으로 잡혀 나중에 추가된 행은 영영
    # 안 채워졌다. → 신고번호 빈칸 행의 Delivery 목록을 모아, 이 PDF의 Delivery와
    # 겹치면 '빈칸 채움 전용(fill_only)'으로 재처리한다(수정신고 덮어쓰기는 안 함).
    blank_decl_deliveries = set()
    _bc = build_row_cache(ws, header_row + 1, ws.max_row, col_map,
                          keys=["신고번호", "자재코드", "Delivery Number", "B/L번호"])
    blank_decl_awbs = set()  # 2026-11-24 AWB 보정 매칭용
    for _decl, _code, _dn, _bl in zip(_bc["신고번호"], _bc["자재코드"], _bc["Delivery Number"], _bc["B/L번호"]):
        if is_valid_decl_no(_decl) or not normalize_item_code(_code or ""):
            continue
        blank_decl_deliveries.update(normalize_delivery_tokens(_dn))
        if awb_key(_bl):
            blank_decl_awbs.add(awb_key(_bl))
    recent_cutoff = (datetime.now() - timedelta(days=30)).isoformat(timespec="seconds")

    db = load_processed_db()
    pdf_files_all = [f for f in os.listdir(PDF_DIR) if f.lower().endswith(".pdf")]
    pdf_files_all.sort()

    to_process = []
    for f in pdf_files_all:
        p = os.path.join(PDF_DIR, f)
        fp = file_fingerprint(p)
        prev = db.get(f)

        # 파일 자체가 신규이거나 내용이 바뀐 경우
        fp_changed = (
            (prev is None)
            or (prev.get("sha256_2mb") != fp["sha256_2mb"])
            or (prev.get("size") != fp["size"])
        )

        # SJ관세사무소 필증(_SJ_*.pdf): 일반 경로(Delivery 매칭/빈칸 채움)를 안 타고 process_sj_pdf가
        # 새 행을 직접 추가한다. 한 번 처리 완료(sj_done)되면 파일이 바뀌기 전까지 다시 보지 않는다.
        if f.startswith(SJ_FILE_PREFIX):
            if fp_changed or not (prev or {}).get("sj_done"):
                to_process.append((f, p, fp, "sj"))
            continue

        # ✅ 순서 의존 누락 방지:
        # 이전에 '처리됨'으로 기록됐더라도, 그 신고번호가 아직 엑셀에 반영되지
        # 않았으면 재처리한다. (PDF가 채울 빈 행보다 먼저 도착해 '봤지만 못 채운'
        # 경우 — 나중에 빈 행이 생겨도 fingerprint가 같아 영영 누락되던 문제)
        prev_decl = normalize_decl_no(prev.get("decl_no", "")) if prev else ""
        decl_reflected = bool(prev_decl) and (prev_decl in existing_decl_set)

        if fp_changed or (not decl_reflected):
            to_process.append((f, p, fp, "normal"))
            continue

        # 이미 반영된 PDF라도 빈칸 행과 Delivery가 겹치면 빈칸 채움 전용으로 재처리.
        # (deliveries 기록이 없는 기존 항목은 최근 30일 처리분만 한 번 재파싱해 기록)
        prev_dns = prev.get("deliveries")
        if prev_dns is None:
            if (prev.get("processed_at") or "") >= recent_cutoff:
                to_process.append((f, p, fp, "fill_only"))
        elif set(prev_dns) & blank_decl_deliveries:
            to_process.append((f, p, fp, "fill_only"))
        elif prev.get("awb") and prev.get("awb") in blank_decl_awbs:
            to_process.append((f, p, fp, "fill_only"))

    log(f"PDF 발견: {len(pdf_files_all)}개 / 처리 대상(신규·변경): {len(to_process)}개")
    if not to_process:
        log("신규/변경된 PDF가 없습니다.")
        write_unmapped_report(ws, header_row, col_map, {}, existing_decl_set)  # 미반영 필증 0건 → 리포트 비움
        return

    pending_new = {}  # 신규 신고 필증(일반 경로) - 매핑 실패 리포트용

    now_stamp = datetime.now().strftime("%Y-%m-%d %H:%M")

    parsed_by_decl_correction = {}
    correction_meta = {}  # 신고번호 → 수정 필증 정보(안내 메일용)
    candidates_by_code_new = {}

    correction_pdf_count = 0
    new_pdf_count = 0
    direct_arrange_appended = 0
    zimmer_appended = 0
    zimmer_awb_po = load_zimmer_awb_po()
    zimmer_yongma_queue = []

    # ✅ 알림 메일 발송 이력 로드 (중복 방지)
    alert_sent_db = load_alert_sent_db()

    sj_appended = 0
    # SJ 필증은 신고일자 순서대로 넣어야 같은 날짜끼리 먼저 받은 순서가 유지된다(파일명=수신일시 순).
    to_process.sort(key=lambda x: (x[3] != "sj", x[0]))
    for f, path, fp, mode in to_process:
        if mode == "sj":
            try:
                sj_appended += process_sj_pdf(f, path, fp, ws, header_row, col_map,
                                              existing_decl_set, db, now_stamp)
            except Exception as e:
                log(f"⚠️ [SJ 필증] {f}: 처리 중 오류 {type(e).__name__}: {e} - 수동 확인 필요")
            continue

        data = parse_pdf(path)
        decl_no = (data.get("신고번호") or "").strip()

        if not decl_no:
            log(f"⚠️ 신고번호 추출 실패: {f} (스킵)")
            continue

        # 관세법인이 필증 비고란 DELIVERY NO.를 잘못 적은 건 → 정정표 기준으로 매칭
        _dn_fix = DELIVERY_FIX_BY_DECL.get(normalize_decl_no(decl_no))
        if _dn_fix:
            log(f"[Delivery 정정] {f}: 필증 {data.get('Delivery Numbers', [])} → {_dn_fix} (DELIVERY_FIX_BY_DECL)")
            # 2026-11-24: 채워지는 행 REMARK에 사유를 남긴다(재무 신고번호 확인 요청 시 근거).
            _orig_dn = ", ".join(str(x) for x in data.get("Delivery Numbers", [])) or "없음"
            data["_remark_note"] = (f"필증 Delivery 오기({_orig_dn}) → 실제 {', '.join(_dn_fix)}로 "
                                    f"정정 매핑(관세법인 기재 오류)")
            data["Delivery Numbers"] = list(_dn_fix)
            data["Delivery Number"] = _dn_fix[0]

        decl_no_norm = normalize_decl_no(decl_no)
        is_correction = (decl_no_norm in existing_decl_set)
        fill_only = (mode == "fill_only")

        # ✅ 2026-10-01: TO/Delivery 없는 직접발송 특례(B/L 기준) - 첫 처리 시에는
        # 매칭될 빈 행이 없으므로 새 행을 바로 추가하고, 이 PDF는 일반 경로를 타지 않는다.
        # (재처리 시엔 신고번호가 이미 반영돼 있어 is_correction=True가 되고,
        #  그 다음부턴 overwrite_correction_rows가 정정만 처리 - 중복 추가 안 됨)
        bl_norm = normalize_bl_no(data.get("B/L번호", ""))
        override = DIRECT_ARRANGE_OVERRIDES.get(bl_norm)
        if override and not is_correction and not fill_only:
            expected_codes = override.get("item_codes")
            appended = 0
            for it in data.get("items", []):
                code_norm = normalize_item_code(it.get("자재코드") or "")
                if expected_codes and code_norm not in expected_codes:
                    log(f"⚠️ [직접발송 특례] {f}: B/L={bl_norm}에 예상 밖 자재코드 {code_norm} "
                        f"- 자동추가 스킵(수동 확인 필요)")
                    continue
                append_direct_arrange_row(ws, header_row, col_map, it, data, override, now_stamp)
                appended += 1

            if appended:
                log(f"[직접발송 특례] {f}: B/L={bl_norm} → {appended}행 신규 추가 "
                    f"(Ship From={override.get('ship_from')}, 신고번호={decl_no})")
                existing_decl_set.add(decl_no_norm)
                direct_arrange_appended += appended
                fp["decl_no"] = decl_no_norm
                fp["deliveries"] = []
                fp["processed_at"] = datetime.now().isoformat(timespec="seconds")
                db[f] = fp
                continue

        # ✅ 2026-10-14: Zimmer 직수입(무역거래처 ZIMMER) - Delivery Number가 없으니 직접발송 특례처럼
        # 품목마다 새 행을 신고일자 순서로 넣는다. 한 번 들어가면 신고번호가 엑셀에 있어 다음부터는
        # is_correction이 되는데, 일반 정정 경로(overwrite_correction_rows)는 EUR 단가로 금액을 다시
        # 계산해 원화 값을 덮어쓰므로 Zimmer 건은 그 경로로 보내지 않는다(정정은 수동 확인).
        if "ZIMMER" in (data.get("무역거래처상호") or "").upper():
            fp["decl_no"] = decl_no_norm
            fp["deliveries"] = []
            fp["processed_at"] = datetime.now().isoformat(timespec="seconds")
            if fill_only or is_correction:
                if is_correction and not fill_only:
                    log(f"[Zimmer 직수입] {f}: 신고번호 {decl_no} 이미 반영됨 - 정정 경로 생략(변경 시 수동 확인)")
                db[f] = fp
                continue
            ztext = extract_text_all_pages(path)
            z = parse_zimmer_declaration(ztext)
            item_sum = round(sum(it.get("금액_외화") or 0 for it in z["items"]), 2)
            if not z["items"] or not z["rate"]:
                log(f"⚠️ [Zimmer 직수입] {f}: 품목/환율 추출 실패(품목 {len(z['items'])}개, 환율 {z['rate']}) - 수동 확인 필요")
                continue
            if z["pay_amount"] is not None and abs(item_sum - z["pay_amount"]) > 1:
                log(f"⚠️ [Zimmer 직수입] {f}: 품목 합계 {item_sum:,} != 결제금액 {z['pay_amount']:,} "
                    f"({z['currency']}) - 추측 기입 안 함, 수동 확인 필요")
                continue
            po_note = zimmer_awb_po.get(normalize_bl_no(data.get("B/L번호", "")), "")
            for zit in z["items"]:
                append_zimmer_row(ws, header_row, col_map, zit, data, z["rate"], z["currency"], po_note, now_stamp)
            log(f"[Zimmer 직수입] {f}: 신고번호={decl_no}, B/L={data.get('B/L번호')} → {len(z['items'])}행 신규 추가 "
                f"({z['currency']} {item_sum:,} x {z['rate']}){' / ' + po_note if po_note else ''}")
            existing_decl_set.add(decl_no_norm)
            zimmer_appended += len(z["items"])
            zimmer_yongma_queue.append({
                "신고번호": decl_no, "B/L번호": data.get("B/L번호", ""), "items": z["items"],
                "pdf_path": path,
                "po_pr": resolve_zimmer_po_pr(normalize_bl_no(data.get("B/L번호", "")), po_note),
            })
            db[f] = fp
            continue

        if fill_only:
            log(f"[빈칸 재확인] {f} (Delivery {data.get('Delivery Numbers', [])})")
        elif is_correction:
            correction_pdf_count += 1
            parsed_by_decl_correction.setdefault(decl_no_norm, {})
            correction_meta[decl_no_norm] = {
                "신고번호": decl_no, "신고번호_norm": decl_no_norm,
                "B/L번호": data.get("B/L번호", ""), "신고일자": data.get("신고일자", ""),
                "pdf_file": f, "pdf_path": path, "sha": fp.get("sha256_2mb", ""),
            }
        else:
            new_pdf_count += 1
            # 2026-11-24 매핑 실패 리포트용(저장 후 신고번호가 실적에 안 들어갔으면 _unmapped_declarations.json)
            pending_new[decl_no_norm] = {
                "신고번호": decl_no, "파일": f, "B/L번호": data.get("B/L번호", ""),
                "신고일자": data.get("신고일자", ""),
                "필증_Delivery": [str(n) for n in data.get("Delivery Numbers", []) if n],
                "자재코드": sorted({normalize_item_code(it.get("자재코드") or "")
                                for it in data.get("items", []) if it.get("자재코드")}),
            }

        for it in data.get("items", []):
            code = normalize_item_code(it.get("자재코드") or "")
            if not code:
                continue

            candidate = {
                "신고번호": decl_no,
                "Delivery Numbers": data.get("Delivery Numbers", []),
                "Delivery Number": data.get("Delivery Number", ""), # 🌟 추가 8: 추출된 Delivery Number 기억하기
                "신고일자": data.get("신고일자", ""),
                "입항일": data.get("입항일", ""),
                "용마입고": data.get("용마입고", ""),
                "B/L번호": data.get("B/L번호", ""),
                "Hs code": (it.get("Hs code") or data.get("Hs code", "")),
                "요건대상여부": (it.get("요건대상여부") or data.get("요건대상여부", "N")),
                "무역거래처상호": data.get("무역거래처상호", ""),
                "적출국코드": data.get("적출국코드", ""),
                "관세율종가": (it.get("관세율종가") or data.get("관세율종가", "")),
                "원산지코드": (it.get("원산지코드") or data.get("원산지코드", "")),
                "수량단위": it.get("수량단위", ""),
                "단가": it.get("단가", 0),
                "_신고일_dt": data.get("_신고일_dt"),
                "_입항일_dt": data.get("_입항일_dt"),
                "_remark_note": data.get("_remark_note", ""),
            }

            # ✅ 후보는 항상 candidates_by_code_new에 적재 (쪼개진 빈 행 채움에 필요)
            candidate["_is_correction"] = bool(is_correction)
            candidates_by_code_new.setdefault(code, []).append(candidate)

            if is_correction and not fill_only:
                # 수정신고: 같은 신고번호 + 같은 자재코드 전부 업데이트 (기존 행 정정용)
                parsed_by_decl_correction[decl_no_norm][code] = candidate

        # ✅ 감시 자재코드 매칭 → 알림 메일 발송
        alert_targets = []
        for it in data.get("items", []):
            code_norm = normalize_item_code(it.get("자재코드") or "")
            if code_norm in ALERT_CODE_NAMES:
                alert_targets.append({
                    "자재코드": code_norm,
                    "제품명":   ALERT_CODE_NAMES[code_norm],
                    "수량":     safe_float(it.get("수량") or 0),
                    "신고번호": decl_no,
                    "용마입고": data.get("용마입고", ""),
                    "AWB":      data.get("B/L번호", ""),
                })
        if alert_targets:
            # 2026-07-07 일시중단: 이 알림 메일이 "+2영업일 추정치"를 인용하는데,
            # 이제 그 추정치를 안 씀. OTBI 실제입고 파이프라인(otbi_receipt_updater.py)이
            # 실제 입고 확인 시점에 알림을 보내도록 옮길 예정 — 그게 검증되면
            # 이 블록과 send_customs_alert()을 완전히 제거할 것.
            pass  # send_customs_alert(f, alert_targets, alert_sent_db)

        fp["decl_no"] = decl_no_norm
        fp["deliveries"] = [normalize_delivery_no(n) for n in data.get("Delivery Numbers", []) if n]
        fp["awb"] = awb_key(data.get("B/L번호", ""))
        fp["processed_at"] = datetime.now().isoformat(timespec="seconds")
        db[f] = fp

    log(f"[SUMMARY] 정정(수정신고) PDF: {correction_pdf_count}개 / 신규신고 PDF: {new_pdf_count}개 / "
        f"직접발송 특례 신규추가: {direct_arrange_appended}행 / Zimmer 직수입 신규추가: {zimmer_appended}행 / "
        f"SJ 필증 신규추가: {sj_appended}행")
    if correction_pdf_count > 0:
        log("→ 정정 PDF도 '쪼개진 빈 행' 채움을 위해 후보로는 사용하지만, 날짜 fallback에는 쓰지 않고 Delivery 매칭으로만 채웁니다.")

    correction_updated = 0
    correction_decl_count = 0
    correction_mail_queue = []
    for decl_no, code_map in parsed_by_decl_correction.items():
        chg = []
        u = overwrite_correction_rows(ws, header_row, col_map, decl_no, code_map, now_stamp, changes=chg)
        if u > 0:
            correction_decl_count += 1
            correction_updated += u
            info = dict(correction_meta.get(decl_no) or {"신고번호": decl_no, "신고번호_norm": decl_no})
            info["rows_updated"] = u
            info["changes"] = chg
            correction_mail_queue.append(info)

    new_updated = 0
    if candidates_by_code_new:
        new_updated = fill_new_rows(ws, header_row, col_map, candidates_by_code_new)

    wb.save(EXCEL_FILE)
    save_processed_db(db)

    try:
        write_unmapped_report(ws, header_row, col_map, pending_new,
                              build_existing_decl_set(ws, header_row, col_map))
    except Exception as e:
        log(f"⚠️ 매핑 실패 리포트 작성 오류(엑셀 반영과 무관): {type(e).__name__}: {e}")

    # ✅ 수정신고 안내 초안 (엑셀 저장이 끝난 뒤에만 - 저장 실패 시 초안도 안 만든다)
    for info in correction_mail_queue:
        create_correction_draft(info, alert_sent_db)

    # ✅ Zimmer 통관 완료 → 용마 입고 요청(PO/PR) 메일 (엑셀 저장 성공 후에만)
    for info in zimmer_yongma_queue:
        send_zimmer_yongma_mail(info, alert_sent_db)

    # ✅ 알림 메일 발송 이력 저장
    save_alert_sent_db(alert_sent_db)

    log("엑셀 저장 완료")
    log(f"수정신고(같은 신고번호) 정정: 신고 {correction_decl_count}건 / 업데이트 {correction_updated}행")
    log(f"신규(신고번호 빈칸만 채움): 업데이트 {new_updated}행")
    log(f"처리 DB 저장: {PROCESSED_DB}")


def zimmer_yongma_manual(pdf_name: str, dry_run: bool) -> None:
    """이미 실적에 반영된 Zimmer 필증의 용마 입고 요청 메일을 수동으로 보낸다.
    사용: python pdf_auto_updater.py --zimmer-yongma _IMP_xxx.pdf [--dry-run]"""
    path = pdf_name if os.path.isabs(pdf_name) else os.path.join(PDF_DIR, pdf_name)
    data = parse_pdf(path)
    z = parse_zimmer_declaration(extract_text_all_pages(path))
    bl = normalize_bl_no(data.get("B/L번호", ""))
    info = {"신고번호": data.get("신고번호", ""), "B/L번호": data.get("B/L번호", ""),
            "items": z["items"], "pdf_path": path,
            "po_pr": resolve_zimmer_po_pr(bl, load_zimmer_awb_po().get(bl, ""))}
    sent_db = load_alert_sent_db()
    send_zimmer_yongma_mail(info, sent_db, dry_run=dry_run)
    if not dry_run:
        save_alert_sent_db(sent_db)


if __name__ == "__main__":
    import sys
    if "--zimmer-yongma" in sys.argv:
        zimmer_yongma_manual(sys.argv[sys.argv.index("--zimmer-yongma") + 1], "--dry-run" in sys.argv)
    else:
        update_excel()
