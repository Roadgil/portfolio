# -*- coding: utf-8 -*-
"""FSE PO 백오더 품목을 IR/Intransit 통합파일의 'Urgent Item' 시트에 기입한다(2026-10-07).

통합파일은 살아있는 수식이 많은 원본 업무 파일이라 다음 원칙을 지킨다:
  - 건드리는 칸은 **빈 행의 A(Request Date)/B(P/N)/D(수량)/E(요청자)/G(Remarks)뿐**.
    C(Description)/I/J/K 수식은 미리 채워져 있으므로 그대로 둔다(I/J/K freeze는
    urgent_item_freezer.py의 역할이라 중복 수정 금지).
  - 하루 첫 기입 전에 백업 사본을 만든다.
  - openpyxl 저장 직후 xlsx_extlink_fix.fix_external_links로 실적파일 외부링크 Id를
    보정한다(안 하면 Excel이 링크를 끊는다 - ir-file-external-link-broken-by-openpyxl).
  - 같은 PO의 같은 품번은 Remarks의 'FSE PO {번호}' 태그로 중복 기입을 막는다.
  - 파일이 Excel 등에서 열려 있으면 PermissionError - 재시도 후 예외로 올린다(호출부가
    state에 남겨 다음 스캔에서 다시 시도).
"""
import datetime
import os
import shutil
import sys
import time

IR_PATH = (r"C:\Users\<user>\OneDrive - Candela\Syneron-Candela Korea - Operation"
           r"\10. 수입\IR 신청목록 & Instransit(20260303~).xlsx")
SCHED_DIR = (r"C:\Users\<user>\OneDrive - Candela\Syneron-Candela Korea - Operation"
             r"\10. 수입\작업스케줄러")
SHEET = "Urgent Item"
COL_DATE, COL_PN, COL_QTY, COL_REQ, COL_REMARK = 1, 2, 4, 5, 7   # A, B, D, E, G


def _log(msg):
    print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}]   [Urgent Item] {msg}", flush=True)


def _backup_once_per_day(path):
    stem, ext = os.path.splitext(path)
    bak = f"{stem}_백업_{datetime.date.today():%Y%m%d}_FSEPO백오더{ext}"
    if not os.path.exists(bak):
        shutil.copy2(path, bak)
        _log(f"백업 사본 생성: {os.path.basename(bak)}")
    return bak


def _write_once(rows, path):
    import openpyxl
    wb = openpyxl.load_workbook(path, keep_links=True)
    ws = wb[SHEET]

    last = 1
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, COL_PN).value not in (None, ""):
            last = r
            break

    existing = {}
    for r in range(2, last + 1):
        pn = ws.cell(r, COL_PN).value
        remark = str(ws.cell(r, COL_REMARK).value or "")
        if pn:
            existing.setdefault(str(pn).strip(), []).append(remark)

    written, skipped = [], []
    next_row = last + 1
    for row in rows:
        pn, tag = str(row["pn"]).strip(), row["tag"]
        if any(tag in rm for rm in existing.get(pn, [])):
            skipped.append(f"{pn}(이미 기입됨)")
            continue
        # 빈 행인지 확인 - C/I/J/K 수식 행이어야 하고 A/B/D/E는 비어 있어야 한다
        while any(ws.cell(next_row, c).value not in (None, "")
                  for c in (COL_DATE, COL_PN, COL_QTY, COL_REQ)):
            next_row += 1
        ref_fmt = ws.cell(last, COL_DATE).number_format
        ws.cell(next_row, COL_DATE).value = datetime.datetime.combine(
            datetime.date.today(), datetime.time())
        ws.cell(next_row, COL_DATE).number_format = ref_fmt
        ws.cell(next_row, COL_PN).value = pn
        ws.cell(next_row, COL_QTY).value = int(row["qty"])
        ws.cell(next_row, COL_REQ).value = row.get("requester") or ""
        ws.cell(next_row, COL_REMARK).value = row["remark"]
        written.append(f"{next_row}행 {pn} x{row['qty']} ({row.get('requester') or '요청자 미상'})")
        next_row += 1

    if not written:
        return written, skipped
    wb.save(path)
    try:
        sys.path.insert(0, SCHED_DIR)
        from xlsx_extlink_fix import fix_external_links
        for msg in fix_external_links(path):
            _log(f"외부링크 보정: {msg}")
    except Exception as e:
        _log(f"[경고] 외부링크 보정 실패: {e}")
    return written, skipped


def add_urgent_rows(rows, path=IR_PATH, retries=3, wait_sec=30, backup=True):
    """rows: [{"pn", "qty", "requester", "remark", "tag"}] - tag는 중복 판별용 문자열
    (예: 'FSE PO 00606309'), remark에 포함돼 있어야 한다.
    반환: (기입한 목록, 건너뛴 목록). 파일이 잠겨 있으면 PermissionError."""
    if not rows:
        return [], []
    if backup:
        _backup_once_per_day(path)
    for attempt in range(1, retries + 1):
        try:
            written, skipped = _write_once(rows, path)
            for w in written:
                _log(f"기입: {w}")
            for s in skipped:
                _log(f"건너뜀: {s}")
            return written, skipped
        except PermissionError:
            if attempt == retries:
                raise
            _log(f"파일이 열려 있어 접근 실패({attempt}/{retries}) - {wait_sec}초 후 재시도")
            time.sleep(wait_sec)
