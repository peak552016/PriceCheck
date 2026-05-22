"""
excel_writer.py  (v6)
======================
Excel writer สำหรับ SNKRDUNK Global (ราคา USD)

Layout:
  Sheet "Master" (Last sold)
    Col A: item_id      (merged ข้าม 3 rows)
    Col B: card_code    (merged)
    Col C: apparel_id   (merged, hyperlink → /en/trading-cards/{id})
    Col D: name_en      (merged)
    Col E: condition    (PSA10/A/B — แตก 3 rows)
    Col F+: ราคารายวัน 6 cols/day = 3 USD + 3 THB
            (Last1_USD, Last2_USD, Last3_USD | Last1_THB, Last2_THB, Last3_THB)

  Sheet "MinPrice"
    Col A-D: meta (เหมือน Master, merged 3 rows)
    Col E: condition (PSA10/A/B — แตก 3 rows)
    Col F+: ราคา min ask รายวัน 2 cols/day = USD + THB

  Sheet "Settings"
    B2: USD_TO_THB (default 32.7.0)
    → สูตร THB = USD × Settings!$B$2

  Sheet "Log": บันทึก not_found / error
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule


# =============================================================================
# STYLE CONSTANTS
# =============================================================================

HEADER_FILL_META = PatternFill("solid", start_color="1F4E78")    # น้ำเงิน
HEADER_FILL_USD  = PatternFill("solid", start_color="2E75B6")    # ฟ้า — USD
HEADER_FILL_THB  = PatternFill("solid", start_color="C65911")    # ส้ม — THB
HEADER_FILL_COND = PatternFill("solid", start_color="548235")    # เขียว — condition

HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
META_FONT = Font(name="Arial", size=10)
CENTER = Alignment(horizontal="center", vertical="center")

# โครงคอลัมน์ meta: 5 cols (item_id, card_code, apparel_id, name_en, condition)
META_COLS = 5

# Conditions (ต้องตรงกับ TARGET_CONDITIONS ใน scraper)
CONDITIONS = ["PSA10", "A", "B"]
ROWS_PER_CARD = len(CONDITIONS)  # 3

# Top-N ราคา Last sold
TOP_N = 3

# Master: 6 cols/day = 3 USD + 3 THB
# MinPrice: 2 cols/day = 1 USD + 1 THB

# Default rate
DEFAULT_USD_TO_THB = 32.7
DEFAULT_USD_TO_JPY = 154.0   # ใช้สำหรับ JPY_Daily sheet (JPY = USD × rate)


# =============================================================================
# WORKBOOK INIT
# =============================================================================

def _ensure_workbook(path: Path) -> Workbook:
    """โหลด workbook ถ้ามี / สร้างใหม่"""
    if path.exists():
        return load_workbook(path)

    wb = Workbook()
    wb.remove(wb.active)

    # ----- Settings sheet -----
    ws_s = wb.create_sheet("Settings")
    ws_s["A1"] = "Key"
    ws_s["B1"] = "Value"
    for col in (1, 2):
        c = ws_s.cell(1, col)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL_META
    ws_s["A2"] = "USD_TO_THB"
    ws_s["B2"] = DEFAULT_USD_TO_THB
    ws_s["B2"].number_format = "0.0000"
    ws_s["A3"] = "USD_TO_JPY"
    ws_s["B3"] = DEFAULT_USD_TO_JPY
    ws_s["B3"].number_format = "0.00"
    ws_s["A4"] = "Last_updated"
    ws_s["B4"] = dt.datetime.now().isoformat(timespec="seconds")
    # เวลาประมวลผล (จะถูกอัปเดตทุกครั้งที่ write_results)
    ws_s["A5"] = "Avg_time_per_card"
    ws_s["B5"] = "-"
    ws_s["A6"] = "Total_scrape_time"
    ws_s["B6"] = "-"

    # comment guide
    ws_s["A8"] = "หมายเหตุ:"
    ws_s["A9"] = "ราคา THB = USD × USD_TO_THB (Sheet Master, MinPrice)"
    ws_s["A10"] = "ราคา JPY = USD × USD_TO_JPY (Sheet JPY_Daily)"
    ws_s["A11"] = "ปรับ B2/B3 ได้ตรงๆ ใน Excel → ราคาทั้งหมด recalc อัตโนมัติ"
    ws_s["A12"] = "Avg/Total time = เวลาประมวลผลรอบล่าสุด"
    for r in (8, 9, 10, 11, 12):
        ws_s.cell(r, 1).font = Font(italic=True, color="666666")
    ws_s.column_dimensions["A"].width = 18
    ws_s.column_dimensions["B"].width = 24

    # ----- Master sheet (Last sold by condition, USD+THB) -----
    ws_m = wb.create_sheet("Master")
    _init_meta_headers(ws_m)

    # ----- MinPrice sheet (min ask by condition, USD+THB) -----
    ws_p = wb.create_sheet("MinPrice")
    _init_meta_headers(ws_p)

    # ----- JPY_Daily sheet (ราคา min JPY จาก JP site, 1 row/card 1 col/day) -----
    # ----- JPY_Daily sheet (ราคา min JPY แยกตาม condition) -----
    # JPY ที่ได้จาก /v1/apparels/{id} field "usedMinPrice" เป็นค่ารวม
    # แต่เราต้องการแยก condition ก็จะคำนวณจาก USD × USD_TO_JPY rate
    # โครงสร้างเหมือน MinPrice: 3 rows/card (PSA10/A/B), 1 col/day
    ws_j = wb.create_sheet("JPY_Daily")
    _init_meta_headers(ws_j)
    # ----- Log sheet -----
    ws_l = wb.create_sheet("Log")
    for col, h in enumerate(
        ["run_datetime", "item_id", "card_code", "status", "error_msg"], 1
    ):
        c = ws_l.cell(1, col, value=h)
        c.fill = HEADER_FILL_META
        c.font = HEADER_FONT
    ws_l.freeze_panes = "A2"
    for letter, width in zip("ABCDE", [12, 8, 18, 12, 60]):
        ws_l.column_dimensions[letter].width = width

    return wb


def _init_meta_headers(ws):
    """ตั้ง headers meta สำหรับ Master/MinPrice (เหมือนกันทั้งสอง)"""
    headers = ["item_id", "card_code", "apparel_id", "name_en", "condition"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(1, col, value=h)
        c.fill = HEADER_FILL_COND if h == "condition" else HEADER_FILL_META
        c.font = HEADER_FONT
        c.alignment = CENTER
    # freeze: lock column A-E (5 cols) และ row 1
    ws.freeze_panes = "F2"
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 38
    ws.column_dimensions["E"].width = 10
    ws.row_dimensions[1].height = 22


# =============================================================================
# DATE COLUMN MANAGEMENT
# =============================================================================

def _dates_in_sheet(ws, top_n: int) -> list[str]:
    """อ่าน list วันที่ที่มีอยู่ใน sheet (เรียงซ้าย→ขวา)

    Layout: META(5) | USD_d1(top_n) USD_d2(top_n) ... | THB_d1(top_n) THB_d2(top_n) ...

    หา date จากตัวแรกของแต่ละ USD block — header อาจอยู่ในรูป "YYYY-MM-DD\nLast1"
    ดึงเฉพาะ YYYY-MM-DD ด้านหน้า
    """
    if ws.max_column <= META_COLS:
        return []

    # cols_per_day = top_n (USD) + top_n (THB) = 2 × top_n
    cols_per_day = top_n * 2
    total = ws.max_column - META_COLS
    if total % cols_per_day != 0:
        n = total // cols_per_day
    else:
        n = total // cols_per_day

    dates = []
    import re
    for i in range(n):
        col = META_COLS + 1 + i * top_n  # ตัวแรกของ USD block ของวันที่ i
        val = ws.cell(1, col).value
        if val:
            m = re.match(r"^(\d{4}-\d{2}-\d{2})", str(val))
            if m:
                dates.append(m.group(1))
    return dates


def _ensure_date_columns(ws, date_str: str, top_n: int,
                         rate_ref="Settings!$B$2",
                         sec_format='"฿"#,##0.00;[Red]"฿"#,##0.00;"-"'):
    """ทำให้แน่ใจว่ามีคอลัมน์ของ date_str สำหรับ USD และ THB/JPY block

    Strategy: ถ้ามี date_str อยู่แล้ว → คืน col index เดิม
              ถ้าไม่มี → rebuild layout ทั้งหมด (เพื่อให้ formula refs ยังถูก)

    Args:
        rate_ref: cell อ้างอิงอัตราแลกเปลี่ยน (default = USD_TO_THB ที่ B2)
                  สำหรับ JPY_Daily ส่ง "Settings!$B$3" (USD_TO_JPY)
        sec_format: number format ของคอลัมน์รอง (THB หรือ JPY)

    Returns:
        (usd_start_col, sec_start_col) — ตำแหน่งคอลัมน์เริ่มของวันใหม่
    """
    dates = _dates_in_sheet(ws, top_n)

    # ถ้ามี date_str อยู่แล้ว → idempotent คืน col เดิม
    if date_str in dates:
        idx = dates.index(date_str)
        usd_col = META_COLS + 1 + idx * top_n
        thb_col = META_COLS + 1 + len(dates) * top_n + idx * top_n
        return usd_col, thb_col

    # ---- ต้องเพิ่มวันใหม่ — rebuild ทั้งหมด ----
    new_dates = dates + [date_str]
    n_old = len(dates)
    n_new = len(new_dates)

    # 1) backup ค่าเดิม (USD = value, THB = จะ regenerate formula)
    saved_usd = {}        # (row, date, slot) → value
    saved_thb = {}        # (row, date, slot) → True (regenerate formula)
    saved_fmt_usd = {}
    saved_fmt_thb = {}
    for r in range(2, ws.max_row + 1):
        for i, d in enumerate(dates):
            for slot in range(top_n):
                usd_col_old = META_COLS + 1 + i * top_n + slot
                thb_col_old = META_COLS + 1 + n_old * top_n + i * top_n + slot
                uc = ws.cell(r, usd_col_old)
                tc = ws.cell(r, thb_col_old)
                if uc.value is not None:
                    saved_usd[(r, d, slot)] = uc.value
                    saved_fmt_usd[(r, d, slot)] = uc.number_format
                if tc.value is not None:
                    saved_thb[(r, d, slot)] = True
                    saved_fmt_thb[(r, d, slot)] = tc.number_format

    # 2) เคลียร์ cell ทุก row, col ใน date area
    for r in range(1, ws.max_row + 1):
        for c in range(META_COLS + 1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.number_format = "General"
            cell.fill = PatternFill(fill_type=None)

    # 3) เขียน headers ใหม่
    for i, d in enumerate(new_dates):
        for slot in range(top_n):
            usd_col = META_COLS + 1 + i * top_n + slot
            thb_col = META_COLS + 1 + n_new * top_n + i * top_n + slot

            if top_n == 1:
                h_usd = h_thb = d
            else:
                h_usd = f"{d}\nLast{slot+1}"
                h_thb = f"{d}\nLast{slot+1}"

            cu = ws.cell(1, usd_col, value=h_usd)
            cu.fill = HEADER_FILL_USD
            cu.font = HEADER_FONT
            cu.alignment = Alignment(horizontal="center", vertical="center",
                                     wrap_text=True)
            ws.column_dimensions[get_column_letter(usd_col)].width = 12

            ct = ws.cell(1, thb_col, value=h_thb)
            ct.fill = HEADER_FILL_THB
            ct.font = HEADER_FONT
            ct.alignment = Alignment(horizontal="center", vertical="center",
                                     wrap_text=True)
            ws.column_dimensions[get_column_letter(thb_col)].width = 12

    ws.row_dimensions[1].height = 32 if top_n > 1 else 22

    # 4) restore ค่า USD + regenerate formula สกุลรอง (THB/JPY)
    for (r, d, slot), val in saved_usd.items():
        i = new_dates.index(d)
        usd_col = META_COLS + 1 + i * top_n + slot
        cell = ws.cell(r, usd_col, value=val)
        cell.font = META_FONT
        cell.number_format = saved_fmt_usd.get(
            (r, d, slot), '"$"#,##0.00;[Red]"$"#,##0.00;"-"')

    for (r, d, slot), _ in saved_thb.items():
        i = new_dates.index(d)
        usd_col = META_COLS + 1 + i * top_n + slot
        thb_col = META_COLS + 1 + n_new * top_n + i * top_n + slot
        usd_addr = f"{get_column_letter(usd_col)}{r}"
        # ถ้า USD cell เป็นตัวเลข → คูณ rate, ถ้าเป็น "-" → คืน "-"
        formula = f'=IF(ISNUMBER({usd_addr}),{usd_addr}*{rate_ref},"-")'
        cell = ws.cell(r, thb_col, value=formula)
        cell.font = META_FONT
        cell.number_format = saved_fmt_thb.get((r, d, slot), sec_format)

    idx_new = new_dates.index(date_str)
    usd_start = META_COLS + 1 + idx_new * top_n
    thb_start = META_COLS + 1 + n_new * top_n + idx_new * top_n
    return usd_start, thb_start


# =============================================================================
# ROW MANAGEMENT
# =============================================================================

def _find_card_start_row(ws, card_code) -> int | None:
    """หาแถวเริ่มของการ์ดใน sheet (จับคู่ด้วย card_code ที่ col 2)

    หมายเหตุ: ใช้ card_code แทน item_id เพราะถ้า user เปลี่ยน card_code
    ในแถวเดิม (item_id เดิม) ถือเป็น "การ์ดคนละใบ" → ต้องสร้างแถวใหม่
    ไม่ใช่เอาราคาใบใหม่ไปทับใบเก่า

    คืน row ของ PSA10 (แถวบนสุดของกลุ่ม) หรือ None
    """
    for row in range(2, ws.max_row + 1, ROWS_PER_CARD):
        if str(ws.cell(row, 2).value) == str(card_code):
            return row
    return None


def _add_card_rows(ws, item_id, card_code, apparel_id, name_en):
    """เพิ่ม 3 rows (PSA10, A, B) สำหรับการ์ดที่ยังไม่มีใน sheet

    คืน row เริ่ม (row ของ PSA10)
    """
    # หา row ว่างแรกที่มี 3 rows ติดกันว่างทั้งหมด
    start_row = 2
    for r in range(2, ws.max_row + 2):
        free = True
        for offset in range(ROWS_PER_CARD):
            cell_col1 = ws.cell(r + offset, 1).value
            cell_col5 = ws.cell(r + offset, 5).value
            if cell_col1 is not None or cell_col5 is not None:
                free = False
                break
        if free:
            start_row = r
            break

    # เขียน meta + condition
    for i, cond in enumerate(CONDITIONS):
        r = start_row + i
        if i == 0:
            # row PSA10 — ใส่ meta cols 1-4
            ws.cell(r, 1, value=item_id).font = META_FONT
            ws.cell(r, 2, value=card_code).font = META_FONT
            if apparel_id:
                c = ws.cell(r, 3, value=apparel_id)
                c.font = META_FONT
                c.hyperlink = f"https://snkrdunk.com/en/trading-cards/{apparel_id}"
                c.style = "Hyperlink"
            if name_en:
                ws.cell(r, 4, value=name_en).font = META_FONT
        # col 5: condition (ทุกแถว)
        cc = ws.cell(r, 5, value=cond)
        cc.fill = HEADER_FILL_COND
        cc.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cc.alignment = CENTER

    # merge cols A-D ข้าม 3 rows
    for col in (1, 2, 3, 4):
        ws.merge_cells(start_row=start_row, start_column=col,
                       end_row=start_row + ROWS_PER_CARD - 1,
                       end_column=col)
        ws.cell(start_row, col).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True)

    return start_row


def _write_prices_for_card(ws, start_row, prices_by_cond, usd_start, thb_start,
                           top_n,
                           rate_ref="Settings!$B$2",
                           sec_currency_symbol="฿",
                           sec_format='"฿"#,##0.00;[Red]"฿"#,##0.00;"-"'):
    """เขียนราคา 3 ตัว × N condition (PSA10/A/B) ลง 3 rows ของการ์ด

    Args:
        ws: worksheet
        start_row: row ของ PSA10
        prices_by_cond: {"PSA10": [val1, val2, val3] or [val] or {}, ...}
                        ค่าใน list = USD (int) หรือ None
        usd_start: col เริ่มของ USD block สำหรับวันนี้
        thb_start: col เริ่มของ TH/JPY block สำหรับวันนี้
        top_n: 3 สำหรับ Master, 1 สำหรับ MinPrice/JPY_Daily
        rate_ref: cell อ้างอิงอัตราแลกเปลี่ยน (default = Settings!$B$2 = USD_TO_THB)
                  สำหรับ JPY_Daily → ส่ง "Settings!$B$3" (USD_TO_JPY)
        sec_currency_symbol: สัญลักษณ์สกุลเงินรอง (฿ หรือ ¥)
        sec_format: number format ของ column รอง
    """
    for i, cond in enumerate(CONDITIONS):
        row = start_row + i
        # ดึงราคาของ condition นี้ (อาจเป็น list หรือ int เดี่ยว)
        raw = prices_by_cond.get(cond)
        if isinstance(raw, list):
            prices = raw + [None] * (top_n - len(raw))
        elif raw is not None:
            # int เดี่ยว (กรณี MinPrice/JPY_Daily)
            prices = [raw] + [None] * (top_n - 1)
        else:
            prices = [None] * top_n

        for slot in range(top_n):
            usd_col = usd_start + slot
            thb_col = thb_start + slot
            price = prices[slot] if slot < len(prices) else None

            if price is not None:
                # ใส่ค่า USD
                cu = ws.cell(row, usd_col, value=int(price))
                cu.number_format = '"$"#,##0.00;[Red]"$"#,##0.00;"-"'
                cu.font = META_FONT
                # ใส่สูตรสกุลรอง (THB หรือ JPY)
                usd_addr = f"{get_column_letter(usd_col)}{row}"
                ct = ws.cell(row, thb_col,
                             value=f"=IF(ISNUMBER({usd_addr}),{usd_addr}*{rate_ref},\"-\")")
                ct.number_format = sec_format
                ct.font = META_FONT
            else:
                # ไม่มีราคา → "-" ทั้ง USD และ THB
                cu = ws.cell(row, usd_col, value="-")
                cu.alignment = CENTER
                cu.font = META_FONT
                ct = ws.cell(row, thb_col, value="-")
                ct.alignment = CENTER
                ct.font = META_FONT


# =============================================================================
# TIMING + ANALYSIS HELPERS
# =============================================================================

def _fmt_duration(seconds: float) -> str:
    """แปลงวินาที → ข้อความอ่านง่าย เช่น '7.2 sec' หรือ '11 min 40 sec'"""
    seconds = float(seconds)
    if seconds < 60:
        return f"{seconds:.1f} sec"
    minutes = int(seconds // 60)
    secs = int(seconds % 60)
    if minutes < 60:
        return f"{minutes} min {secs} sec"
    hours = minutes // 60
    mins = minutes % 60
    return f"{hours} hr {mins} min {secs} sec"


def _write_analysis_sheet(wb, results, date_str):
    """สร้าง/รีเฟรช sheet "Analysis" — เปรียบเทียบราคาร้านล่าสุด vs avg last sold

    คอลัมน์:
      item_id | card_code | name_en | shop_price (USD) |
      avg_PSA10 | avg_A | avg_B |
      diff_PSA10 | diff_A | diff_B
    โดย:
      avg_X  = ค่าเฉลี่ยของ last sold สูงสุด 3 รายการของ condition X
      diff_X = avg_X − shop_price  (บวก = avg สูงกว่าร้าน, ลบ = ต่ำกว่า)

    Sheet นี้เป็น snapshot ล่าสุด — rebuild ใหม่ทุกครั้ง (ไม่สะสมรายวัน)
    """
    # ลบ sheet เดิมถ้ามี แล้วสร้างใหม่
    if "Analysis" in wb.sheetnames:
        del wb["Analysis"]
    ws = wb.create_sheet("Analysis")

    # header
    headers = [
        "item_id", "card_code", "name_en", "shop_price",
        "avg_PSA10", "avg_A", "avg_B",
        "diff_PSA10", "diff_A", "diff_B",
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(1, col, value=h)
        c.fill = HEADER_FILL_META
        c.font = HEADER_FONT
        c.alignment = CENTER
    ws.freeze_panes = "D2"
    widths = [8, 16, 36, 12, 12, 12, 12, 12, 12, 12]
    for i, w in enumerate(widths):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.row_dimensions[1].height = 22

    # หมายเหตุใต้ header (อธิบายเครื่องหมาย)
    note = ("avg_X = เฉลี่ย last sold ≤3 รายการของ condition X (USD)  |  "
            "diff_X = avg_X − shop_price (+ = ตลาดแพงกว่าร้าน, − = ถูกกว่า)")

    row = 2
    for r in results:
        # เฉลี่ย last sold แต่ละ condition (เอาเฉพาะค่าที่ไม่ None)
        avgs = {}
        for cond in CONDITIONS:
            prices = [p for p in r.last_sold_by_condition.get(cond, [])
                      if p is not None]
            avgs[cond] = (sum(prices) / len(prices)) if prices else None

        ws.cell(row, 1, value=r.item_id).font = META_FONT
        ws.cell(row, 2, value=r.card_code).font = META_FONT
        ws.cell(row, 3, value=r.name_en or "").font = META_FONT

        # shop_price (USD) จาก input
        shop = r.shop_price
        cs = ws.cell(row, 4, value=shop if shop is not None else "-")
        cs.number_format = '"$"#,##0.00;[Red]"$"#,##0.00;"-"'
        cs.font = META_FONT
        if shop is None:
            cs.alignment = CENTER

        # avg columns (5,6,7) + diff columns (8,9,10)
        for idx, cond in enumerate(CONDITIONS):
            avg_col = 5 + idx
            diff_col = 8 + idx
            avg_val = avgs[cond]

            # avg
            if avg_val is not None:
                ca = ws.cell(row, avg_col, value=round(avg_val, 2))
                ca.number_format = '"$"#,##0.00;[Red]"$"#,##0.00;"-"'
                ca.font = META_FONT
            else:
                ca = ws.cell(row, avg_col, value="-")
                ca.alignment = CENTER
                ca.font = META_FONT

            # diff = avg − shop  (ต้องมีทั้งคู่)
            if avg_val is not None and shop is not None:
                avg_addr = f"{get_column_letter(avg_col)}{row}"
                # สูตร: avg − shop_price (D{row})
                cd = ws.cell(row, diff_col,
                             value=f"={avg_addr}-$D{row}")
                # format: +/− พร้อมสี (เขียว=บวก, แดง=ลบ)
                cd.number_format = '"+$"#,##0.00;[Red]"-$"#,##0.00;"$0.00"'
                cd.font = META_FONT
            else:
                cd = ws.cell(row, diff_col, value="-")
                cd.alignment = CENTER
                cd.font = META_FONT

        row += 1

    # ใส่หมายเหตุท้ายตาราง
    note_cell = ws.cell(row + 1, 1, value=note)
    note_cell.font = Font(italic=True, color="666666", size=9)


# =============================================================================
# MAIN ENTRY
# =============================================================================

def write_results(xlsx_path, results: Iterable,
                  run_date: dt.date | None = None,
                  timing_info: dict | None = None):
    """เขียนผล scrape ของวันนึงลง Excel — สะสมเพิ่ม ไม่ทับของเก่า

    Args:
        timing_info: {"total_seconds", "avg_seconds", "count"} จาก scrape_all
    """
    xlsx_path = Path(xlsx_path)
    run_date = run_date or dt.date.today()
    date_str = run_date.isoformat()
    # datetime สำหรับ Log (มีเวลาด้วย)
    run_datetime_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    wb = _ensure_workbook(xlsx_path)
    ws_master = wb["Master"]
    ws_minprice = wb["MinPrice"]
    ws_jpy = wb["JPY_Daily"]
    ws_log = wb["Log"]

    # อัปเดต Settings: last_updated + เวลาประมวลผล
    if "Settings" in wb.sheetnames:
        ws_s = wb["Settings"]
        ws_s["B4"] = run_datetime_str
        if timing_info:
            avg_s = timing_info.get("avg_seconds", 0)
            total_s = timing_info.get("total_seconds", 0)
            ws_s["B5"] = _fmt_duration(avg_s)
            ws_s["B6"] = _fmt_duration(total_s)

    # เพิ่มคอลัมน์วันใหม่:
    #   Master   = USD + THB (rate B2)
    #   MinPrice = USD + THB (rate B2)
    #   JPY_Daily = USD + JPY (rate B3 = USD_TO_JPY)
    m_usd, m_thb = _ensure_date_columns(ws_master, date_str, TOP_N)
    p_usd, p_thb = _ensure_date_columns(ws_minprice, date_str, 1)
    j_usd, j_jpy = _ensure_date_columns(
        ws_jpy, date_str, 1,
        rate_ref="Settings!$B$3",
        sec_format='"¥"#,##0;[Red]"¥"#,##0;"-"')

    log_row = ws_log.max_row + 1

    for r in results:
        # ---- Master sheet (Last sold by condition, USD+THB) ----
        m_start = _find_card_start_row(ws_master, r.card_code)
        if m_start is None:
            m_start = _add_card_rows(ws_master, r.item_id, r.card_code,
                                     r.apparel_id, r.name_en)
        _write_prices_for_card(ws_master, m_start, r.last_sold_by_condition,
                               m_usd, m_thb, TOP_N)

        # ---- MinPrice sheet (min ask by condition, USD+THB) ----
        p_start = _find_card_start_row(ws_minprice, r.card_code)
        if p_start is None:
            p_start = _add_card_rows(ws_minprice, r.item_id, r.card_code,
                                     r.apparel_id, r.name_en)
        _write_prices_for_card(ws_minprice, p_start, r.min_prices_by_condition,
                               p_usd, p_thb, 1)

        # ---- JPY_Daily sheet (min ask by condition, USD+JPY) ----
        j_start = _find_card_start_row(ws_jpy, r.card_code)
        if j_start is None:
            j_start = _add_card_rows(ws_jpy, r.item_id, r.card_code,
                                     r.apparel_id, r.name_en)
        _write_prices_for_card(ws_jpy, j_start, r.min_prices_by_condition,
                               j_usd, j_jpy, 1,
                               rate_ref="Settings!$B$3",
                               sec_currency_symbol="¥",
                               sec_format='"¥"#,##0;[Red]"¥"#,##0;"-"')

        # ---- Log (เฉพาะที่ไม่ ok) — เก็บ datetime มีเวลา ----
        if r.status != "ok":
            ws_log.cell(log_row, 1, value=run_datetime_str).font = META_FONT
            ws_log.cell(log_row, 2, value=r.item_id).font = META_FONT
            ws_log.cell(log_row, 3, value=r.card_code).font = META_FONT
            ws_log.cell(log_row, 4, value=r.status).font = META_FONT
            ws_log.cell(log_row, 5, value=r.error_msg or "").font = META_FONT
            log_row += 1

    # ---- Analysis sheet (เปรียบเทียบราคาร้าน vs avg last sold) ----
    _write_analysis_sheet(wb, results, date_str)

    # Color scale บน Last1 USD ของวันใหม่ใน Master
    if ws_master.max_row > 1:
        letter = get_column_letter(m_usd)
        rng = f"{letter}2:{letter}{ws_master.max_row}"
        rule = ColorScaleRule(
            start_type="min", start_color="63BE7B",
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max", end_color="F8696B")
        ws_master.conditional_formatting.add(rng, rule)

    wb.save(xlsx_path)
