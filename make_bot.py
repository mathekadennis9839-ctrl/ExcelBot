BOT_CODE = '''import ctypes
import datetime
import math
import os
import random
import time
import pyautogui
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

pyautogui.FAILSAFE = True
FILE_PATH = "audit_log.xlsx"

HEADERS = [
    "Task ID",
    "Category",
    "Details",
    "Priority",
    "Audit Notes",
    "Status",
    "Updated At",
]

WIDTHS = {
    "A": 15,
    "B": 24,
    "C": 56,
    "D": 15,
    "E": 36,
    "F": 15,
    "G": 22,
}

ZONES = [
    "Zone A (Dry Goods)",
    "Zone B (Cold Chain)",
    "Zone C (Bulk Pallets)",
    "Zone D (Retail Stock)",
    "Zone E (Dispatch Bay)",
    "Zone F (Quarantine Hold)",
]

CATS = [
    "Inbound Check",
    "FIFO / FEFO Audit",
    "Cycle Count",
    "Waybill Match",
    "Reorder Review",
    "Damaged Hold",
]

TASKS = [
    "Verify supplier delivery note against physical pallet count and batch seals.",
    "Check shelf expiry dates, apply FEFO rotation, and flag items nearing limit.",
    "Conduct physical bin count and reconcile stock variance against ledger.",
    "Match outbound invoice line items against signed waybill and dispatch log.",
    "Review closing stock against min/max reorder points and prepare restock note.",
    "Segregate damaged or expired items into quarantine and log claim reference.",
]

PRIO_STYLES = {
    "High": (
        PatternFill("solid", fgColor="FDE8E8"),
        Font(name="Calibri", size=11, bold=True, color="9B1C1C"),
    ),
    "Medium": (
        PatternFill("solid", fgColor="FEF3C7"),
        Font(name="Calibri", size=11, bold=True, color="92400E"),
    ),
    "Low": (
        PatternFill("solid", fgColor="E0F2FE"),
        Font(name="Calibri", size=11, bold=True, color="075985"),
    ),
}


def is_excel_active():
    u32 = ctypes.windll.user32
    hwnd = u32.GetForegroundWindow()
    if not hwnd:
        return False
    n = u32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    u32.GetWindowTextW(hwnd, buf, n + 1)
    return "excel" in buf.value.lower()


def wait_excel():
    warned = False
    while not is_excel_active():
        if not warned:
            print("Waiting for Excel focus (other apps untouched)...")
            warned = True
        time.sleep(2.0)
    if warned:
        print("Excel active. Continuing...")
        time.sleep(0.8)


def slow_type(txt):
    wait_excel()
    pyautogui.write(str(txt), interval=random.uniform(0.24, 0.42))
    time.sleep(random.uniform(0.9, 1.6))


def key_press(k, d=0.8):
    wait_excel()
    pyautogui.press(k)
    time.sleep(d)


def hot_keys(*ks, d=0.8):
    wait_excel()
    pyautogui.hotkey(*ks)
    time.sleep(d)


def row_height(vals):
    mx = 1
    for idx, v in enumerate(vals):
        col = list(WIDTHS.keys())[idx]
        w = max(10, WIDTHS[col] - 3)
        mx = max(mx, math.ceil(len(str(v)) / w))
    return max(34.0, mx * 22.0 + 12.0)


def fmt_header(ws):
    fill = PatternFill("solid", fgColor="1E3A8A")
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bdr = Border(*(Side(style="thin", color="CBD5E1") for _ in range(4)))
    ws.row_dimensions[1].height = 30
    for c_i, h in enumerate(HEADERS, 1):
        c = ws.cell(row=1, column=c_i, value=h)
        c.fill, c.font, c.border = fill, font, bdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col_l, w in WIDTHS.items():
        ws.column_dimensions[col_l].width = w


def fmt_row(ws, r, vals):
    bg = "F8FAFC" if r % 2 == 1 else "FFFFFF"
    fill = PatternFill("solid", fgColor=bg)
    bdr = Border(*(Side(style="thin", color="CBD5E1") for _ in range(4)))
    ws.row_dimensions[r].height = row_height(vals)
    for c_i, v in enumerate(vals, 1):
        c = ws.cell(row=r, column=c_i, value=v)
        c.fill, c.border = fill, bdr
        if c_i == 1:
            c.font = Font(name="Calibri", size=11, bold=True, color="0F172A")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c_i == 2:
            c.font = Font(name="Calibri", size=11, bold=True, color="1E40AF")
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif c_i == 3:
            c.font = Font(name="Calibri", size=11, color="111827")
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif c_i == 4:
            pf, pfn = PRIO_STYLES.get(
                str(v), (fill, Font(name="Calibri", size=11, bold=True, color="1F2937"))
            )
            c.fill, c.font = pf, pfn
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c_i == 5:
            c.font = Font(name="Calibri", size=10, italic=True, color="334155")
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif c_i == 6:
            c.fill = PatternFill("solid", fgColor="DCFCE7")
            c.font = Font(name="Calibri", size=11, bold=True, color="166534")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            c.font = Font(name="Calibri", size=10, italic=True, color="475569")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def fmt_footer(ws, r):
    fill = PatternFill("solid", fgColor="E2E8F0")
    font = Font(name="Calibri", size=10, italic=True, bold=True, color="1E3A8A")
    bdr = Border(*(Side(style="thin", color="CBD5E1") for _ in range(4)))
    ws.row_dimensions[r].height = 24
    for c_i in range(1, len(HEADERS) + 1):
        txt = "Source: Warehouse Audit Log" if c_i == 1 else ""
        c = ws.cell(row=r, column=c_i, value=txt)
        c.fill, c.font, c.border = fill, font, bdr
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)


def fmt_table(ws, last_r):
    ws.tables.clear()
    t = Table(displayName="AuditLogTable", ref=f"A1:G{max(2, last_r)}")
    t.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(t)


def build_initial_workbook(total_rows=1800):
    wb = Workbook()
    ws = wb.active
    ws.title = "Audit Log"
    ws.views.sheetView[0].showGridLines = True
    fmt_header(ws)
    prios = ["Low", "Medium", "High"]
    for i in range(1, total_rows + 1):
        r = i + 1
        idx = (i - 1) % len(CATS)
        z = ZONES[(i + (i % 2)) % len(ZONES)]
        vals = [
            f"TSK-{i:04d}",
            CATS[idx],
            f"{z}: {TASKS[idx]}",
            prios[(i + (i % 3)) % 3],
            f"Verified {25 + ((i * 17) % 215)} units; zero variance.",
            "Done",
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        ]
        fmt_row(ws, r, vals)
    fmt_table(ws, total_rows + 1)
    fmt_footer(ws, total_rows + 2)
    wb.save(FILE_PATH)


def main(total_rows=1800, max_hours=18.0):
    build_initial_workbook(total_rows)
    print("Freshly built", FILE_PATH, "with width 56 on Col C and tall rows. Opening Excel...")
    time.sleep(3)
    os.startfile(os.path.abspath(FILE_PATH))
    time.sleep(5)

    key_press("escape", 0.4)
    hot_keys("ctrl", "home", d=0.8)
    key_press("down", 0.8)

    t_end = time.monotonic() + max_hours * 3600
    prios = ["Low", "Medium", "High"]
    for i in range(1, total_rows + 1):
        if time.monotonic() >= t_end:
            break
        r = i + 1
        idx = (i - 1) % len(CATS)
        z = ZONES[(i + random.randint(0, 1)) % len(ZONES)]
        vals = [
            f"TSK-{i:04d}",
            CATS[idx],
            f"{z}: {TASKS[idx]}",
            prios[(i + random.randint(0, 2)) % 3],
            f"Verified {random.randint(25, 240)} units; zero variance.",
            "Done",
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        ]

        for c_i, v in enumerate(vals):
            slow_type(v)
            if c_i < len(vals) - 1:
                key_press("tab", 1.0)
        key_press("enter", 0.6)
        key_press("home", 0.4)
        for _ in range(6):
            hot_keys("shift", "right", d=0.15)
        hot_keys("alt", "h", d=0.4)
        key_press("w", 0.8)
        key_press("home", 0.4)
        key_press("down", 0.8)
        if i % 5 == 0:
            hot_keys("ctrl", "s", d=1.0)
        print(f"[{i}/{total_rows}] Row {r} completed in Excel.")
        time.sleep(random.uniform(18.0, 28.0))


if __name__ == "__main__":
    main()
'''

with open("excel_bot.py", "w", encoding="utf-8") as f:
    f.write(BOT_CODE.lstrip())

print("Successfully wrote clean excel_bot.py!")