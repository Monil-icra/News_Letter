import win32com.client as win32
import pythoncom
import os
import json
import re


def normalize(s):
    if not s:
        return ""
    s = s.lower()
    s = s.replace(" ", "")
    s = s.replace("\n", "")
    s = s.replace("\r", "")
    s = s.replace("-", "")
    s = s.replace("–", "")
    s = s.replace("—", "")
    return s


def run_table_process(textbox_security, textbox_yield, textbox_bps, config="config.json"):
    print("\n========== RUNNING TABLE PROCESSING ==========")

    # Load config
    with open(config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    pg2 = cfg["Pg 2"]
    table_title = pg2["Table_name"]
    volume_header = pg2["Table_headers"]["voloum"]
    security_header = pg2["Table_headers"]["Security"]
    closing_yield_header = pg2["Table_headers"]["closing_yield"]
    bps_header = pg2["Table_headers"]["change_in_bps"]

    workbook_path = os.path.abspath(cfg["workbook_path"])

    # Excel startup
    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = excel.Workbooks.Open(workbook_path)
    ws = wb.Worksheets("Pg 2")

    # STEP 1 — Find table title
    normalized_title = normalize(table_title)
    table_start_row = None

    for row in range(1, 500):
        for col in range(1, 50):
            v = ws.Cells(row, col).Value
            if v and normalize(str(v)) == normalized_title:
                table_start_row = row
                break
        if table_start_row:
            break

    print(f"[OK] Table title detected at row {table_start_row}")

    # STEP 2 — Detect header row
    header_row = table_start_row + 1
    col_map = {}

    for col in range(1, 50):
        v = ws.Cells(header_row, col).Value
        if not v:
            continue

        raw = str(v).replace("\n", "").replace("\r", "").strip().lower()

        if raw == security_header.lower():
            col_map["security"] = col
        elif raw.replace(" ", "") == normalize(volume_header):
            col_map["volume"] = col
        elif raw.replace(" ", "") == normalize(closing_yield_header):
            col_map["yield"] = col
        elif raw.replace(" ", "") == normalize(bps_header):
            col_map["bps"] = col

    print("[OK] Header columns:", col_map)

    # STEP 3 — Read first data row
    first_row = header_row + 1

    table_security = str(ws.Cells(first_row, col_map["security"]).Value).strip()
    table_yield = str(ws.Cells(first_row, col_map["yield"]).Value).strip()
    table_bps = str(ws.Cells(first_row, col_map["bps"]).Value).strip()

    print("[INFO] Table first row:", table_security, table_yield, table_bps)

    # STEP 4 — Normalize textbox values
    txt_sec = textbox_security.replace("%", "").strip()
    txt_yld = textbox_yield.replace("%", "").strip()
    txt_bps = textbox_bps.strip()

    # Normalize table security: remove leading zeros
    table_sec_clean = re.sub(r"^0+(?=\d)", "", table_security)

    # STEP 5 — Compare and FIX mismatches

    # SECURITY
    if normalize(txt_sec) != normalize(table_sec_clean):
        print("[ERROR] Security mismatch → fixing table")
        ws.Cells(first_row, col_map["security"]).Value = txt_sec

    # YIELD
    if normalize(txt_yld) != normalize(table_yield):
        print("[ERROR] Yield mismatch → fixing table")
        ws.Cells(first_row, col_map["yield"]).Value = txt_yld

    # BPS
    if normalize(txt_bps) != normalize(table_bps):
        print("[ERROR] BPS mismatch → fixing table")
        ws.Cells(first_row, col_map["bps"]).Value = txt_bps

    # STEP 6 — Volume × 10
    for r in range(first_row, first_row + 20):
        val = ws.Cells(r, col_map["volume"]).Value
        if val is None:
            break
        try:
            ws.Cells(r, col_map["volume"]).Value = float(val) * 10
        except:
            pass

    wb.Save()
    wb.Close()
    excel.Quit()

    print("========== TABLE PROCESS COMPLETED ==========")
