import json
import win32com.client as win32

def clean(text):
    return (
        text.lower()
        .replace("(", "")
        .replace(")", "")
        .replace("%", "")
        .replace("\u00A0", " ")   # non-breaking space
        .strip()
    )

def row_matches_all_headers(row_values, headers):
    cleaned_row = [clean(v) for v in row_values]
    for h in headers:
        h_clean = clean(h)
        if not any(h_clean in cell for cell in cleaned_row):
            return False
    return True


def delete_tables_by_headers(config="config.json"):
    print("\n========== AUTO DELETE TABLES BY HEADERS ==========")

    with open(config, "r") as f:
        cfg = json.load(f)

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(cfg["workbook_path"])

        for sheet_name, sheet_conf in cfg.items():

            # Skip non-sheet entries
            if sheet_name in ["workbook_path", "pdf_sheets"]:
                continue

            if not isinstance(sheet_conf, dict):
                continue

            FD_headers = sheet_conf.get("auto_delete_headers", [])
            if not FD_headers:
                continue

            ws = wb.Worksheets(sheet_name)
            used = ws.UsedRange
            rows = used.Rows.Count
            cols = used.Columns.Count

            # do the rest of deletion logic here...

        wb.Save()
        wb.Close()

    finally:
        excel.Quit()

if __name__ == "__main__":
    delete_tables_by_headers()
