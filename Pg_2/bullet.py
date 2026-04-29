import os
import json
import re
import win32com.client as win32


# -----------------------------------------
# Read text safely from Excel shape
# -----------------------------------------
def read_text(shape):
    try:
        return shape.TextFrame2.TextRange.Text.strip()
    except:
        try:
            return shape.TextFrame.Characters().Text.strip()
        except:
            return ""


# -----------------------------------------
# Apply bullets
# -----------------------------------------
def apply_bullets(shape):
    text = read_text(shape)
    if not text:
        return

    try:
        shape.TextFrame2.TextRange.Text = text
        pf = shape.TextFrame2.TextRange.ParagraphFormat
        pf.Bullet.Visible = True
        pf.Bullet.Character = 8226
    except:
        shape.TextFrame.Characters().Text = text
        shape.TextFrame.Characters().ParagraphFormat.Bullet.Visible = True


# -----------------------------------------
# Find lines containing word_found entries
# -----------------------------------------
def find_matching_lines(text, words):
    if not text or not words:
        return []

    lines = text.splitlines()
    hits = []

    for line in lines:
        for w in words:
            if w.lower() in line.lower():
                hits.append(line.strip())
                break

    return hits


# ---------------------------------------------------------
# Extract Security, BPS, Closing Yield
# ---------------------------------------------------------
def extract_debt_values(line):
    result = {
        "Security": None,
        "Change_in_BPS": None,
        "Closing_Yield": None
    }

    # 1. Extract Security inside parentheses (... GS 2035)
    m1 = re.search(r"\((.*?)\)", line)
    if m1:
        result["Security"] = m1.group(1).strip()

    # 2. Extract BPS (e.g., "fell by 1 bps")
    m2 = re.search(r"(\d+)\s*bps", line, re.IGNORECASE)
    if m2:
        result["Change_in_BPS"] = m2.group(1).strip()

    # 3. Extract Closing Yield (the value AFTER the phrase "close at")
    m3 = re.search(r"close at\s+(\d+\.\d+%)", line, re.IGNORECASE)
    if m3:
        result["Closing_Yield"] = m3.group(1).strip()

    return result

# ---------------------------------------------------------
# Robust Excel open (handles filenames with dates & spaces)
# ---------------------------------------------------------
def open_workbook_robust(excel, workbook_path):

    safe_path = os.path.normpath(workbook_path)

    # ATTEMPT 1: Normal open
    try:
        return excel.Workbooks.Open(Filename=safe_path, ReadOnly=False)
    except:
        pass

    print("[WARN] Normal open failed. Trying quoted path...")

    # ATTEMPT 2: Quoted path open
    try:
        quoted = f'"{safe_path}"'
        return excel.Workbooks.Open(quoted)
    except:
        pass

    print("[WARN] Quoted open failed. Trying ProtectedView...")

    # ATTEMPT 3: Protected View fallback
    try:
        pv = excel.ProtectedViewWindows.Open(safe_path)
        wb = pv.Workbook
        wb.Unprotect()
        return wb
    except:
        pass

    # If all methods failed → totally unable to open
    raise RuntimeError(f"[ERROR] Excel failed to open workbook: {safe_path}")


# ---------------------------------------------------------
# MAIN FUNCTION (RETURNS CLEAN SECURITY, YIELD, BPS)
# ---------------------------------------------------------
def run_bullet(config="config.json"):
    print("\n========== APPLYING BULLETS ==========")

    with open(config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    workbook_path = cfg.get("workbook_path")

    if not workbook_path or not isinstance(workbook_path, str):
        raise ValueError("Invalid 'workbook_path' in config.json")

    workbook_path = os.path.abspath(workbook_path)

    if not os.path.exists(workbook_path):
        raise FileNotFoundError(f"Workbook does not exist: {workbook_path}")

    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False

    # Values you will return
    textbox_security = None
    textbox_yield = None
    textbox_bps = None

    try:
        wb = open_workbook_robust(excel, workbook_path)

        for page_name, page_config in cfg.items():

            if page_name in ["workbook_path", "pdf_sheets"]:
                continue

            if not isinstance(page_config, dict):
                continue

            try:
                ws = wb.Worksheets(page_name)
            except:
                print(f"[WARN] Sheet not found: {page_name}")
                continue

            textboxes = page_config.get("textboxes", {})
            word_found_list = textboxes.get("word_found", [])

            for shape_name, shape_cfg in textboxes.items():

                if shape_name == "word_found":
                    continue

                try:
                    shape = ws.Shapes(shape_name)
                except:
                    print(f"[WARN] Shape not found: {shape_name}")
                    continue

                text = read_text(shape)
                matched_lines = find_matching_lines(text, word_found_list)

                for line in matched_lines:
                    debt_values = extract_debt_values(line)

                    print(f"\n[FOUND] {page_name} → '{shape_name}'")
                    print(f"   Line: {line}")
                    print(f"   Security = {debt_values['Security']}")
                    print(f"   Change in BPS = {debt_values['Change_in_BPS']}")
                    print(f"   Closing Yield = {debt_values['Closing_Yield']}")

                    # STORE VALUES TO RETURN
                    if debt_values["Security"]:
                        textbox_security = debt_values["Security"].replace("%", "").strip()

                    textbox_yield = debt_values["Closing_Yield"]
                    textbox_bps = debt_values["Change_in_BPS"]

                apply_bullets(shape)
                print(f"[OK] Bullets applied → {page_name} : {shape_name}")

        wb.Save()
        wb.Close(SaveChanges=True)

    finally:
        excel.Quit()

    print("\n========== BULLET EXTRACTION COMPLETE ==========")
    print(f"Returning → Security: {textbox_security}, Yield: {textbox_yield}, BPS: {textbox_bps}")

    return textbox_security, textbox_yield, textbox_bps


if __name__ == "__main__":
    run_bullet()