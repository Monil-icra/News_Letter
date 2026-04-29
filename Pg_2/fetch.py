import json
import re
import win32com.client as win32       

def write_text(shape, txt):
    try:
        shape.TextFrame2.TextRange.Text = txt
    except:
        shape.TextFrame.Characters().Text = txt


def replace_number(text, keyword, new_value):
    pattern = rf"({keyword}[^0-9]*)[0-9,]+\.?[0-9]*"
    repl = rf"\1{float(new_value):,.2f}"
    return re.sub(pattern, repl, text, flags=re.I)


def run_fetch(config="config.json"):
    print("\n========== FETCH & UPDATE ==========")

    with open(config, "r") as f:
        cfg = json.load(f)

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(cfg["workbook_path"])

        # Loop through pages like Pg 2, Pg 3
        for page_name, page_config in cfg.items():

            if page_name == "workbook_path":
                continue  # skip global key

            print(f"\n--- Processing sheet: {page_name} ---")
            ws = wb.Worksheets(page_name)

            textboxes = page_config.get("textboxes", {})
            offline_values = page_config.get("offline_values", {})

            # Load offline numeric values for that page
            offline_data = {k.replace("_cell", ""): ws.Range[v].Value
                            for k, v in offline_values.items()}

            for shape_name, settings in textboxes.items():
                try:
                    shape = ws.Shapes(shape_name)
                except:
                    print(f"[ERROR] Shape not found: {shape_name}")
                    continue

                text = read_text(shape)
                updated = text

                for keyword in settings.get("keywords", []):
                    if keyword in offline_data:
                        updated = replace_number(updated, keyword, offline_data[keyword])
                        print(f"[UPDATE] {keyword} updated in {shape_name}")

                write_text(shape, updated)

                print("\n[TEXT BEFORE]")
                print(text)
                print("[TEXT AFTER]")
                print(updated)

        wb.Save()
        wb.Close()

    finally:
        excel.Quit()


if __name__ == "__main__":
    run_fetch()
