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

def find_header_row(ws, headers):
    used = ws.UsedRange
    rows = used.Rows.Count
    cols = used.Columns.Count

    cleaned_headers = [clean(h) for h in headers]

    for r in range(1, rows + 1):
        row_vals = [clean(ws.Cells(r, c).Text) for c in range(1, cols + 1)]
        if all(clean(h) in row_vals for h in cleaned_headers):
            return r

    return None


def build_header_map(ws, header_row, headers):
    used = ws.UsedRange
    cols = used.Columns.Count

    header_map = {}
    row_vals = [clean(ws.Cells(header_row, c).Text) for c in range(1, cols + 1)]

    for h in headers:
        h_clean = clean(h)
        for c in range(cols):
            if h_clean in row_vals[c]:
                header_map[h] = c + 1
                break

    return header_map


def extract_rating_rows(ws, header_row, headers, header_map):
    data = []
    company_col = header_map["COMPANY NAME"]

    r = header_row + 1
    while clean(ws.Cells(r, company_col).Text) != "":
        row_data = {}
        for h in headers:
            row_data[h] = ws.Cells(r, header_map[h]).Text
        data.append(row_data)
        r += 1

    return data


def copy_row_format(src_ws, src_row, dest_ws, dest_row, cols):
    src_rng = src_ws.Range(src_ws.Cells(src_row, 1), src_ws.Cells(src_row, cols))
    dest_rng = dest_ws.Range(dest_ws.Cells(dest_row, 1), dest_ws.Cells(dest_row, cols))

    src_rng.Copy()
    dest_rng.PasteSpecial(Paste=-4122)


def copy_data_row_format(src_ws, src_header_row, dest_ws, dest_row, cols):
    template_row = src_header_row + 1
    src_rng = src_ws.Range(src_ws.Cells(template_row, 1), src_ws.Cells(template_row, cols))
    dest_rng = dest_ws.Range(dest_ws.Cells(dest_row, 1), dest_ws.Cells(dest_row, cols))

    src_rng.Copy()
    dest_rng.PasteSpecial(Paste=-4122)


def paste_rating_rows(ws_out, ws_in, out_hdr, in_hdr, headers, data, header_map_dest):
    cols_in = ws_in.UsedRange.Columns.Count
    cols_out = ws_out.UsedRange.Columns.Count
    cols = min(cols_in, cols_out)

    # HEADER formatting
    copy_row_format(ws_in, in_hdr, ws_out, out_hdr, cols)

    # Clear older rows
    ws_out.Range(ws_out.Cells(out_hdr + 1, 1), ws_out.Cells(out_hdr + 2000, cols)).Clear()

    # Paste data
    r_dest = out_hdr + 1
    for row in data:
        copy_data_row_format(ws_in, in_hdr, ws_out, r_dest, cols)

        for h in headers:
            ws_out.Cells(r_dest, header_map_dest[h]).Value = row[h]

        r_dest += 1


def rating_copy(config="config.json"):
    print("\n========== COPYING RATING TABLE WITH FORMATTING ==========")

    with open(config, "r") as f:
        cfg = json.load(f)

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False

    try:
        in_file = cfg["Pg 3"]["input_path"]
        headers = cfg["Pg 3"]["Ratings"]

        # LOAD INPUT FILE
        wb_in = excel.Workbooks.Open(in_file)
        ws_in = wb_in.Worksheets("Pg 3")

        in_hdr = find_header_row(ws_in, headers)
        print(f"[FOUND INPUT HEADER] Row {in_hdr}")

        in_header_map = build_header_map(ws_in, in_hdr, headers)
        rating_data = extract_rating_rows(ws_in, in_hdr, headers, in_header_map)

        # LOAD OUTPUT FILE
        wb_out = excel.Workbooks.Open(cfg["workbook_path"])
        ws_out = wb_out.Worksheets("Pg 3")

        out_hdr = find_header_row(ws_out, headers)
        print(f"[FOUND OUTPUT HEADER] Row {out_hdr}")

        out_header_map = build_header_map(ws_out, out_hdr, headers)

        # COPY FORMATTING + WRITE DATA
        paste_rating_rows(ws_out, ws_in, out_hdr, in_hdr, headers, rating_data, out_header_map)

        # NOW we can safely close input
        wb_in.Close(False)

        wb_out.Save()
        wb_out.Close()

        print("\n========== DONE — RATING TABLE COPIED WITH FORMATTING ==========")

    finally:
        excel.Quit()


if __name__ == "__main__":
    rating_copy()

