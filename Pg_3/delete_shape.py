import json
import win32com.client as win32


def delete_shapes(config="config.json"):
    print("\n========== DELETING SHAPES ==========")

    with open(config, "r") as f:
        cfg = json.load(f)

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(cfg["workbook_path"])

        # Loop through only pages that contain delete_shapes
        for page_name, page_config in cfg.items():

            if page_name == "workbook_path":
                continue

            if "delete_shapes" not in page_config:
                continue  # skip Pg 2 (because it has no delete_shapes)

            print(f"\n--- Processing sheet for deletion: {page_name} ---")
            ws = wb.Worksheets(page_name)

            delete_list = page_config["delete_shapes"]

            # Loop through all shapes on sheet
            for shp in ws.Shapes:
                shp_name = shp.Name.lower()

                # Using partial match
                for keyword in delete_list:
                    if keyword.lower() in shp_name:
                        print(f"[DELETE] '{shp.Name}' matched '{keyword}' → Deleted")
                        shp.Delete()
                        break  # move to next shape

        wb.Save()
        wb.Close()

        print("\n========== DONE ==========")

    finally:
        excel.Quit()


if __name__ == "__main__":
    delete_shapes()