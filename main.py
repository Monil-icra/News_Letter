from Pg_2.fetch import run_fetch
from Pg_2.bullet import run_bullet
from Pg_2.table_process import run_table_process
from Pg_3.delete_shape import delete_shapes
import Pg_3.delete_table_by_multiple_header as delete_table_by_multiple_header
from Pg_3.rating_copy import rating_copy
from excel_to_pdf import export_excel_to_pdf

if __name__ == "__main__":
    
    # 1. Bullet processing → extracts Security, Yield, BPS
    """print("\n========== RUNNING BULLET (Apply Bullets + Extract Values) ==========")
    textbox_security, textbox_yield, textbox_bps = run_bullet()"""

    # 2. Table verification + correction
    """print("\n========== RUNNING TABLE PROCESS (Verification + Fix) ==========")
    run_table_process(textbox_security, textbox_yield, textbox_bps)"""

    # 3. PAGE 3 steps (optional / uncomment if needed)
    # print("\n================= Deleting Shapes in Page 3 ===========")
    # delete_shapes()
    # print("\n================= Deleting Table FD in Page 3 ===========")
    # delete_table_by_multiple_header.delete_tables_by_headers()
    # print("\n================= Copying values From Ratings Shapes in Page 3 ===========")
    rating_copy()

    # 4. Convert to PDF (optional)
    # print("\n================= Converting into PDF===========")
    # export_excel_to_pdf()
