"""
run_report.py
=============
File điều phối chính (Pipeline Orchestrator) nối 4 file Python chạy tuần tự từ 1 lệnh duy nhất:
  Bước 1: Gọi measures_engine.main(args.data) -> Lọc sạch Raw Data CSV, xuất 2 file Clean & Rejected, đối chiếu 18 KPI.
  Bước 2: Gọi text_engine.main(args.data)     -> Kiểm tra tự động toàn bộ công thức & sinh nhận xét quản trị.
  Bước 3: Xuất file tổng hợp báo cáo Python_Report.xlsx (gồm đối chiếu, nhận xét, 10 Pivot & dự báo 12 tháng).
  Bước 4: Gọi app.py                          -> Tự động khởi động giao diện web Streamlit (mặc định mở web hoặc khi dùng --web).

Cách chạy:
  - Chạy trọn gói cả 4 file & tự mở web:  python run_report.py
  - Chỉ xuất báo cáo Excel (không mở web): python run_report.py --no-web
"""
import argparse
from pathlib import Path
import subprocess
import sys

import pandas as pd

import measures_engine
import text_engine
from measures_engine import (
    DEFAULT_DATA_DIR,
    SalesModel,
    build_all_pivots,
    forecast_next_12_months,
    load_tables,
    reconcile,
)


def main() -> None:
    parser = argparse.ArgumentParser(description="Chạy Pipeline Sales Analytics Nhóm 8 theo thứ tự")
    parser.add_argument("--data", default=DEFAULT_DATA_DIR, help="Thư mục chứa 7 file CSV thô")
    parser.add_argument("--out", default="Python_Report.xlsx", help="File Excel báo cáo tổng hợp")
    parser.add_argument("--web", action="store_true", default=True, help="Tự động mở giao diện web app.py ở bước cuối")
    parser.add_argument("--no-web", action="store_false", dest="web", help="Chỉ chạy ETL & xuất Excel, không mở web")
    args = parser.parse_args()

    print("=================================================================")
    print(" BƯỚC 1/4: CHẠY measures_engine.main() - LỌC RAW DATA & TÍNH KPI")
    print("=================================================================")
    measures_engine.main(args.data)

    print("\n=================================================================")
    print(" BƯỚC 2/4: CHẠY text_engine.main() - KIỂM THỬ & SINH NHẬN XÉT")
    print("=================================================================")
    rc = text_engine.main(args.data)
    if rc != 0:
        raise SystemExit("Dừng Pipeline do text_engine phát hiện sai lệch.")

    print("\n=================================================================")
    print(" BƯỚC 3/4: XUẤT BÁO CÁO EXCEL TỔNG HỢP (10 PIVOT + DỰ BÁO 1 NĂM)")
    print("=================================================================")
    clean_tables, _, _ = load_tables(args.data)
    model = SalesModel(clean_tables)
    rec_df = reconcile(model)
    insights_df = pd.DataFrame({"Nhận xét tự động": text_engine.generate_executive_insights(model)})
    fc_df, _ = forecast_next_12_months(model, "Doanh thu thuần")
    pivots = build_all_pivots(model)

    out_path = Path(args.out)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        rec_df.to_excel(writer, sheet_name="DoiChieu_18KPI", index=False)
        insights_df.to_excel(writer, sheet_name="NhanXet_TuDong", index=False)
        fc_df.to_excel(writer, sheet_name="DuBao_12Thang", index=False)
        for name, df in pivots.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    print(f"Đã xuất báo cáo tổng hợp tại: {out_path.resolve()}")

    if args.web:
        print("\n=================================================================")
        print(" BƯỚC 4/4: KHỞI ĐỘNG GIAO DIỆN WEB (app.py)")
        print("=================================================================")
        app_path = Path(__file__).resolve().parent / "app.py"
        subprocess.run([sys.executable, "-m", "streamlit", "run", str(app_path)], check=False)


if __name__ == "__main__":
    main()
