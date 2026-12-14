"""
text_engine.py
==============
Mô-đun phân tích tự động bằng ngôn ngữ tự nhiên (NLG) & kiểm thử logic 18 measure.
"""
from __future__ import annotations

from pathlib import Path
import sys

from measures_engine import (
    DEFAULT_DATA_DIR,
    MEASURES,
    SalesModel,
    Scenario,
    compare_what_if,
    forecast_next_12_months,
    load_tables,
    pivot,
    reconcile,
    validate_tables,
)


def generate_executive_insights(model: SalesModel) -> list[str]:
    """Sinh các gạch đầu dòng nhận xét kinh doanh tự động từ mô hình dữ liệu."""
    kpi = pivot(model, [], [
        "Doanh thu thuần", "Lợi nhuận gộp", "Biên lợi nhuận",
        "Số đơn", "Giá trị đơn trung bình", "Tỷ lệ giảm giá thực", "Tỷ lệ trả hàng"
    ]).iloc[0]

    promo_df = pivot(model, ["loai_khuyen_mai"], ["Lợi nhuận gộp"]).sort_values("Lợi nhuận gộp")
    worst_promo = promo_df.iloc[0]

    ret_df = pivot(model, ["ly_do_tra"], ["Tiền hoàn trả"]).sort_values("Tiền hoàn trả", ascending=False)
    top_reason = ret_df.iloc[0]

    insights = [
        f"1. Quy mô & Hiệu quả chung: Đạt {kpi['Doanh thu thuần']:,.0f} doanh thu thuần từ {kpi['Số đơn']:,.0f} đơn hàng hợp lệ "
        f"(AOV = {kpi['Giá trị đơn trung bình']:,.0f}); lợi nhuận gộp đạt {kpi['Lợi nhuận gộp']:,.0f} (biên lãi {kpi['Biên lợi nhuận']*100:.2f}%).",
        f"2. Điểm nghẽn khuyến mãi: Tỷ lệ giảm giá thực tế lên tới {kpi['Tỷ lệ giảm giá thực']*100:.2f}%. "
        f"Nhóm '{worst_promo['loai_khuyen_mai']}' đang ghi nhận lợi nhuận gộp thấp nhất ({worst_promo['Lợi nhuận gộp']:,.0f}).",
        f"3. Điểm nghẽn hoàn trả: Tỷ lệ trả hàng ở mức {kpi['Tỷ lệ trả hàng']*100:.2f}%, "
        f"trong đó lý do '{top_reason['ly_do_tra']}' gây thiệt hại hoàn tiền lớn nhất ({top_reason['Tiền hoàn trả']:,.0f}).",
    ]
    return insights


def main(data_dir: str | Path = DEFAULT_DATA_DIR) -> int:
    """Chạy kiểm thử logic + sinh nhận xét tự động khi gọi độc lập hoặc từ run_report.py."""
    print("=== [text_engine.py] KIỂM TRA LOGIC & SINH NHẬN XÉT QUẢN TRỊ ===")
    clean_tables, _, _ = load_tables(data_dir)
    errors = [i for i in validate_tables(clean_tables) if i.level == "LỖI"]
    if errors:
        for e in errors:
            print("  ", e)
        return 1

    assert len(MEASURES) >= 18, "Phải có đủ 18 measure trở lên"
    model = SalesModel(clean_tables)
    rec = reconcile(model)
    unmatched = rec[rec["Khớp"] != "✔"]
    if not unmatched.empty:
        print("Cảnh báo lệch số liệu:", unmatched)
        return 1

    wf = compare_what_if(model, Scenario(price_pct=5.0), measures=["Doanh thu thuần"])
    assert len(wf) == 1
    fc_df, _ = forecast_next_12_months(model, "Doanh thu thuần")
    assert len(fc_df) == 12

    for line in generate_executive_insights(model):
        print(" ", line)
    print("-> text_engine.py kiểm tra ĐẠT 100%.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
