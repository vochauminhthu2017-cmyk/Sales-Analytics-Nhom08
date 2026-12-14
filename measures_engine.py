"""
measures_engine.py
==================
Engine xử lý dữ liệu, phân quyền RBAC 4 cấp (AAA) và phân tích bán hàng từ Raw Data CSV.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import hashlib
from pathlib import Path
from typing import Callable, Iterable

import numpy as np
import pandas as pd

DEFAULT_DATA_DIR = "."
CACHE_NAME = ".raw_sales_cache.pkl"
CLEAN_EXPORT_NAME = "Clean_Sales_Data.xlsx"
REJECTED_EXPORT_NAME = "Rejected_Sales_Data.xlsx"

RAW_FILES = {
    "orders": "orders.csv",
    "order_items": "order_items.csv",
    "products": "products.csv",
    "customers": "customers.csv",
    "geography": "geography.csv",
    "promotions": "promotions.csv",
    "returns": "returns.csv",
}

TABLES = [
    "Orders_Clean", "OrderItems_Clean", "Products_Clean", "Customers_Clean",
    "Geography_Clean", "Promotions_Clean", "Returns_Clean", "DimDate",
]

PRIMARY_KEYS = {
    "Orders_Clean": "order_id",
    "Products_Clean": "product_id",
    "Customers_Clean": "customer_id",
    "Geography_Clean": "zip",
    "Promotions_Clean": "promo_id",
    "DimDate": "Date",
}

RELATIONSHIPS = [
    ("OrderItems_Clean", "order_id",    "Orders_Clean"),
    ("OrderItems_Clean", "product_id",  "Products_Clean"),
    ("OrderItems_Clean", "promo_id",    "Promotions_Clean"),
    ("Returns_Clean",    "order_id",    "Orders_Clean"),
    ("Returns_Clean",    "product_id",  "Products_Clean"),
    ("Orders_Clean",     "customer_id", "Customers_Clean"),
    ("Orders_Clean",     "zip",         "Geography_Clean"),
    ("Orders_Clean",     "order_date",  "DimDate"),
]

BASELINE_PP = {
    "Doanh thu gộp": 7_300_458_925,
    "Chiết khấu": 344_837_060,
    "Doanh thu thuần": 6_955_621_865,
    "Doanh thu niêm yết": 7_895_988_112,
    "Tỷ lệ chiết khấu": 0.0472,
    "Giảm giá thực": 940_366_247,
    "Tỷ lệ giảm giá thực": 0.1191,
    "Số đơn": 261_839,
    "Số lượng bán": 1_268_959,
    "Giá trị đơn trung bình": 26_564,
    "Giá bán thực tế TB (ASP)": 5_481,
    "Lợi nhuận TB mỗi đơn": 2_356,
    "Giá vốn": 6_338_825_532,
    "Lợi nhuận gộp": 616_796_333,
    "Biên lợi nhuận": 0.0887,
    "Số lượng trả": 47_592,
    "Tiền hoàn trả": 249_843_172,
    "Tỷ lệ trả hàng": 0.0375,
}


# ----------------------------------------------------------------------------
# MÔ HÌNH AAA & PHÂN QUYỀN 4 CẤP (STAFF > LEADER > DIRECTOR > SYSADMIN)
# ----------------------------------------------------------------------------
ROLE_HIERARCHY = {
    "staff": 1,
    "leader": 2,
    "director": 3,
    "sysAdmin": 4,
}

ROLE_DISPLAY = {
    "staff": "Staff (Nhân viên kinh doanh)",
    "leader": "Leader / Manager (Quản lý nhóm)",
    "director": "Director (Giám đốc điều hành)",
    "sysAdmin": "SysAdmin (Quản trị hệ thống)",
}


def _hash_pw(pw: str) -> str:
    return hashlib.sha256(pw.encode("utf-8")).hexdigest()


def get_default_users() -> dict[str, dict]:
    """Danh sách tài khoản mẫu cho 4 cấp bậc theo khung bảo mật AAA."""
    return {
        "staff01": {
            "password_hash": _hash_pw("123456"),
            "full_name": "Nguyễn Văn An",
            "role": "staff",
            "team": "Team Miền Trung (Central)",
            "assigned_regions": ["Central"],
            "monthly_target": 35_000_000.0,
            "commission_rate": 0.02,
            "active": True,
        },
        "staff02": {
            "password_hash": _hash_pw("123456"),
            "full_name": "Trần Thị Bình",
            "role": "staff",
            "team": "Team Miền Đông (East)",
            "assigned_regions": ["East"],
            "monthly_target": 45_000_000.0,
            "commission_rate": 0.02,
            "active": True,
        },
        "staff03": {
            "password_hash": _hash_pw("123456"),
            "full_name": "Lê Hoàng Cường",
            "role": "staff",
            "team": "Team Miền Tây (West)",
            "assigned_regions": ["West"],
            "monthly_target": 40_000_000.0,
            "commission_rate": 0.02,
            "active": True,
        },
        "leader01": {
            "password_hash": _hash_pw("123456"),
            "full_name": "Phạm Minh Đức (Trưởng nhóm)",
            "role": "leader",
            "team": "Khối Kinh Doanh Khu Vực",
            "assigned_regions": ["Central", "East"],
            "monthly_target": 120_000_000.0,
            "commission_rate": 0.01,
            "active": True,
        },
        "director01": {
            "password_hash": _hash_pw("123456"),
            "full_name": "Võ Châu Minh Thư (Giám đốc)",
            "role": "director",
            "team": "Ban Giám Đốc Toàn Quốc",
            "assigned_regions": ["Central", "East", "West"],
            "monthly_target": 200_000_000.0,
            "commission_rate": 0.0,
            "active": True,
        },
        "admin01": {
            "password_hash": _hash_pw("admin123"),
            "full_name": "Quản Trị Hệ Thống (IT)",
            "role": "sysAdmin",
            "team": "Phòng Hạ Tầng & Bảo Mật",
            "assigned_regions": ["Central", "East", "West"],
            "monthly_target": 0.0,
            "commission_rate": 0.0,
            "active": True,
        },
    }


def authenticate_user(users_db: dict[str, dict], username: str, password: str) -> tuple[bool, str, dict | None]:
    """Bước 1 của AAA (Authentication): Kiểm tra danh tính & trạng thái tài khoản."""
    uname = username.strip()
    if uname not in users_db:
        return False, "Tên tài khoản không tồn tại trong hệ thống.", None
    user = users_db[uname]
    if not user.get("active", True):
        return False, "Tài khoản đã bị khóa bởi SysAdmin. Vui lòng liên hệ quản trị viên.", None
    if user["password_hash"] != _hash_pw(password):
        return False, "Mật khẩu không chính xác.", None
    return True, "Đăng nhập thành công!", {"username": uname, **user}


def get_role_matrix_df() -> pd.DataFrame:
    """Ma trận phân quyền RBAC hiển thị cho SysAdmin."""
    return pd.DataFrame([
        {
            "Cấp bậc (Role)": "1. Staff (Nhân viên)",
            "Phạm vi dữ liệu (Bottom-Up)": "Cá nhân (Đơn hàng/Vùng phụ trách)",
            "Xem Dashboard & KPI": "KPI cá nhân, % Target, Hoa hồng",
            "Nhập / Sửa / Xóa": "Được phép (Gửi chờ Leader duyệt)",
            "Duyệt dữ liệu / Giao KPI": "Không",
            "Xuất báo cáo hàng loạt": "Không",
            "Quản trị User & Hệ thống": "Không",
        },
        {
            "Cấp bậc (Role)": "2. Leader / Manager (Quản lý)",
            "Phạm vi dữ liệu (Bottom-Up)": "Phòng ban / Nhóm nhân viên dưới quyền",
            "Xem Dashboard & KPI": "Tổng doanh số team, so sánh từng Staff",
            "Nhập / Sửa / Xóa": "Được phép (Cập nhật trực tiếp)",
            "Duyệt dữ liệu / Giao KPI": "Có (Duyệt yêu cầu Staff & giao Target)",
            "Xuất báo cáo hàng loạt": "Có (Xuất báo cáo cấp Team)",
            "Quản trị User & Hệ thống": "Không",
        },
        {
            "Cấp bậc (Role)": "3. Director (Giám đốc)",
            "Phạm vi dữ liệu (Bottom-Up)": "Toàn công ty / Đa chi nhánh",
            "Xem Dashboard & KPI": "Toàn bộ 18 KPI, Drill-down, What-if, Dự báo",
            "Nhập / Sửa / Xóa": "Được phép (Toàn quyền)",
            "Duyệt dữ liệu / Giao KPI": "Có (Phê duyệt chỉ tiêu lớn)",
            "Xuất báo cáo hàng loạt": "Có (Xuất báo cáo điều hành Excel/Word/PDF)",
            "Quản trị User & Hệ thống": "Không",
        },
        {
            "Cấp bậc (Role)": "4. SysAdmin (Quản trị hệ thống)",
            "Phạm vi dữ liệu (Bottom-Up)": "Hệ thống & Kỹ thuật (Ẩn doanh số chi tiết)",
            "Xem Dashboard & KPI": "Trạng thái đồng bộ, User hoạt động, Audit Log",
            "Nhập / Sửa / Xóa": "Quản lý cấu hình nguồn dữ liệu CSV",
            "Duyệt dữ liệu / Giao KPI": "Gán quyền (Staff/Leader/Director)",
            "Xuất báo cáo hàng loạt": "Xuất nhật ký kiểm toán (Audit Logs)",
            "Quản trị User & Hệ thống": "Có (Tạo/Khóa User, phân quyền RBAC)",
        },
    ])


def _map_channel_group(source: pd.Series) -> pd.Series:
    mapping = {
        "organic_search": "Organic / Direct",
        "direct": "Organic / Direct",
        "paid_search": "Paid",
        "social_media": "Paid",
        "email_campaign": "CRM / Email",
        "referral": "Referral",
    }
    return source.astype(str).str.strip().str.lower().map(mapping).fillna("Other")


def _map_promo_type(ptype: pd.Series) -> pd.Series:
    mapping = {
        "percentage": "Giảm theo phần trăm",
        "fixed": "Giảm số tiền cố định",
        "none": "Không khuyến mãi",
    }
    return ptype.astype(str).str.strip().str.lower().map(mapping).fillna(ptype.astype(str))


def _map_return_reason(reason: pd.Series) -> pd.Series:
    mapping = {
        "wrong_size": "Sai size",
        "defective": "Sản phẩm lỗi",
        "not_as_described": "Không đúng mô tả",
        "changed_mind": "Đổi ý",
        "late_delivery": "Giao hàng trễ",
    }
    return reason.astype(str).str.strip().str.lower().map(mapping).fillna(reason.astype(str))


def optimize_dtypes(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.columns:
        s = df[col]
        if pd.api.types.is_integer_dtype(s):
            df[col] = pd.to_numeric(s, downcast="integer")
        elif pd.api.types.is_string_dtype(s) or s.dtype == object:
            if s.nunique(dropna=True) / max(len(s), 1) < 0.5:
                df[col] = s.astype("category")
    return df


# ----------------------------------------------------------------------------
# BƯỚC 1 - ETL RAW DATA: LỌC SẠCH, CHUẨN HÓA & TÁCH DỮ LIỆU BỊ LOẠI
# ----------------------------------------------------------------------------
def process_raw_data(raw_dir: str | Path = DEFAULT_DATA_DIR,
                     export_files: bool = True) -> tuple[dict[str, pd.DataFrame], dict[str, pd.DataFrame], dict]:
    base = Path(raw_dir)
    if base.is_file():
        base = base.parent

    raw_orders = pd.read_csv(base / RAW_FILES["orders"])
    raw_items = pd.read_csv(base / RAW_FILES["order_items"], low_memory=False)
    raw_products = pd.read_csv(base / RAW_FILES["products"])
    raw_customers = pd.read_csv(base / RAW_FILES["customers"])
    raw_geo = pd.read_csv(base / RAW_FILES["geography"])
    raw_promos = pd.read_csv(base / RAW_FILES["promotions"])
    raw_returns = pd.read_csv(base / RAW_FILES["returns"])

    rejected: dict[str, pd.DataFrame] = {}

    customers = raw_customers.drop_duplicates(subset=["customer_id"]).copy()
    for c in customers.select_dtypes(include="object").columns:
        customers[c] = customers[c].astype(str).str.strip()
    customers["signup_date"] = pd.to_datetime(customers["signup_date"], errors="coerce")

    geo = raw_geo.drop_duplicates(subset=["zip"]).copy()
    for c in geo.select_dtypes(include="object").columns:
        geo[c] = geo[c].astype(str).str.strip()
    geo["vung_mien"] = geo["region"]

    products = raw_products.drop_duplicates(subset=["product_id"]).copy()
    for c in products.select_dtypes(include="object").columns:
        products[c] = products[c].astype(str).str.strip()
    products = products.rename(columns={"price": "list_price", "cogs": "unit_cogs"})
    bad_prod_mask = (products["list_price"] <= 0) | (products["unit_cogs"] < 0)
    if bad_prod_mask.any():
        rej_p = products[bad_prod_mask].copy()
        rej_p["Lý do loại"] = "Giá niêm yết <= 0 hoặc giá vốn < 0"
        rejected["Products_Rejected"] = rej_p
        products = products[~bad_prod_mask].copy()

    promos = raw_promos.drop_duplicates(subset=["promo_id"]).copy()
    for c in promos.select_dtypes(include="object").columns:
        if promos[c].notna().any():
            promos[c] = promos[c].where(promos[c].isna(), promos[c].astype(str).str.strip())
    promos["co_khuyen_mai"] = "Có khuyến mãi"
    promos["loai_khuyen_mai"] = _map_promo_type(promos["promo_type"])
    no_promo_row = pd.DataFrame([{
        "promo_id": "(Không khuyến mãi)",
        "promo_name": "Không khuyến mãi",
        "promo_type": "none",
        "discount_value": 0.0,
        "start_date": "2013-01-01",
        "end_date": "2030-12-31",
        "applicable_category": np.nan,
        "promo_channel": "all",
        "stackable_flag": 0,
        "min_order_value": 0,
        "co_khuyen_mai": "Không khuyến mãi",
        "loai_khuyen_mai": "Không khuyến mãi",
    }])
    promos = pd.concat([promos, no_promo_row], ignore_index=True)

    orders = raw_orders.copy()
    orders["order_status"] = orders["order_status"].astype(str).str.strip().str.lower()
    orders["order_date"] = pd.to_datetime(orders["order_date"], errors="coerce")

    reasons_ord = pd.Series("", index=orders.index)
    reasons_ord = np.where(
        orders["order_status"].isin(["cancelled", "created"]),
        "Trạng thái đơn không hợp lệ (" + orders["order_status"] + ")",
        reasons_ord,
    )
    reasons_ord = np.where(
        (reasons_ord == "") & orders["order_id"].duplicated(),
        "Trùng mã đơn hàng (order_id)",
        reasons_ord,
    )
    reasons_ord = np.where(
        (reasons_ord == "") & orders["order_date"].isna(),
        "Ngày đặt hàng (order_date) không hợp lệ",
        reasons_ord,
    )
    reasons_ord = np.where(
        (reasons_ord == "") & (~orders["customer_id"].isin(customers["customer_id"])),
        "Mã khách hàng (customer_id) không tồn tại",
        reasons_ord,
    )
    reasons_ord = np.where(
        (reasons_ord == "") & (~orders["zip"].isin(geo["zip"])),
        "Mã vùng (zip) không tồn tại",
        reasons_ord,
    )

    rej_ord_mask = reasons_ord != ""
    rej_orders = orders[rej_ord_mask].copy()
    rej_orders["Lý do loại"] = reasons_ord[rej_ord_mask]
    rejected["Orders_Rejected"] = rej_orders

    clean_orders = orders[~rej_ord_mask].copy()
    clean_orders["channel_group"] = _map_channel_group(clean_orders["order_source"])
    valid_order_ids = set(clean_orders["order_id"])

    items = raw_items.copy()
    items["promo_id"] = items["promo_id"].fillna("(Không khuyến mãi)").astype(str).str.strip()
    items.loc[items["promo_id"].isin(["", "nan", "None"]), "promo_id"] = "(Không khuyến mãi)"

    status_map = orders.set_index("order_id")["order_status"].to_dict()
    reasons_it = pd.Series("", index=items.index)
    not_in_valid = ~items["order_id"].isin(valid_order_ids)
    reasons_it = np.where(
        not_in_valid,
        "Thuộc đơn hàng bị loại (trạng thái: " + items["order_id"].map(status_map).fillna("không tồn tại") + ")",
        reasons_it,
    )
    reasons_it = np.where(
        (reasons_it == "") & (~items["product_id"].isin(products["product_id"])),
        "Mã sản phẩm (product_id) không tồn tại",
        reasons_it,
    )
    reasons_it = np.where(
        (reasons_it == "") & ((items["quantity"] <= 0) | (items["unit_price"] < 0) | (items["discount_amount"] < 0)),
        "Số lượng <= 0 hoặc đơn giá/chiết khấu âm",
        reasons_it,
    )
    reasons_it = np.where(
        (reasons_it == "") & (items["discount_amount"] > items["quantity"] * items["unit_price"]),
        "Chiết khấu vượt quá doanh thu gộp",
        reasons_it,
    )

    rej_it_mask = reasons_it != ""
    rej_items = items[rej_it_mask].copy()
    rej_items["Lý do loại"] = reasons_it[rej_it_mask]
    rejected["OrderItems_Rejected"] = rej_items

    clean_items = items[~rej_it_mask].copy()
    valid_promos = set(promos["promo_id"])
    clean_items.loc[~clean_items["promo_id"].isin(valid_promos), "promo_id"] = "(Không khuyến mãi)"

    rets = raw_returns.copy()
    rets["return_date"] = pd.to_datetime(rets["return_date"], errors="coerce")
    reasons_rt = pd.Series("", index=rets.index)
    reasons_rt = np.where(
        ~rets["order_id"].isin(valid_order_ids),
        "Thuộc đơn hàng bị loại (" + rets["order_id"].map(status_map).fillna("không tồn tại") + ")",
        reasons_rt,
    )
    reasons_rt = np.where(
        (reasons_rt == "") & (~rets["product_id"].isin(products["product_id"])),
        "Mã sản phẩm trả không tồn tại",
        reasons_rt,
    )
    reasons_rt = np.where(
        (reasons_rt == "") & ((rets["return_quantity"] <= 0) | (rets["refund_amount"] < 0)),
        "Số lượng trả <= 0 hoặc tiền hoàn âm",
        reasons_rt,
    )

    rej_rt_mask = reasons_rt != ""
    rej_rets = rets[rej_rt_mask].copy()
    rej_rets["Lý do loại"] = reasons_rt[rej_rt_mask]
    rejected["Returns_Rejected"] = rej_rets

    clean_returns = rets[~rej_rt_mask].copy()
    clean_returns["ly_do_tra"] = _map_return_reason(clean_returns["return_reason"])

    min_d = clean_orders["order_date"].min().normalize()
    max_d = clean_orders["order_date"].max().normalize()
    dates = pd.date_range(min_d, max_d, freq="D")
    iso = dates.isocalendar()
    dim_date = pd.DataFrame({
        "Date": dates,
        "Năm": dates.year,
        "Quý": "Q" + dates.quarter.astype(str),
        "Tháng": dates.month,
        "Kỳ": dates.strftime("%Y-%m"),
        "Tuần": iso["week"].astype(int).to_numpy(),
        "Kỳ tuần": (iso["year"].astype(str) + "-W" + iso["week"].astype(str).str.zfill(2)).to_numpy(),
        "Tuần bắt đầu": (dates - pd.to_timedelta(dates.weekday, unit="D")).normalize(),
    })

    summary_rows = []
    for tbl_name, df_r in rejected.items():
        if df_r.empty:
            continue
        vc = df_r["Lý do loại"].value_counts()
        for r_text, cnt in vc.items():
            summary_rows.append({"Bảng bị loại": tbl_name, "Lý do loại": r_text, "Số dòng bị loại": int(cnt)})
    rejected["TongHop_LyDoLoai"] = pd.DataFrame(summary_rows)

    clean_tables = {
        "Orders_Clean": optimize_dtypes(clean_orders),
        "OrderItems_Clean": optimize_dtypes(clean_items),
        "Products_Clean": optimize_dtypes(products),
        "Customers_Clean": optimize_dtypes(customers),
        "Geography_Clean": optimize_dtypes(geo),
        "Promotions_Clean": optimize_dtypes(promos),
        "Returns_Clean": optimize_dtypes(clean_returns),
        "DimDate": dim_date,
    }

    etl_stats = {
        "raw_orders": len(raw_orders),
        "clean_orders": len(clean_orders),
        "rejected_orders": len(rej_orders),
        "raw_items": len(raw_items),
        "clean_items": len(clean_items),
        "rejected_items": len(rej_items),
        "raw_returns": len(raw_returns),
        "clean_returns": len(clean_returns),
        "rejected_returns": len(rej_rets),
    }

    if export_files:
        clean_path = base / CLEAN_EXPORT_NAME
        rej_path = base / REJECTED_EXPORT_NAME
        with pd.ExcelWriter(clean_path, engine="openpyxl") as w_clean:
            for k, df_c in clean_tables.items():
                df_c.to_excel(w_clean, sheet_name=k, index=False)
        with pd.ExcelWriter(rej_path, engine="openpyxl") as w_rej:
            rejected["TongHop_LyDoLoai"].to_excel(w_rej, sheet_name="TongHop_LyDoLoai", index=False)
            for k, df_r in rejected.items():
                if k != "TongHop_LyDoLoai":
                    df_r.to_excel(w_rej, sheet_name=k[:31], index=False)

    return clean_tables, rejected, etl_stats


def load_tables(data_dir: str | Path = DEFAULT_DATA_DIR,
                use_cache: bool = True,
                force_rebuild: bool = False) -> tuple[dict[str, pd.DataFrame], dict[str, pd.DataFrame], dict]:
    base = Path(data_dir)
    if base.is_file():
        base = base.parent
    cache = base / CACHE_NAME

    raw_paths = [base / f for f in RAW_FILES.values()]
    missing_raw = [p.name for p in raw_paths if not p.exists()]
    if missing_raw:
        raise FileNotFoundError(f"Thiếu file Raw Data CSV trong thư mục '{base.resolve()}': {missing_raw}")

    latest_raw_mtime = max(p.stat().st_mtime for p in raw_paths)
    if (
        use_cache
        and not force_rebuild
        and cache.exists()
        and (base / CLEAN_EXPORT_NAME).exists()
        and (base / REJECTED_EXPORT_NAME).exists()
        and cache.stat().st_mtime >= latest_raw_mtime
    ):
        return pd.read_pickle(cache)

    result = process_raw_data(base, export_files=True)
    if use_cache:
        pd.to_pickle(result, cache)
    return result


def process_uploaded_raw_data(
    uploaded_map: dict[str, any],
    export_dir: str | Path = DEFAULT_DATA_DIR,
    export_files: bool = True,
) -> tuple[dict[str, pd.DataFrame], dict[str, pd.DataFrame], dict]:
    import tempfile

    required_names = set(RAW_FILES.values())
    provided_names = set(uploaded_map.keys())
    missing = sorted(required_names - provided_names)
    if missing:
        raise ValueError(f"Thiếu {len(missing)} file bắt buộc: {', '.join(missing)}")

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        for fname in required_names:
            fobj = uploaded_map[fname]
            if not fname.lower().endswith(".csv"):
                raise ValueError(f"File '{fname}' không đúng định dạng .csv")
            if hasattr(fobj, "seek"):
                fobj.seek(0)
            content = fobj.read()
            if isinstance(content, str):
                content = content.encode("utf-8")
            if len(content) == 0:
                raise ValueError(f"File '{fname}' đang bị rỗng (0 byte).")
            (tmp_path / fname).write_bytes(content)

        clean_tables, rejected, etl_stats = process_raw_data(tmp_path, export_files=False)

    if export_files:
        out_base = Path(export_dir)
        if out_base.is_file():
            out_base = out_base.parent
        clean_path = out_base / CLEAN_EXPORT_NAME
        rej_path = out_base / REJECTED_EXPORT_NAME
        with pd.ExcelWriter(clean_path, engine="openpyxl") as w_clean:
            for k, df_c in clean_tables.items():
                df_c.to_excel(w_clean, sheet_name=k, index=False)
        with pd.ExcelWriter(rej_path, engine="openpyxl") as w_rej:
            rejected["TongHop_LyDoLoai"].to_excel(w_rej, sheet_name="TongHop_LyDoLoai", index=False)
            for k, df_r in rejected.items():
                if k != "TongHop_LyDoLoai":
                    df_r.to_excel(w_rej, sheet_name=k[:31], index=False)

    return clean_tables, rejected, etl_stats


@dataclass
class Issue:
    level: str
    table: str
    message: str
    rows: int = 0

    def __str__(self) -> str:
        n = f" ({self.rows:,} dòng)" if self.rows else ""
        return f"[{self.level}] {self.table}: {self.message}{n}"


def validate_tables(t: dict[str, pd.DataFrame]) -> list[Issue]:
    issues: list[Issue] = []
    for name in TABLES:
        if name not in t:
            issues.append(Issue("LỖI", name, "thiếu bảng"))
            return issues

    for name, key in PRIMARY_KEYS.items():
        dup = int(t[name][key].duplicated().sum())
        if dup:
            issues.append(Issue("LỖI", name, f"khóa chính '{key}' bị trùng", dup))

    for many, col, one in RELATIONSHIPS:
        key = PRIMARY_KEYS[one]
        orphan = int((~t[many][col].isin(t[one][key])).sum())
        if orphan:
            issues.append(Issue("LỖI", many, f"'{col}' không tồn tại trong {one}[{key}]", orphan))

    it = t["OrderItems_Clean"]
    rules = [
        (it["quantity"] <= 0, "quantity phải > 0", "LỖI"),
        (it["unit_price"] < 0, "unit_price không được âm", "LỖI"),
        (it["discount_amount"] < 0, "discount_amount không được âm", "LỖI"),
        (it["discount_amount"] > it["quantity"] * it["unit_price"], "chiết khấu lớn hơn doanh thu gộp", "LỖI"),
    ]
    for cond, msg, lvl in rules:
        n = int(cond.sum())
        if n:
            issues.append(Issue(lvl, "OrderItems_Clean", msg, n))

    return issues


# ----------------------------------------------------------------------------
# BƯỚC 2 - MODEL: MÔ HÌNH STAR SCHEMA 8 BẢNG & THAM SỐ WHAT-IF
# ----------------------------------------------------------------------------
@dataclass
class Scenario:
    price_pct: float = 0.0
    discount_pct: float = 0.0
    cogs_pct: float = 0.0
    quantity_pct: float = 0.0
    return_pct: float = 0.0

    @property
    def is_neutral(self) -> bool:
        return not any([
            self.price_pct, self.discount_pct, self.cogs_pct,
            self.quantity_pct, self.return_pct,
        ])


def _prepare_dim_date(dim_date: pd.DataFrame) -> pd.DataFrame:
    dd = dim_date.copy()
    d = pd.to_datetime(dd["Date"])
    dd["Date"] = d.dt.normalize()
    if "Năm" not in dd.columns:
        dd["Năm"] = d.dt.year
    if "Tháng" not in dd.columns:
        dd["Tháng"] = d.dt.month
    dd["Năm"] = dd["Năm"].astype(int)
    dd["Tháng"] = dd["Tháng"].astype(int)
    if "Kỳ" not in dd.columns:
        dd["Kỳ"] = d.dt.strftime("%Y-%m")
    if "Quý" not in dd.columns:
        dd["Quý"] = "Q" + ((dd["Tháng"] - 1) // 3 + 1).astype(str)
    else:
        dd["Quý"] = dd["Quý"].astype(str)
    iso = d.dt.isocalendar()
    dd["Tuần"] = iso["week"].astype(int)
    dd["Kỳ tuần"] = iso["year"].astype(str) + "-W" + iso["week"].astype(str).str.zfill(2)
    dd["Tuần bắt đầu"] = (d - pd.to_timedelta(d.dt.weekday, unit="D")).dt.normalize()
    return dd


class SalesModel:
    """Dựng mô hình dữ liệu 8 bảng bằng Python (pandas merge) từ dữ liệu sạch."""

    def __init__(self, tables: dict[str, pd.DataFrame], scenario: Scenario | None = None):
        self.raw = {k: v.copy() for k, v in tables.items()}
        self.scenario = scenario or Scenario()
        self.build()

    def build(self) -> None:
        t, sc = self.raw, self.scenario
        dim_date = _prepare_dim_date(t["DimDate"])

        orders = t["Orders_Clean"].merge(
            dim_date, left_on="order_date", right_on="Date", how="left", validate="m:1"
        ).drop(columns="Date")
        orders = orders.merge(
            t["Customers_Clean"][["customer_id", "age_group"]],
            on="customer_id", how="left", validate="m:1"
        )
        orders = orders.merge(
            t["Geography_Clean"][["zip", "vung_mien"]],
            on="zip", how="left", validate="m:1"
        )
        region_staff_map = {"Central": "staff01", "East": "staff02", "West": "staff03"}
        orders["staff_id"] = orders["vung_mien"].astype(str).map(region_staff_map).fillna("staff01")

        prod = t["Products_Clean"][["product_id", "category", "product_name", "list_price", "unit_cogs"]].copy()
        prod["list_price"] = prod["list_price"].astype(float) * (1 + sc.price_pct / 100)
        prod["unit_cogs"] = prod["unit_cogs"].astype(float) * (1 + sc.cogs_pct / 100)
        promo = t["Promotions_Clean"][["promo_id", "co_khuyen_mai", "loai_khuyen_mai"]]

        dim_cols = [
            "order_id", "order_date", "Năm", "Quý", "Tháng", "Tuần", "Kỳ", "Kỳ tuần",
            "channel_group", "device_type", "age_group", "vung_mien", "staff_id"
        ]

        items = t["OrderItems_Clean"].merge(orders[dim_cols], on="order_id", how="left", validate="m:1")
        items = items.merge(prod, on="product_id", how="left", validate="m:1")
        items = items.merge(promo, on="promo_id", how="left", validate="m:1")

        items["quantity"] = items["quantity"] * (1 + sc.quantity_pct / 100)
        items["unit_price"] = items["unit_price"].astype(float) * (1 + sc.price_pct / 100)
        items["discount_amount"] = (
            items["discount_amount"].astype(float)
            * (1 + sc.discount_pct / 100)
            * (1 + sc.price_pct / 100)
            * (1 + sc.quantity_pct / 100)
        )
        items["gross_line"] = items["quantity"] * items["unit_price"]
        items["list_line"] = items["quantity"] * items["list_price"]
        items["cogs_line"] = items["quantity"] * items["unit_cogs"]

        rets = t["Returns_Clean"].merge(orders[dim_cols], on="order_id", how="left", validate="m:1")
        rets = rets.merge(
            prod[["product_id", "category", "product_name"]],
            on="product_id", how="left", validate="m:1"
        )
        rets["return_quantity"] = rets["return_quantity"] * (1 + sc.return_pct / 100)
        rets["refund_amount"] = rets["refund_amount"] * (1 + sc.return_pct / 100)

        self.dim_date = dim_date
        self.items = items
        self.returns = rets
        self.date_min_year = int(dim_date["Năm"].min())
        self.date_max_year = int(dim_date["Năm"].max())

        self.dimension_values = {
            "Năm": sorted(dim_date["Năm"].unique().tolist()),
            "Quý": sorted(dim_date["Quý"].unique().tolist()),
            "Tháng": sorted(dim_date["Tháng"].unique().tolist()),
            "Kỳ tuần": sorted(dim_date["Kỳ tuần"].unique().tolist()),
            "category": sorted(prod["category"].astype(str).unique()),
            "vung_mien": sorted(t["Geography_Clean"]["vung_mien"].astype(str).unique()),
            "channel_group": sorted(t["Orders_Clean"]["channel_group"].astype(str).unique()),
            "age_group": sorted(t["Customers_Clean"]["age_group"].astype(str).unique()),
            "loai_khuyen_mai": sorted(promo["loai_khuyen_mai"].astype(str).unique()),
            "staff_id": sorted(orders["staff_id"].astype(str).unique()),
        }

    def get_time_options(
        self,
        selected_years: list[int] | None = None,
        selected_quarters: list[str] | None = None,
        selected_months: list[int] | None = None,
    ) -> tuple[list[str], list[int], list[str]]:
        dd = self.dim_date
        if selected_years:
            dd = dd[dd["Năm"].isin(selected_years)]
        quarters = sorted(dd["Quý"].unique().tolist())
        if selected_quarters:
            dd = dd[dd["Quý"].isin(selected_quarters)]
        months = sorted(dd["Tháng"].unique().tolist())
        if selected_months:
            dd = dd[dd["Tháng"].isin(selected_months)]
        weeks = sorted(dd["Kỳ tuần"].unique().tolist())
        return quarters, months, weeks


# ----------------------------------------------------------------------------
# BƯỚC 3 - 18 MEASURES (ĐỒNG BỘ 100% POWER PIVOT / DAX & PYTHON)
# ----------------------------------------------------------------------------
@dataclass
class Measure:
    no: int
    name: str
    dax: str
    fmt: str
    func: Callable
    group: str = ""
    full_value: float | None = None


class Context:
    def __init__(self, items, returns, items_prev, returns_prev, rows: list[str]):
        self.items = items
        self.returns = returns
        self.items_prev = items_prev
        self.returns_prev = returns_prev
        self.rows = rows
        self._cache: dict[str, pd.Series] = {}
        self.warnings: list[str] = []

    def _agg(self, df: pd.DataFrame, col: str | None, how: str = "sum") -> pd.Series:
        if self.rows:
            g = df.groupby(self.rows, observed=True, dropna=False)
            s = g.size() if how == "size" else (g[col].nunique() if how == "nunique" else g[col].sum())
        else:
            v = len(df) if how == "size" else (df[col].nunique() if how == "nunique" else df[col].sum())
            s = pd.Series([v], index=pd.Index(["Tổng"], name="Tổng"))
        return s.astype(float)

    def sum_items(self, col: str) -> pd.Series:
        return self._agg(self.items, col)

    def distinct_items(self, col: str) -> pd.Series:
        return self._agg(self.items, col, "nunique")

    def sum_returns(self, col: str) -> pd.Series:
        missing = [r for r in self.rows if r not in self.returns.columns]
        if missing:
            self.warnings.append(
                f"Bảng Returns không nối với {missing}: số liệu hoàn trả lặp lại tổng toàn bảng (đúng hành vi Power Pivot)."
            )
            total = float(self.returns[col].sum())
            return pd.Series(total, index=self.items.groupby(self.rows, observed=True).size().index)
        return self._agg(self.returns, col)

    def prev_net_revenue(self) -> pd.Series:
        gross = self._agg(self.items_prev, "gross_line")
        disc = self._agg(self.items_prev, "discount_amount")
        return gross.sub(disc, fill_value=0)

    def prev_gross_profit(self) -> pd.Series:
        prev_net = self.prev_net_revenue()
        prev_cogs = self._agg(self.items_prev, "cogs_line")
        return prev_net.sub(prev_cogs, fill_value=0)

    def m(self, name: str) -> pd.Series:
        if name not in self._cache:
            self._cache[name] = BY_NAME[name].func(self)
        return self._cache[name]


def _div(a: pd.Series, b: pd.Series) -> pd.Series:
    a, b = a.align(b, fill_value=0)
    return a / b.replace(0, np.nan)


def _sub(a: pd.Series, b: pd.Series) -> pd.Series:
    return a.sub(b, fill_value=0)


def _yoy_sales_growth(c: Context) -> pd.Series:
    cur, prev = c.m("Doanh thu thuần"), c.m("Doanh thu năm trước")
    g = _div(_sub(cur, prev), prev)
    has_time_axis = any(r in ("Năm", "Quý", "Kỳ", "Tháng", "Tuần", "Kỳ tuần") for r in c.rows)
    if not has_time_axis and c.items["Năm"].nunique() != 1:
        g[:] = np.nan
    return g


def _yoy_profit_growth(c: Context) -> pd.Series:
    cur = c.m("Lợi nhuận gộp")
    prev = c.prev_gross_profit()
    g = _div(_sub(cur, prev), prev)
    has_time_axis = any(r in ("Năm", "Quý", "Kỳ", "Tháng", "Tuần", "Kỳ tuần") for r in c.rows)
    if not has_time_axis and c.items["Năm"].nunique() != 1:
        g[:] = np.nan
    return g


MEASURES: list[Measure] = [
    Measure(1, "Doanh thu thuần",
            "[Doanh thu gộp] - [Chiết khấu]",
            "num", lambda c: _sub(c.m("Doanh thu gộp"), c.m("Chiết khấu")), "core", BASELINE_PP["Doanh thu thuần"]),
    Measure(2, "Doanh thu niêm yết",
            "SUMX(OrderItems_Clean, OrderItems_Clean[quantity] * RELATED(Products_Clean[list_price]))",
            "num", lambda c: c.sum_items("list_line"), "core", BASELINE_PP["Doanh thu niêm yết"]),
    Measure(3, "Lợi nhuận gộp",
            "[Doanh thu thuần] - [Giá vốn]",
            "num", lambda c: _sub(c.m("Doanh thu thuần"), c.m("Giá vốn")), "core", BASELINE_PP["Lợi nhuận gộp"]),
    Measure(4, "Biên lợi nhuận",
            "DIVIDE([Lợi nhuận gộp], [Doanh thu thuần])",
            "pct", lambda c: _div(c.m("Lợi nhuận gộp"), c.m("Doanh thu thuần")), "core", BASELINE_PP["Biên lợi nhuận"]),
    Measure(5, "Số đơn",
            "DISTINCTCOUNT(OrderItems_Clean[order_id])",
            "int", lambda c: c.distinct_items("order_id"), "core", BASELINE_PP["Số đơn"]),
    Measure(6, "Giá trị đơn trung bình",
            "DIVIDE([Doanh thu thuần], [Số đơn])",
            "num", lambda c: _div(c.m("Doanh thu thuần"), c.m("Số đơn")), "core", BASELINE_PP["Giá trị đơn trung bình"]),

    Measure(7, "Số lượng bán",
            "SUM(OrderItems_Clean[quantity])",
            "int", lambda c: c.sum_items("quantity"), "growth", BASELINE_PP["Số lượng bán"]),
    Measure(8, "Giá bán thực tế TB (ASP)",
            "DIVIDE([Doanh thu thuần], [Số lượng bán])",
            "num", lambda c: _div(c.m("Doanh thu thuần"), c.m("Số lượng bán")), "growth", BASELINE_PP["Giá bán thực tế TB (ASP)"]),
    Measure(9, "Lợi nhuận TB mỗi đơn",
            "DIVIDE([Lợi nhuận gộp], [Số đơn])",
            "num", lambda c: _div(c.m("Lợi nhuận gộp"), c.m("Số đơn")), "growth", BASELINE_PP["Lợi nhuận TB mỗi đơn"]),
    Measure(10, "Doanh thu năm trước",
            "CALCULATE([Doanh thu thuần], SAMEPERIODLASTYEAR(DimDate[Date]))",
            "num", lambda c: c.prev_net_revenue(), "growth", None),
    Measure(11, "Tăng trưởng theo năm",
            "IF(HASONEVALUE(DimDate[Năm]), DIVIDE([Doanh thu thuần] - [Doanh thu năm trước], [Doanh thu năm trước]))",
            "pct", _yoy_sales_growth, "growth", None),
    Measure(12, "Tăng trưởng lợi nhuận YoY",
            "IF(HASONEVALUE(DimDate[Năm]), DIVIDE([Lợi nhuận gộp] - [Lợi nhuận năm trước], [Lợi nhuận năm trước]))",
            "pct", _yoy_profit_growth, "growth", None),

    Measure(13, "Chiết khấu",
            "SUM(OrderItems_Clean[discount_amount])",
            "num", lambda c: c.sum_items("discount_amount"), "promo_ret", BASELINE_PP["Chiết khấu"]),
    Measure(14, "Tỷ lệ chiết khấu",
            "DIVIDE([Chiết khấu], [Doanh thu gộp])",
            "pct", lambda c: _div(c.m("Chiết khấu"), c.m("Doanh thu gộp")), "promo_ret", BASELINE_PP["Tỷ lệ chiết khấu"]),
    Measure(15, "Tỷ lệ giảm giá thực",
            "DIVIDE([Doanh thu niêm yết] - [Doanh thu thuần], [Doanh thu niêm yết])",
            "pct", lambda c: _div(_sub(c.m("Doanh thu niêm yết"), c.m("Doanh thu thuần")), c.m("Doanh thu niêm yết")),
            "promo_ret", BASELINE_PP["Tỷ lệ giảm giá thực"]),
    Measure(16, "Số lượng trả",
            "SUM(Returns_Clean[return_quantity])",
            "int", lambda c: c.sum_returns("return_quantity"), "promo_ret", BASELINE_PP["Số lượng trả"]),
    Measure(17, "Tỷ lệ trả hàng",
            "DIVIDE([Số lượng trả], [Số lượng bán])",
            "pct", lambda c: _div(c.m("Số lượng trả"), c.m("Số lượng bán")), "promo_ret", BASELINE_PP["Tỷ lệ trả hàng"]),
    Measure(18, "Tiền hoàn trả",
            "SUM(Returns_Clean[refund_amount])",
            "num", lambda c: c.sum_returns("refund_amount"), "promo_ret", BASELINE_PP["Tiền hoàn trả"]),

    Measure(19, "Doanh thu gộp",
            "SUMX(OrderItems_Clean, OrderItems_Clean[quantity] * OrderItems_Clean[unit_price])",
            "num", lambda c: c.sum_items("gross_line"), "base", BASELINE_PP["Doanh thu gộp"]),
    Measure(20, "Giảm giá thực",
            "[Doanh thu niêm yết] - [Doanh thu thuần]",
            "num", lambda c: _sub(c.m("Doanh thu niêm yết"), c.m("Doanh thu thuần")), "base", BASELINE_PP["Giảm giá thực"]),
    Measure(21, "Giá vốn",
            "SUMX(OrderItems_Clean, OrderItems_Clean[quantity] * RELATED(Products_Clean[unit_cogs]))",
            "num", lambda c: c.sum_items("cogs_line"), "base", BASELINE_PP["Giá vốn"]),
]
BY_NAME = {m.name: m for m in MEASURES}


# ----------------------------------------------------------------------------
# BƯỚC 4 - PIVOT, REPORT MATRIX & XUẤT BÁO CÁO
# ----------------------------------------------------------------------------
def apply_filters(df: pd.DataFrame, filters: dict[str, Iterable] | None) -> pd.DataFrame:
    for col, vals in (filters or {}).items():
        if vals is None or len(list(vals)) == 0 or col not in df.columns:
            continue
        df = df[df[col].isin(list(vals))]
    return df


def pivot(model: SalesModel, rows: list[str] | None = None,
          measures: list[str] | None = None,
          filters: dict[str, Iterable] | None = None,
          top: int | None = None, sort_by: str | None = None) -> pd.DataFrame:
    rows = list(rows or [])
    measures = list(measures or [m.name for m in MEASURES])
    items = apply_filters(model.items, filters)
    returns = apply_filters(model.returns, filters)

    prev = model.items.assign(Năm=model.items["Năm"].astype(int) + 1)
    prev["Kỳ"] = (prev["Kỳ"].astype(str).str[:4].astype(int) + 1).astype(str) + prev["Kỳ"].astype(str).str[4:]
    prev["Kỳ tuần"] = (prev["Kỳ tuần"].astype(str).str[:4].astype(int) + 1).astype(str) + prev["Kỳ tuần"].astype(str).str[4:]
    prev = prev[prev["Năm"] <= model.date_max_year]
    prev = apply_filters(prev, filters)

    prev_ret = model.returns.assign(Năm=model.returns["Năm"].astype(int) + 1)
    prev_ret = prev_ret[prev_ret["Năm"] <= model.date_max_year]
    prev_ret = apply_filters(prev_ret, filters)

    ctx = Context(items, returns, prev, prev_ret, rows)
    out = pd.DataFrame({name: ctx.m(name) for name in measures})
    out.index.name = rows[0] if len(rows) == 1 else None
    if rows:
        out = out.reset_index()
        if sort_by and sort_by in out.columns:
            out = out.sort_values(sort_by, ascending=False)
        if top:
            out = out.head(top)
        out = out.reset_index(drop=True)
    else:
        out = out.reset_index(drop=True)
    out.attrs["warnings"] = sorted(set(ctx.warnings))
    return out


PIVOT_CONFIGS = {
    "Pvt_KPI":         dict(rows=[], measures=["Doanh thu thuần", "Doanh thu niêm yết", "Lợi nhuận gộp",
                                              "Biên lợi nhuận", "Số đơn", "Giá trị đơn trung bình"]),
    "Pvt_Monthly":     dict(rows=["Kỳ"], measures=["Doanh thu thuần", "Lợi nhuận gộp", "Biên lợi nhuận",
                                                  "Số đơn", "Giá trị đơn trung bình"]),
    "Pvt_YoY":         dict(rows=["Năm"], measures=["Doanh thu thuần", "Doanh thu năm trước",
                                                    "Tăng trưởng theo năm", "Lợi nhuận gộp", "Tăng trưởng lợi nhuận YoY"]),
    "Pvt_Promo":       dict(rows=["loai_khuyen_mai"], measures=["Doanh thu gộp", "Chiết khấu", "Tỷ lệ chiết khấu",
                                                               "Tỷ lệ giảm giá thực", "Lợi nhuận gộp", "Biên lợi nhuận"]),
    "Pvt_Returns":     dict(rows=["ly_do_tra"], measures=["Số lượng trả", "Tiền hoàn trả"]),
    "Pvt_Category":    dict(rows=["category"], measures=["Doanh thu thuần", "Lợi nhuận gộp", "Biên lợi nhuận", "Tỷ lệ trả hàng"]),
    "Pvt_Customer":    dict(rows=["age_group"], measures=["Doanh thu thuần", "Số đơn", "Giá trị đơn trung bình", "Biên lợi nhuận"]),
    "Pvt_Channel":     dict(rows=["channel_group", "device_type"], measures=["Doanh thu thuần", "Số đơn"]),
    "Pvt_Region":      dict(rows=["vung_mien"], measures=["Doanh thu thuần", "Số đơn", "Giá trị đơn trung bình", "Biên lợi nhuận"]),
    "Pvt_TopProducts": dict(rows=["product_id"], measures=["Doanh thu thuần", "Lợi nhuận gộp", "Số lượng bán", "Biên lợi nhuận"],
                            top=20, sort_by="Doanh thu thuần"),
}


def build_all_pivots(model: SalesModel, filters=None) -> dict[str, pd.DataFrame]:
    return {n: pivot(model, filters=filters, **cfg) for n, cfg in PIVOT_CONFIGS.items()}


def build_report_matrix(model: SalesModel, dims: list[str], filters=None) -> pd.DataFrame:
    if not dims:
        dims = ["Năm", "vung_mien", "channel_group"]
    m_cols = [
        "Số đơn", "Số lượng bán", "Doanh thu gộp", "Chiết khấu",
        "Doanh thu thuần", "Giá vốn", "Lợi nhuận gộp", "Biên lợi nhuận",
        "Giá trị đơn trung bình", "Giá bán thực tế TB (ASP)",
    ]
    df = pivot(model, rows=dims, measures=m_cols, filters=filters)
    if "Biên lợi nhuận" in df.columns:
        df["Biên lợi nhuận (%)"] = (df["Biên lợi nhuận"] * 100).round(2)
        df = df.drop(columns=["Biên lợi nhuận"])
    return df


def format_value(v, fmt: str) -> str:
    if pd.isna(v):
        return ""
    if fmt == "pct":
        return f"{v * 100:,.2f}%"
    return f"{v:,.0f}"


def reconcile(model: SalesModel) -> pd.DataFrame:
    tot = pivot(model, rows=[]).iloc[0]
    rows = []
    for m in MEASURES:
        if m.full_value is None:
            continue
        py = tot[m.name]
        tol = 0.0005 if m.fmt == "pct" else 2.0
        rows.append({
            "STT": m.no,
            "Measure": m.name,
            "Power Pivot (Baseline)": m.full_value,
            "Python": py,
            "Chênh lệch": py - m.full_value,
            "Khớp": "✔" if abs(py - m.full_value) <= tol else "✘",
        })
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# BƯỚC 5 - CRUD, HÀNG ĐỢI PHÊ DUYỆT LEADER & AUDIT LOG
# ----------------------------------------------------------------------------
class DataEditor:
    """Quản lý nhập/sửa/xóa an toàn kèm luồng duyệt Leader (Staff đề xuất -> Leader duyệt)."""

    def __init__(self, tables: dict[str, pd.DataFrame]):
        self.tables = {k: v.copy() for k, v in tables.items()}
        self.log: list[dict] = []
        self.pending_requests: list[dict] = []
        self.added_rows: pd.DataFrame = pd.DataFrame()
        self.updated_before: pd.DataFrame = pd.DataFrame()
        self.updated_after: pd.DataFrame = pd.DataFrame()
        self.deleted_rows: pd.DataFrame = pd.DataFrame()

    def _now_str(self) -> str:
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def submit_pending_request(self, actor: str, role: str, action_type: str, payload: dict, summary: str) -> str:
        """Nhân viên (Staff) gửi yêu cầu cập nhật dữ liệu vào hàng đợi chờ Leader phê duyệt."""
        req_id = f"REQ-{len(self.pending_requests) + 1:03d}"
        self.pending_requests.insert(0, {
            "Mã yêu cầu": req_id,
            "Thời gian gửi": self._now_str(),
            "Người gửi": f"{actor} ({role})",
            "Loại thao tác": action_type,
            "Nội dung chi tiết": summary,
            "Trạng thái": "Chờ Leader duyệt",
            "payload": payload,
        })
        self.log.insert(0, {
            "Thời gian": self._now_str(),
            "Người thực hiện": f"{actor} ({role})",
            "Thao tác": f"Gửi đề xuất ({action_type})",
            "Chi tiết": f"[{req_id}] {summary}",
            "Số dòng ảnh hưởng": 1,
        })
        return req_id

    def approve_request(self, req_id: str, approver: str) -> tuple[bool, str]:
        """Leader/Director phê duyệt yêu cầu từ Staff và áp dụng vào dữ liệu chính."""
        target = next((r for r in self.pending_requests if r["Mã yêu cầu"] == req_id), None)
        if not target or target["Trạng thái"] != "Chờ Leader duyệt":
            return False, "Yêu cầu không tồn tại hoặc đã được xử lý."

        p = target["payload"]
        act = target["Loại thao tác"]
        if act == "Thêm mới":
            errs = self.add_item(**p, actor=f"{approver} (Duyệt {req_id})")
        elif act == "Cập nhật":
            _, errs = self.update_items(p["where"], actor=f"{approver} (Duyệt {req_id})", **p["changes"])
        elif act == "Xóa dòng":
            _, errs = self.delete_items(p["where"], actor=f"{approver} (Duyệt {req_id})")
        else:
            return False, "Loại thao tác không hợp lệ."

        if errs:
            return False, "; ".join(map(str, errs))
        target["Trạng thái"] = f"Đã duyệt bởi {approver} ({self._now_str()})"
        return True, f"Đã phê duyệt và ghi nhận dữ liệu cho {req_id}."

    def reject_request(self, req_id: str, approver: str, reason: str = "Không đạt tiêu chuẩn") -> None:
        target = next((r for r in self.pending_requests if r["Mã yêu cầu"] == req_id), None)
        if target and target["Trạng thái"] == "Chờ Leader duyệt":
            target["Trạng thái"] = f"Từ chối bởi {approver}: {reason}"
            self.log.insert(0, {
                "Thời gian": self._now_str(),
                "Người thực hiện": approver,
                "Thao tác": "Từ chối đề xuất",
                "Chi tiết": f"[{req_id}] {reason}",
                "Số dòng ảnh hưởng": 0,
            })

    def _commit(self, new_tables, action: str, detail: str, rows_affected: int, actor: str = "system") -> list[Issue]:
        if "Orders_Clean" in new_tables and "DimDate" in new_tables and not new_tables["Orders_Clean"].empty:
            ord_dates = pd.to_datetime(new_tables["Orders_Clean"]["order_date"]).dropna()
            dim_dates = pd.to_datetime(new_tables["DimDate"]["Date"]).dropna()
            if not ord_dates.empty and not dim_dates.empty:
                need_min = min(ord_dates.min(), dim_dates.min())
                need_max = max(ord_dates.max(), dim_dates.max())
                if need_min < dim_dates.min() or need_max > dim_dates.max():
                    full_dates = pd.DataFrame({"Date": pd.date_range(need_min, need_max, freq="D")})
                    new_tables["DimDate"] = _prepare_dim_date(full_dates)

        errors = [i for i in validate_tables(new_tables) if i.level == "LỖI"]
        if errors:
            return errors
        self.tables = new_tables
        self.log.insert(0, {
            "Thời gian": self._now_str(),
            "Người thực hiện": actor,
            "Thao tác": action,
            "Chi tiết": detail,
            "Số dòng ảnh hưởng": rows_affected,
        })
        return []

    def add_item(self, order_id: int, product_id: int, quantity: int,
                 unit_price: float, discount_amount: float = 0.0,
                 promo_id: str = "(Không khuyến mãi)",
                 new_order: dict | None = None,
                 actor: str = "system") -> list[Issue]:
        t = {k: v.copy() for k, v in self.tables.items()}
        is_new_order = order_id not in set(t["Orders_Clean"]["order_id"])
        if is_new_order:
            if not new_order:
                return [Issue("LỖI", "Orders_Clean", f"đơn {order_id} chưa có, cần điền thông tin đơn mới")]
            row = {c: pd.NA for c in t["Orders_Clean"].columns}
            row.update(new_order, order_id=order_id)
            odate = pd.Timestamp(row["order_date"]).normalize()
            row["order_date"] = odate

            # Tự động mở rộng DimDate nếu ngày đặt vượt quá phạm vi hiện có (hỗ trợ ngày tương lai)
            if "DimDate" in t and not t["DimDate"].empty:
                cur_min = pd.to_datetime(t["DimDate"]["Date"]).min()
                cur_max = pd.to_datetime(t["DimDate"]["Date"]).max()
                if odate > cur_max or odate < cur_min:
                    new_min = min(cur_min, odate)
                    new_max = max(cur_max, odate)
                    full_dates = pd.DataFrame({"Date": pd.date_range(new_min, new_max, freq="D")})
                    t["DimDate"] = _prepare_dim_date(full_dates)

            oc = t["Orders_Clean"]
            t["Orders_Clean"] = pd.concat([
                oc,
                pd.DataFrame([row]).astype(
                    {c: oc[c].dtype for c in oc.columns if c in row and str(oc[c].dtype) != "category"},
                    errors="ignore",
                ),
            ], ignore_index=True)

        new_item = pd.DataFrame([{
            "order_id": order_id, "product_id": product_id, "quantity": quantity,
            "unit_price": unit_price, "discount_amount": discount_amount, "promo_id": promo_id,
        }])
        t["OrderItems_Clean"] = pd.concat([t["OrderItems_Clean"], new_item], ignore_index=True)

        ts = self._now_str()
        errs = self._commit(t, "Thêm mới", f"Đơn {order_id}, SP {product_id}, SL {quantity}", 1, actor=actor)
        if not errs:
            ord_info = t["Orders_Clean"][t["Orders_Clean"]["order_id"] == order_id].iloc[0]
            prod_info = t["Products_Clean"][t["Products_Clean"]["product_id"] == product_id].iloc[0]
            record = pd.DataFrame([{
                "Thời gian nhập": ts,
                "Người nhập": actor,
                "Loại đơn": "Đơn mới" if is_new_order else "Đơn có sẵn",
                "order_id": order_id,
                "order_date": str(ord_info["order_date"])[:10],
                "customer_id": ord_info["customer_id"],
                "zip": ord_info["zip"],
                "channel_group": ord_info["channel_group"],
                "product_id": product_id,
                "product_name": prod_info.get("product_name", ""),
                "category": prod_info["category"],
                "quantity": quantity,
                "unit_price": unit_price,
                "discount_amount": discount_amount,
                "promo_id": promo_id,
                "Thành tiền thuần": quantity * unit_price - discount_amount,
            }])
            self.added_rows = pd.concat([record, self.added_rows], ignore_index=True)
        return errs

    def update_items(self, where: dict, actor: str = "system", **changes) -> tuple[int, list[Issue]]:
        t = {k: v.copy() for k, v in self.tables.items()}
        it = t["OrderItems_Clean"]
        mask = pd.Series(True, index=it.index)
        for c, v in where.items():
            mask &= it[c] == v
        n = int(mask.sum())
        if n == 0:
            return 0, [Issue("CẢNH BÁO", "OrderItems_Clean", "không tìm thấy dòng nào khớp điều kiện")]

        before_df = it.loc[mask].copy()
        for c, v in changes.items():
            it.loc[mask, c] = v
        after_df = it.loc[mask].copy()

        ts = self._now_str()
        errs = self._commit(t, "Cập nhật", f"Điều kiện {where} -> {changes}", n, actor=actor)
        if not errs:
            before_df.insert(0, "Thời gian sửa", ts)
            before_df["Thành tiền thuần"] = before_df["quantity"] * before_df["unit_price"] - before_df["discount_amount"]

            after_df.insert(0, "Thời gian sửa", ts)
            after_df["Thành tiền thuần"] = after_df["quantity"] * after_df["unit_price"] - after_df["discount_amount"]

            self.updated_before = pd.concat([before_df, self.updated_before], ignore_index=True)
            self.updated_after = pd.concat([after_df, self.updated_after], ignore_index=True)
        return (0 if errs else n), errs

    def delete_items(self, where: dict, actor: str = "system") -> tuple[int, list[Issue]]:
        t = {k: v.copy() for k, v in self.tables.items()}
        it = t["OrderItems_Clean"]
        mask = pd.Series(True, index=it.index)
        for c, v in where.items():
            mask &= it[c] == v
        n = int(mask.sum())
        if n == 0:
            return 0, [Issue("CẢNH BÁO", "OrderItems_Clean", "không tìm thấy dòng nào để xóa")]
        del_df = it.loc[mask].copy()
        t["OrderItems_Clean"] = it[~mask].reset_index(drop=True)
        ts = self._now_str()
        errs = self._commit(t, "Xóa dòng", f"Điều kiện {where}", n, actor=actor)
        if not errs:
            del_df.insert(0, "Thời gian xóa", ts)
            self.deleted_rows = pd.concat([del_df, self.deleted_rows], ignore_index=True)
        return (0 if errs else n), errs


# ----------------------------------------------------------------------------
# BƯỚC 6 - TRUY VẾT & SO SÁNH WHAT-IF
# ----------------------------------------------------------------------------
def trace_items(model: SalesModel,
                order_id: int | None = None,
                product_id: int | None = None,
                keyword: str = "",
                filters: dict[str, Iterable] | None = None,
                limit: int = 300) -> pd.DataFrame:
    df = apply_filters(model.items, filters).copy()
    if order_id is not None and order_id > 0:
        df = df[df["order_id"] == int(order_id)]
    if product_id is not None and product_id > 0:
        df = df[df["product_id"] == int(product_id)]
    if keyword and keyword.strip():
        kw = keyword.strip().lower()
        mask = pd.Series(False, index=df.index)
        for col in ["product_name", "category", "channel_group", "vung_mien", "loai_khuyen_mai", "staff_id"]:
            if col in df.columns:
                mask |= df[col].astype(str).str.lower().str.contains(kw, na=False)
        df = df[mask]

    df["net_line"] = df["gross_line"] - df["discount_amount"]
    df["gross_profit_line"] = df["net_line"] - df["cogs_line"]

    cols = [c for c in [
        "order_id", "order_date", "Năm", "Quý", "Tháng", "staff_id",
        "product_id", "product_name", "category",
        "vung_mien", "channel_group", "loai_khuyen_mai",
        "quantity", "unit_price", "discount_amount", "net_line", "cogs_line", "gross_profit_line"
    ] if c in df.columns]
    return df[cols].head(limit).reset_index(drop=True)


def compare_what_if(base_model: SalesModel,
                    scenario: Scenario,
                    measures: list[str] | None = None,
                    filters: dict[str, Iterable] | None = None) -> pd.DataFrame:
    m_list = list(measures or [m.name for m in MEASURES])
    cur_row = pivot(base_model, rows=[], measures=m_list, filters=filters).iloc[0]
    sim_model = SalesModel(base_model.raw, scenario)
    sim_row = pivot(sim_model, rows=[], measures=m_list, filters=filters).iloc[0]

    rows = []
    for name in m_list:
        m_obj = BY_NAME[name]
        v_base = cur_row[name]
        v_sim = sim_row[name]
        diff = v_sim - v_base if (pd.notna(v_base) and pd.notna(v_sim)) else np.nan
        pct_diff = (diff / abs(v_base) * 100) if (pd.notna(diff) and pd.notna(v_base) and v_base != 0) else np.nan
        rows.append({
            "Measure": name,
            "Hiện tại": format_value(v_base, m_obj.fmt),
            "What-if": format_value(v_sim, m_obj.fmt),
            "Chênh lệch": "" if pd.isna(diff) else (f"{diff:+,.2f}" if m_obj.fmt == "pct" else f"{diff:+,.0f}"),
            "% Biến động": "" if pd.isna(pct_diff) else f"{pct_diff:+.2f}%",
        })
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# BƯỚC 7 - DỰ BÁO TƯƠNG LAI GẦN (1 NĂM = 12 THÁNG) BẰNG SCIKIT-LEARN & STATSMODELS
# ----------------------------------------------------------------------------
def forecast_next_12_months(model: SalesModel,
                            target_metric: str = "Doanh thu thuần",
                            filters: dict[str, Iterable] | None = None) -> tuple[pd.DataFrame, dict]:
    from sklearn.ensemble import GradientBoostingRegressor
    from statsmodels.tsa.holtwinters import ExponentialSmoothing

    hist = pivot(model, rows=["Kỳ"], measures=[target_metric], filters=filters).sort_values("Kỳ").reset_index(drop=True)
    hist["ds"] = pd.to_datetime(hist["Kỳ"] + "-01")
    hist = hist.sort_values("ds").reset_index(drop=True)
    y = hist[target_metric].astype(float).values
    n = len(y)

    def _calc_metrics(y_true: np.ndarray, y_pred: np.ndarray) -> dict[str, float]:
        mask = np.isfinite(y_true) & np.isfinite(y_pred)
        yt, yp = y_true[mask], y_pred[mask]
        if len(yt) == 0:
            return {"R2": 0.0, "MAE": 0.0, "RMSE": 0.0, "MAPE": 0.0}
        err = yt - yp
        mae = float(np.mean(np.abs(err)))
        rmse = float(np.sqrt(np.mean(err ** 2)))
        ss_res = float(np.sum(err ** 2))
        ss_tot = float(np.sum((yt - np.mean(yt)) ** 2))
        r2 = float(1.0 - ss_res / ss_tot) if ss_tot > 0 else 1.0
        mape = float(np.nanmean(np.abs(err / np.where(yt == 0, np.nan, yt))) * 100)
        if np.isnan(mape):
            mape = 0.0
        return {"R2": r2, "MAE": mae, "RMSE": rmse, "MAPE": mape}

    if n == 0:
        empty_df = pd.DataFrame(columns=[
            "Kỳ dự báo", "Holt-Winters (statsmodels)",
            "Gradient Boosting (scikit-learn)", "Dự báo kết hợp (Ensemble)"
        ])
        empty_m = {"R2": 0.0, "MAE": 0.0, "RMSE": 0.0, "MAPE": 0.0}
        return empty_df, {
            "hw_metrics": empty_m,
            "gbr_metrics": empty_m,
            "best_model": "Chưa đủ dữ liệu",
            "best_reason": "Bộ lọc hiện tại không có dữ liệu lịch sử.",
            "hist_df": pd.DataFrame(columns=["Kỳ", "Thực tế"]),
        }

    last_date = hist["ds"].iloc[-1]
    future_dates = pd.date_range(last_date + pd.offsets.MonthBegin(1), periods=12, freq="MS")
    future_ky = [d.strftime("%Y-%m") for d in future_dates]

    if n >= 24:
        hw_model = ExponentialSmoothing(
            y, trend="add", seasonal="add", seasonal_periods=12, initialization_method="estimated"
        ).fit(optimized=True)
        hw_pred = hw_model.forecast(12)
        hw_fitted = hw_model.fittedvalues
    elif n >= 2:
        hw_model = ExponentialSmoothing(y, trend="add", seasonal=None).fit(optimized=True)
        hw_pred = hw_model.forecast(12)
        hw_fitted = hw_model.fittedvalues
    else:
        hw_pred = np.repeat(y[0], 12)
        hw_fitted = y.copy()

    hw_metrics = _calc_metrics(y, hw_fitted)

    def _make_features(idx_arr: np.ndarray, month_arr: np.ndarray) -> np.ndarray:
        return np.column_stack([
            idx_arr,
            np.sin(2 * np.pi * month_arr / 12.0),
            np.cos(2 * np.pi * month_arr / 12.0),
            np.sin(4 * np.pi * month_arr / 12.0),
            np.cos(4 * np.pi * month_arr / 12.0),
        ])

    X_train = _make_features(np.arange(n), hist["ds"].dt.month.values)
    gbr = GradientBoostingRegressor(n_estimators=150, max_depth=3, learning_rate=0.05, random_state=42)
    gbr.fit(X_train, y)
    gbr_fitted = gbr.predict(X_train)
    gbr_metrics = _calc_metrics(y, gbr_fitted)

    X_future = _make_features(np.arange(n, n + 12), future_dates.month.values)
    gbr_pred = gbr.predict(X_future)

    if gbr_metrics["RMSE"] < hw_metrics["RMSE"] and gbr_metrics["R2"] >= hw_metrics["R2"]:
        best_model = "Gradient Boosting (scikit-learn)"
        best_reason = (
            f"Gradient Boosting đạt độ phù hợp cao hơn (R² = {gbr_metrics['R2']:.3f} so với {hw_metrics['R2']:.3f}) "
            f"và sai số thấp hơn (RMSE = {gbr_metrics['RMSE']:,.0f}, MAPE = {gbr_metrics['MAPE']:.2f}%), "
            f"bắt tốt các biến động phi tuyến theo chu kỳ tháng."
        )
    elif hw_metrics["RMSE"] <= gbr_metrics["RMSE"]:
        best_model = "Holt-Winters (statsmodels)"
        best_reason = (
            f"Holt-Winters có sai số dự báo chuỗi thời gian thấp hơn (RMSE = {hw_metrics['RMSE']:,.0f}, "
            f"MAPE = {hw_metrics['MAPE']:.2f}%), phù hợp để tách bạch rõ thành phần xu hướng (Trend) và mùa vụ (Seasonality)."
        )
    else:
        best_model = "Dự báo kết hợp (Ensemble 50/50)"
        best_reason = (
            "Hai mô hình cho kết quả bám sát nhau trên các tiêu chí R², MAE và RMSE; "
            "kết hợp trung bình (Ensemble) giúp giảm phương sai và hạn chế rủi ro lệch dự báo."
        )

    ensemble_pred = 0.5 * hw_pred + 0.5 * gbr_pred

    forecast_df = pd.DataFrame({
        "Kỳ dự báo": future_ky,
        "Holt-Winters (statsmodels)": hw_pred,
        "Gradient Boosting (scikit-learn)": gbr_pred,
        "Dự báo kết hợp (Ensemble)": ensemble_pred,
    })

    metrics = {
        "hw_metrics": hw_metrics,
        "gbr_metrics": gbr_metrics,
        "best_model": best_model,
        "best_reason": best_reason,
        "hist_df": hist[["Kỳ", target_metric]].rename(columns={target_metric: "Thực tế"}),
    }
    return forecast_df, metrics


# ----------------------------------------------------------------------------
# HÀM MAIN(): CHẠY ĐỘC LẬP ĐỂ LỌC RAW DATA & KIỂM TRA 18 MEASURE
# ----------------------------------------------------------------------------
def main(data_dir: str | Path = DEFAULT_DATA_DIR) -> None:
    print("=== BƯỚC 1: LỌC RAW DATA CSV & XUẤT 2 FILE SẠCH / BỊ LOẠI ===")
    clean_tables, rejected_tables, stats = load_tables(data_dir, force_rebuild=True)
    print(f"Đơn hàng thô: {stats['raw_orders']:,} | Hợp lệ: {stats['clean_orders']:,} | Bị loại: {stats['rejected_orders']:,}")
    print(f"Đã xuất: {CLEAN_EXPORT_NAME} và {REJECTED_EXPORT_NAME}")

    issues = validate_tables(clean_tables)
    errors = [i for i in issues if i.level == "LỖI"]
    if errors:
        for e in errors:
            print("  ", e)
        raise SystemExit("Dừng do dữ liệu sau lọc vẫn còn lỗi.")

    print("\n=== BƯỚC 2: ĐỐI CHIẾU 18 MEASURE VỚI BASELINE POWER PIVOT ===")
    model = SalesModel(clean_tables)
    print(reconcile(model).to_string(index=False))


if __name__ == "__main__":
    main()
