"""
app.py - Giao diện web Sales Analytics Nhóm 8 (Mô hình AAA 4 cấp & Raw Data CSV).
Chạy:   streamlit run app.py  (hoặc chạy trọn gói qua: python run_report.py --web)
"""
from datetime import datetime
import hashlib
import io
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from measures_engine import (
    BY_NAME,
    CLEAN_EXPORT_NAME,
    DEFAULT_DATA_DIR,
    MEASURES,
    RAW_FILES,
    REJECTED_EXPORT_NAME,
    ROLE_DISPLAY,
    DataEditor,
    SalesModel,
    Scenario,
    authenticate_user,
    build_all_pivots,
    build_report_matrix,
    compare_what_if,
    forecast_next_12_months,
    format_value,
    get_default_users,
    get_role_matrix_df,
    load_tables,
    pivot,
    process_uploaded_raw_data,
    reconcile,
    trace_items,
)

# Bảng màu chủ đạo: Xanh dương / Xanh biển & Cam (không dùng đỏ gắt)
NAVY = "#154c79"
TEAL = "#0e7490"
ORANGE = "#ea580c"
AMBER = "#f59e0b"
SOFT_ORANGE = "#fb923c"

FMT = {m.name: m.fmt for m in MEASURES}
GROUP_LABELS = {
    "core": "Nhóm 1: 6 KPI Chính Toàn Bài",
    "growth": "Nhóm 2: 6 KPI Tăng Trưởng & Sản Lượng",
    "promo_ret": "Nhóm 3: 6 KPI Khuyến Mãi & Hoàn Trả",
    "base": "Chỉ số nền tảng trung gian",
}


# ----------------------------------------------------------------------------
# CSS TÙY CHỈNH: TÔNG XANH BIỂN - CAM & KHUNG NỔI BẬT CHO 7 SLICER
# ----------------------------------------------------------------------------
def inject_custom_css() -> None:
    st.markdown(
        f"""
        <style>
        /* Làm nổi bật khung Slicer ở Sidebar */
        section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
            border: 2px solid {NAVY} !important;
            border-radius: 8px !important;
            background-color: #f8fafc !important;
        }}
        section[data-testid="stSidebar"] label[data-testid="stWidgetLabel"] p {{
            font-weight: 700 !important;
            color: {NAVY} !important;
            font-size: 14px !important;
        }}
        /* Đổi màu tag đã chọn trong Multiselect sang Cam ấm */
        span[data-baseweb="tag"] {{
            background-color: {ORANGE} !important;
            color: white !important;
        }}
        /* Thẻ KPI viền xanh - cam hài hòa */
        div[data-testid="stMetric"] {{
            background-color: #ffffff;
            border: 1px solid #cbd5e1;
            border-left: 4px solid {ORANGE};
            padding: 10px 14px;
            border-radius: 8px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        }}
        div[data-testid="stMetricLabel"] p {{
            font-weight: 700 !important;
            color: {NAVY} !important;
        }}
        /* Tab đang chọn viền cam */
        button[data-baseweb="tab"][aria-selected="true"] {{
            color: {ORANGE} !important;
            border-bottom-color: {ORANGE} !important;
            font-weight: 700 !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# ----------------------------------------------------------------------------
# CÁC HÀM XUẤT FILE EXCEL / WORD (.DOCX) / PDF & VẼ BIỂU ĐỒ
# ----------------------------------------------------------------------------
def tables_to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    return buf.getvalue()


def pivots_to_word_bytes(pivots: dict[str, pd.DataFrame]) -> bytes:
    from docx import Document

    doc = Document()
    doc.add_heading("BÁO CÁO TỔNG HỢP 10 PIVOT TABLE - SALES ANALYTICS NHÓM 8", level=1)
    for name, df in pivots.items():
        doc.add_heading(name, level=2)
        out = df.copy()
        for c in out.columns:
            if c in FMT:
                out[c] = out[c].map(lambda v, f=FMT[c]: format_value(v, f))
        table = doc.add_table(rows=1, cols=len(out.columns))
        table.style = "Table Grid"
        for idx, col_name in enumerate(out.columns):
            table.rows[0].cells[idx].text = str(col_name)
        for _, row in out.iterrows():
            cells = table.add_row().cells
            for idx, val in enumerate(row):
                cells[idx].text = "" if pd.isna(val) else str(val)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def pivots_to_pdf_bytes(pivots: dict[str, pd.DataFrame]) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    elements = [Paragraph("BAO CAO 10 PIVOT TABLE - SALES ANALYTICS NHOM 8", styles["Title"]), Spacer(1, 12)]

    for name, df in pivots.items():
        elements.append(Paragraph(name, styles["Heading2"]))
        out = df.copy()
        for c in out.columns:
            if c in FMT:
                out[c] = out[c].map(lambda v, f=FMT[c]: format_value(v, f))
        data = [list(out.columns)] + out.astype(str).values.tolist()
        tbl = Table(data, repeatRows=1)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f6f9")]),
        ]))
        elements.extend([tbl, Spacer(1, 14)])
    doc.build(elements)
    return buf.getvalue()


def show_table(df: pd.DataFrame) -> None:
    out = df.copy()
    for c in out.columns:
        if c in FMT:
            out[c] = out[c].map(lambda v, f=FMT[c]: format_value(v, f))
    st.dataframe(out, use_container_width=True, hide_index=True)


def chart_monthly_revenue_and_units(df_month: pd.DataFrame) -> go.Figure:
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=df_month["Kỳ"],
        y=df_month["Doanh thu thuần"],
        name="Doanh thu thuần",
        marker_color=NAVY,
        yaxis="y1",
    ))
    fig.add_trace(go.Scatter(
        x=df_month["Kỳ"],
        y=df_month["Số lượng bán"],
        name="Số lượng bán",
        mode="lines+markers",
        line=dict(color=ORANGE, width=2.2),
        yaxis="y2",
    ))
    fig.update_layout(
        height=310,
        margin=dict(l=10, r=15, t=20, b=10),
        plot_bgcolor="white",
        paper_bgcolor="white",
        legend=dict(orientation="h", y=1.12, x=0),
        xaxis=dict(type="category", tickangle=-90, tickfont=dict(size=10), showgrid=False),
        yaxis=dict(title="Doanh thu thuần", tickformat=",.0f", gridcolor="#eaeaea"),
        yaxis2=dict(title="Số lượng bán", tickformat=",.0f", overlaying="y", side="right", showgrid=False),
    )
    return fig


def chart_yoy_dual(df_year: pd.DataFrame) -> go.Figure:
    df_g = df_year.dropna(subset=["Tăng trưởng theo năm"]).copy()
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=df_g["Năm"].astype(str),
        y=df_g["Tăng trưởng theo năm"],
        name="Tăng trưởng Doanh thu YoY",
        marker_color=NAVY,
        text=[f"{v * 100:+.1f}%" for v in df_g["Tăng trưởng theo năm"]],
        textposition="outside",
    ))
    fig.add_trace(go.Bar(
        x=df_g["Năm"].astype(str),
        y=df_g["Tăng trưởng lợi nhuận YoY"],
        name="Tăng trưởng Lợi nhuận YoY",
        marker_color=ORANGE,
        text=[f"{v * 100:+.1f}%" for v in df_g["Tăng trưởng lợi nhuận YoY"]],
        textposition="outside",
    ))
    fig.update_layout(
        barmode="group",
        height=300,
        margin=dict(l=10, r=15, t=25, b=10),
        plot_bgcolor="white",
        paper_bgcolor="white",
        legend=dict(orientation="h", y=1.12, x=0),
        xaxis=dict(type="category", showgrid=False),
        yaxis=dict(tickformat=".1%", gridcolor="#eaeaea", zeroline=True, zerolinecolor="#888888"),
    )
    return fig


def chart_promo_profit(df_promo: pd.DataFrame) -> go.Figure:
    df_p = df_promo.sort_values("Lợi nhuận gộp", ascending=True).copy()
    colors = [ORANGE if v < 0 else NAVY for v in df_p["Lợi nhuận gộp"]]
    fig = go.Figure(go.Bar(
        x=df_p["Lợi nhuận gộp"],
        y=df_p["loai_khuyen_mai"],
        orientation="h",
        marker_color=colors,
        width=0.48,
        text=[f"{v:,.0f}" for v in df_p["Lợi nhuận gộp"]],
        textposition="outside",
    ))
    xmin = float(df_p["Lợi nhuận gộp"].min()) if not df_p.empty else 0
    xmax = float(df_p["Lợi nhuận gộp"].max()) if not df_p.empty else 0
    fig.update_xaxes(tickformat=",.0f", gridcolor="#eaeaea", zeroline=True, zerolinecolor="#888888",
                     range=[min(xmin * 1.28, -1), max(xmax * 1.22, 1)])
    fig.update_yaxes(showgrid=False)
    fig.update_layout(height=250, margin=dict(l=10, r=20, t=10, b=10), plot_bgcolor="white", paper_bgcolor="white", showlegend=False)
    return fig


def chart_returns_reason(df_ret: pd.DataFrame) -> go.Figure:
    df_r = df_ret.sort_values("Tiền hoàn trả", ascending=True).copy()
    fig = go.Figure(go.Bar(
        x=df_r["Tiền hoàn trả"],
        y=df_r["ly_do_tra"],
        orientation="h",
        marker_color=TEAL,
        width=0.5,
        text=[f"{v:,.0f}" for v in df_r["Tiền hoàn trả"]],
        textposition="outside",
    ))
    xmax = float(df_r["Tiền hoàn trả"].max()) if not df_r.empty else 0
    fig.update_xaxes(tickformat=",.0f", gridcolor="#eaeaea", range=[0, xmax * 1.22 if xmax else 1])
    fig.update_yaxes(showgrid=False)
    fig.update_layout(height=260, margin=dict(l=10, r=20, t=10, b=10), plot_bgcolor="white", paper_bgcolor="white", showlegend=False)
    return fig


def build_dax_python_comparison_df(model: SalesModel) -> pd.DataFrame:
    rec_df = reconcile(model)
    rec_map = {row["Measure"]: row for _, row in rec_df.iterrows()}
    tot_row = pivot(model, rows=[]).iloc[0]

    rows = []
    for m in MEASURES:
        py_val = tot_row[m.name]
        if m.name in rec_map:
            r = rec_map[m.name]
            diff_val = r["Chênh lệch"]
            pp_disp = format_value(r["Power Pivot (Baseline)"], m.fmt)
            py_disp = format_value(py_val, m.fmt)
            diff_disp = f"{diff_val:+,.4f}" if m.fmt == "pct" else f"{diff_val:+,.0f}"
            status = r["Khớp"]
        else:
            pp_disp = "Theo ngữ cảnh năm (HASONEVALUE)"
            py_disp = "" if pd.isna(py_val) else format_value(py_val, m.fmt)
            diff_disp = ""
            status = "Kiểm theo năm"

        rows.append({
            "STT": m.no,
            "Measure": m.name,
            "Phân nhóm": GROUP_LABELS.get(m.group, m.group),
            "Power Pivot (Baseline)": pp_disp,
            "Python (Từ Raw CSV)": py_disp,
            "Chênh lệch": diff_disp,
            "Đối chiếu": status,
            "Công thức DAX chuẩn": m.dax,
        })
    return pd.DataFrame(rows)


@st.cache_resource(show_spinner="Đang đọc Raw Data CSV, lọc sạch & tạo 2 file Clean / Rejected...")
def _load_raw(data_dir: str):
    return load_tables(data_dir)


@st.cache_resource(show_spinner="Đang dựng mô hình Star Schema 8 bảng...")
def _build_model(version: int, source_tag: str, _tables):
    return SalesModel(_tables, Scenario())


# ----------------------------------------------------------------------------
# MÀN HÌNH ĐĂNG NHẬP 4 CẤP (AAA: AUTHENTICATION -> AUTHORIZATION -> ACCOUNTING)
# ----------------------------------------------------------------------------
def _record_access_log(username: str, role: str, action: str, status: str) -> None:
    if "access_logs" not in st.session_state:
        st.session_state.access_logs = []
    st.session_state.access_logs.insert(0, {
        "Thời gian": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Tài khoản": username,
        "Vai trò (Role)": role,
        "Hành động": action,
        "Trạng thái": status,
    })


def render_login_gate() -> None:
    """Giao diện đầu tiên: Khung thoại đăng nhập bao gồm cả 4 cấp bậc."""
    st.markdown(
        f"""
        <div style="background: linear-gradient(90deg, {NAVY} 0%, {TEAL} 65%, {ORANGE} 100%);
                    color: white; padding: 22px 28px; border-radius: 12px; margin-bottom: 22px; text-align: center;">
            <div style="font-size: 28px; font-weight: 800; letter-spacing: 0.5px;">SALES ANALYTICS NHÓM 8</div>
            <div style="font-size: 14px; opacity: 0.95; margin-top: 4px;">
                Hệ thống Phân tích & Dự báo Doanh thu • Mô hình Bảo mật AAA & Phân quyền 4 Cấp (RBAC)
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, col_mid, _ = st.columns([1.1, 1.4, 1.1])
    with col_mid:
        with st.container(border=True):
            st.subheader("🔐 Đăng nhập Hệ thống (4 Cấp Người Dùng)")
            st.caption("Chuỗi xác thực: Authentication (Danh tính) → Authorization (Phân quyền) → Accounting (Nhật ký)")

            with st.form("login_form"):
                username = st.text_input("Tên tài khoản", placeholder="Ví dụ: staff01, leader01, director01, admin01")
                password = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu...")
                submitted = st.form_submit_button("Đăng nhập vào Dashboard", type="primary", use_container_width=True)

                if submitted:
                    ok, msg, user_info = authenticate_user(st.session_state.users_db, username, password)
                    if ok and user_info:
                        st.session_state.current_user = user_info
                        _record_access_log(user_info["username"], user_info["role"], "Đăng nhập hệ thống", "Thành công")
                        st.rerun()
                    else:
                        _record_access_log(username or "(trống)", "unknown", "Thử đăng nhập", f"Thất bại: {msg}")
                        st.error(msg)

            with st.expander("📋 Danh sách tài khoản mẫu 4 cấp bậc (Click để xem nhanh)"):
                sample_df = pd.DataFrame([
                    {"Cấp độ": "1. Staff", "Tài khoản": "staff01 / staff02 / staff03", "Mật khẩu": "123456", "Phạm vi": "Cá nhân (Central / East / West)"},
                    {"Cấp độ": "2. Leader", "Tài khoản": "leader01", "Mật khẩu": "123456", "Phạm vi": "Nhóm khu vực (Central + East)"},
                    {"Cấp độ": "3. Director", "Tài khoản": "director01", "Mật khẩu": "123456", "Phạm vi": "Toàn công ty (All Regions)"},
                    {"Cấp độ": "4. SysAdmin", "Tài khoản": "admin01", "Mật khẩu": "admin123", "Phạm vi": "Quản trị hệ thống, User & Audit Log"},
                ])
                st.dataframe(sample_df, use_container_width=True, hide_index=True)


# ----------------------------------------------------------------------------
# GIAO DIỆN DÀNH RIÊNG CHO SYSADMIN (CẤP 4)
# ----------------------------------------------------------------------------
def render_sysadmin_workspace(user: dict, etl_stats: dict) -> None:
    st.subheader("🛡️ Bảng điều khiển Quản trị Hệ thống & Phân quyền (SysAdmin)")
    st.caption("Phạm vi kỹ thuật: Quản lý tài khoản 4 cấp, Ma trận RBAC, Giám sát đồng bộ Raw CSV và Nhật ký truy cập (Accounting).")

    users_db = st.session_state.users_db
    active_cnt = sum(1 for u in users_db.values() if u.get("active", True))
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Tài khoản hoạt động", f"{active_cnt}/{len(users_db)} Users")
    k2.metric("Trạng thái đồng bộ CSV", "Sẵn sàng (7/7 bảng)")
    k3.metric("Bản ghi sạch / Bị loại", f"{etl_stats['clean_orders']:,} / {etl_stats['rejected_orders']:,}")
    k4.metric("Sự kiện Audit Log", f"{len(st.session_state.access_logs):,} lượt")

    t_users, t_rbac, t_logs = st.tabs([
        "1. Quản lý Tài khoản & Gán quyền",
        "2. Ma trận Phân quyền (Role Matrix)",
        "3. Lịch sử Truy cập & Bảo mật (Audit Logs)",
    ])

    with t_users:
        c_list, c_form = st.columns([3, 2])
        with c_list:
            st.markdown("**Danh sách tài khoản hệ thống**")
            u_rows = []
            for uname, info in users_db.items():
                u_rows.append({
                    "Tài khoản": uname,
                    "Họ tên": info["full_name"],
                    "Vai trò (Role)": info["role"],
                    "Phòng ban / Nhóm": info["team"],
                    "Vùng dữ liệu": ", ".join(info["assigned_regions"]),
                    "Trạng thái": "🟢 Hoạt động" if info.get("active", True) else "🔒 Đã khóa",
                })
            st.dataframe(pd.DataFrame(u_rows), use_container_width=True, hide_index=True)

        with c_form:
            st.markdown("**Tạo mới / Cập nhật quyền & Khóa tài khoản**")
            with st.form("sysadmin_user_form"):
                new_u = st.text_input("Tên đăng nhập (username)")
                new_name = st.text_input("Họ và tên")
                new_pw = st.text_input("Mật khẩu khởi tạo", type="password", value="123456")
                new_role = st.selectbox("Gán vai trò (Role)", ["staff", "leader", "director", "sysAdmin"])
                new_regions = st.multiselect("Phạm vi vùng dữ liệu", ["Central", "East", "West"], default=["Central"])
                is_active = st.checkbox("Kích hoạt tài khoản (bỏ tick để khóa)", value=True)
                if st.form_submit_button("Lưu cấu hình tài khoản", type="primary"):
                    if not new_u.strip():
                        st.error("Vui lòng nhập tên đăng nhập.")
                    else:
                        uname_clean = new_u.strip()
                        pw_hash = (
                            users_db[uname_clean]["password_hash"]
                            if (uname_clean in users_db and not new_pw)
                            else hashlib.sha256(new_pw.encode("utf-8")).hexdigest()
                        )
                        users_db[uname_clean] = {
                            "password_hash": pw_hash,
                            "full_name": new_name.strip() or uname_clean,
                            "role": new_role,
                            "team": f"Nhóm {', '.join(new_regions)}" if new_regions else "Hệ thống",
                            "assigned_regions": new_regions or ["Central"],
                            "monthly_target": 40_000_000.0,
                            "commission_rate": 0.02 if new_role == "staff" else 0.01,
                            "active": is_active,
                        }
                        _record_access_log(user["username"], "sysAdmin", f"Cập nhật user '{uname_clean}' -> {new_role} (active={is_active})", "Thành công")
                        st.success(f"Đã lưu tài khoản '{uname_clean}'!")
                        st.rerun()

    with t_rbac:
        st.markdown("**Ma trận phân quyền theo vai trò (Role-Based Access Control - RBAC)**")
        st.dataframe(get_role_matrix_df(), use_container_width=True, hide_index=True)

    with t_logs:
        st.markdown("**Nhật ký truy cập & Giám sát hệ thống (AAA Accounting)**")
        logs_df = pd.DataFrame(st.session_state.access_logs)
        st.dataframe(logs_df, use_container_width=True, hide_index=True)
        st.download_button(
            "Xuất Audit Logs ra CSV",
            logs_df.to_csv(index=False).encode("utf-8-sig"),
            "Audit_Logs_Nhom08.csv",
        )


# ----------------------------------------------------------------------------
# HÀM MAIN(): GIAO DIỆN CHÍNH 4 CẤP + 7 TAB + KHỐI CỐ ĐỊNH TRÊN CÙNG & BÊN TRÁI
# ----------------------------------------------------------------------------
def main() -> None:
    st.set_page_config(page_title="Sales Analytics Nhóm 8", layout="wide")
    inject_custom_css()

    if "users_db" not in st.session_state:
        st.session_state.users_db = get_default_users()
    if "access_logs" not in st.session_state:
        st.session_state.access_logs = []

    if "current_user" not in st.session_state or st.session_state.current_user is None:
        render_login_gate()
        return

    user = st.session_state.current_user
    role = user["role"]

    # ==========================================================================
    # CỘT BÊN TRÁI (SIDEBAR): THÔNG TIN TÀI KHOẢN + NGUỒN RAW DATA + 7 SLICER
    # ==========================================================================
    st.sidebar.markdown(
        f"""
        <div style="background:{NAVY}; color:white; padding:12px 14px; border-radius:8px; margin-bottom:10px;">
            <div style="font-size:12px; opacity:0.85;">ĐANG ĐĂNG NHẬP</div>
            <div style="font-size:16px; font-weight:700;">{user['full_name']}</div>
            <div style="font-size:12px; color:#fdba74; font-weight:600;">{ROLE_DISPLAY[role]}</div>
            <div style="font-size:11px; opacity:0.9; margin-top:2px;">Phạm vi: {', '.join(user['assigned_regions'])}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.sidebar.button("🚪 Đăng xuất / Đổi tài khoản", use_container_width=True):
        _record_access_log(user["username"], role, "Đăng xuất", "Thành công")
        st.session_state.current_user = None
        st.rerun()

    st.sidebar.divider()
    st.sidebar.markdown("### Nguồn dữ liệu thô (Raw CSV)")

    source_mode = st.sidebar.radio(
        "Chế độ nạp dữ liệu",
        ["📁 Dùng thư mục có sẵn", "📤 Tải lên 7 file CSV mới"],
        horizontal=False,
    )

    data_dir = DEFAULT_DATA_DIR
    if source_mode == "📤 Tải lên 7 file CSV mới":
        expected_files = list(RAW_FILES.values())
        st.sidebar.caption(
            "Chọn cùng lúc **7 file CSV** đúng tên chuẩn:\n"
            + ", ".join(f"`{f}`" for f in expected_files)
        )
        uploaded_files = st.sidebar.file_uploader(
            "Kéo thả hoặc chọn đủ 7 file CSV",
            type=["csv"],
            accept_multiple_files=True,
            key="raw_csv_uploader",
        )

        uploaded_map = {f.name: f for f in (uploaded_files or [])}
        missing_files = [f for f in expected_files if f not in uploaded_map]

        if not uploaded_files:
            st.info("👈 Vui lòng tải lên đủ **7 file CSV thô** ở thanh công cụ bên trái để bắt đầu phân tích.")
            return

        if missing_files:
            st.sidebar.error(f"Còn thiếu **{len(missing_files)}/7** file: {', '.join(missing_files)}")
            st.warning(f"Hệ thống đang chờ đủ 7 file CSV chuẩn. Còn thiếu: **{', '.join(missing_files)}**")
            return

        upload_sig = tuple(sorted((f, uploaded_map[f].size) for f in expected_files))
        try:
            if st.session_state.get("upload_sig") != upload_sig:
                with st.spinner("Đang kiểm tra định dạng, lọc sạch & chuẩn hóa 7 file CSV tải lên..."):
                    clean_tables, rejected_tables, etl_stats = process_uploaded_raw_data(uploaded_map)
                st.session_state.uploaded_etl = (clean_tables, rejected_tables, etl_stats)
                st.session_state.upload_sig = upload_sig
                st.session_state.editor = DataEditor(clean_tables)
                st.session_state.data_source_id = f"upload_{upload_sig}"
            else:
                clean_tables, rejected_tables, etl_stats = st.session_state.uploaded_etl

            st.sidebar.success("✅ Đã nạp & chuẩn hóa đủ 7/7 file CSV!")
        except Exception as e:  # noqa: BLE001
            st.error(f"Lỗi cấu trúc dữ liệu trong file tải lên: {e}")
            return
    else:
        data_dir = st.sidebar.text_input("Thư mục chứa 7 file CSV thô", DEFAULT_DATA_DIR)
        try:
            clean_tables, rejected_tables, etl_stats = _load_raw(data_dir)
        except Exception as e:  # noqa: BLE001
            st.error(f"Không đọc được dữ liệu thô: {e}")
            return

        if "editor" not in st.session_state or st.session_state.get("data_source_id") != data_dir:
            st.session_state.editor = DataEditor(clean_tables)
            st.session_state.data_source_id = data_dir

    editor: DataEditor = st.session_state.editor

    if role == "sysAdmin":
        render_sysadmin_workspace(user, etl_stats)
        return

    model = _build_model(len(editor.log), str(st.session_state.get("data_source_id", "")), editor.tables)
    dv = model.dimension_values

    st.sidebar.divider()
    st.sidebar.markdown(
        f"<div style='background:{ORANGE}; color:white; padding:8px 12px; border-radius:6px; "
        f"font-weight:700; font-size:15px; margin-bottom:10px;'>🎛️ BỘ LỌC DỮ LIỆU (7 SLICER)</div>",
        unsafe_allow_html=True,
    )

    slicer_keys = [
        "slicer_years",
        "slicer_quarters",
        "slicer_months",
        "slicer_weeks",
        "slicer_cat",
        "slicer_region",
        "slicer_channel",
    ]

    def _reset_slicers() -> None:
        for k in slicer_keys:
            if k in st.session_state:
                st.session_state[k] = []

    st.sidebar.button("🔄 Reset toàn bộ bộ lọc", on_click=_reset_slicers, use_container_width=True)

    sel_years = st.sidebar.multiselect(
        "1. Năm (Year)",
        dv["Năm"],
        key="slicer_years",
        placeholder=f"Tất cả các năm ({model.date_min_year}–{model.date_max_year})",
    )
    avail_quarters, _, _ = model.get_time_options(sel_years)
    sel_quarters = st.sidebar.multiselect(
        "2. Quý (Quarter)",
        avail_quarters,
        key="slicer_quarters",
        placeholder="Tất cả các quý (Q1–Q4)",
    )
    _, avail_months, _ = model.get_time_options(sel_years, sel_quarters)
    sel_months = st.sidebar.multiselect(
        "3. Tháng (Month)",
        avail_months,
        key="slicer_months",
        format_func=lambda m: f"Tháng {m}",
        placeholder="Tất cả các tháng (Tháng 1–12)",
    )
    _, _, avail_weeks = model.get_time_options(sel_years, sel_quarters, sel_months)
    week_start = model.dim_date.drop_duplicates("Kỳ tuần").set_index("Kỳ tuần")["Tuần bắt đầu"]
    sel_weeks = st.sidebar.multiselect(
        "4. Kỳ tuần (Week)",
        avail_weeks,
        key="slicer_weeks",
        format_func=lambda w: f"{w} (từ {week_start[w]:%d/%m})",
        placeholder="Tất cả các tuần",
    )
    sel_cat = st.sidebar.multiselect(
        "5. Danh mục sản phẩm (Category)",
        dv["category"],
        key="slicer_cat",
        placeholder=f"Tất cả danh mục ({len(dv['category'])} nhóm hàng)",
    )

    allowed_regions = user["assigned_regions"]
    if role == "staff":
        sel_region = allowed_regions
        st.sidebar.info(f"6. Vùng miền phụ trách (Cố định theo Staff): **{', '.join(allowed_regions)}**")
    else:
        avail_regions = [r for r in dv["vung_mien"] if r in allowed_regions]
        sel_region = st.sidebar.multiselect(
            "6. Vùng miền (Region)",
            avail_regions,
            key="slicer_region",
            placeholder=f"Phạm vi được cấp ({', '.join(avail_regions)})",
        )
        if not sel_region:
            sel_region = avail_regions

    sel_channel = st.sidebar.multiselect(
        "7. Kênh bán hàng (Channel Group)",
        dv["channel_group"],
        key="slicer_channel",
        placeholder=f"Tất cả kênh bán ({len(dv['channel_group'])} kênh)",
    )

    raw_filters = {
        "Năm": sel_years,
        "Quý": sel_quarters,
        "Tháng": sel_months,
        "Kỳ tuần": sel_weeks,
        "category": sel_cat,
        "vung_mien": sel_region,
        "channel_group": sel_channel,
    }
    filters = {k: v for k, v in raw_filters.items() if v}

    with st.sidebar.expander("Trạng thái lọc Raw Data -> 2 file"):
        st.write(f"- Đơn thô (`orders.csv`): **{etl_stats['raw_orders']:,}**")
        st.write(f"- Đơn hợp lệ giữ lại: **{etl_stats['clean_orders']:,}**")
        st.write(f"- Đơn bị loại (`cancelled/created`): **{etl_stats['rejected_orders']:,}**")
        st.caption(f"Đã xuất `{CLEAN_EXPORT_NAME}` và `{REJECTED_EXPORT_NAME}`.")

    # ==========================================================================
    # HÀNG TRÊN CÙNG (TOP HEADER): TÊN "Sales Analytics Nhóm 8" + TÌM KIẾM + CẢNH BÁO
    # ==========================================================================
    core_kpis = [
        "Doanh thu thuần",
        "Doanh thu niêm yết",
        "Lợi nhuận gộp",
        "Biên lợi nhuận",
        "Số đơn",
        "Giá trị đơn trung bình",
    ]
    top_kpi = pivot(model, [], core_kpis + ["Số lượng bán", "Tỷ lệ trả hàng"], filters).iloc[0]

    scope_text = (
        f"Năm {', '.join(map(str, sorted(sel_years)))}"
        if sel_years
        else f"Giai đoạn {model.date_min_year}–{model.date_max_year}"
    )
    st.markdown(
        f"""
        <div style="background: linear-gradient(90deg, {NAVY} 0%, {TEAL} 72%, {ORANGE} 100%);
                    color: white; padding: 14px 20px; border-radius: 10px;
                    display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px;">
            <div>
                <div style="font-size: 25px; font-weight: 800; letter-spacing: 0.5px;">Sales Analytics Nhóm 8</div>
                <div style="font-size: 13px; opacity: 0.94;">
                    Vai trò: <b>{ROLE_DISPLAY[role]}</b> | Phạm vi dữ liệu: <b>{', '.join(sel_region)}</b>
                </div>
            </div>
            <div style="text-align: right; font-size: 14px;">
                <div><b>{scope_text}</b></div>
                <div>{top_kpi['Số đơn']:,.0f} đơn hợp lệ | {top_kpi['Số lượng bán']:,.0f} sản phẩm bán ra</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    hdr_c1, hdr_c2 = st.columns([2, 3])
    with hdr_c1:
        quick_search = st.text_input("🔍 Tìm kiếm nhanh đơn hàng / sản phẩm", placeholder="Nhập mã đơn hoặc tên sản phẩm...")
    with hdr_c2:
        pending_cnt = sum(1 for r in editor.pending_requests if r["Trạng thái"] == "Chờ Leader duyệt")
        alerts = []
        if top_kpi["Biên lợi nhuận"] < 0.10:
            alerts.append(f"⚠️ Biên lợi nhuận hiện tại ({top_kpi['Biên lợi nhuận']*100:.2f}%) dưới ngưỡng mục tiêu 10%.")
        if top_kpi["Tỷ lệ trả hàng"] > 0.035:
            alerts.append(f"⚠️ Tỷ lệ hoàn trả ({top_kpi['Tỷ lệ trả hàng']*100:.2f}%) đang cao.")
        if pending_cnt > 0:
            alerts.append(f"📩 Có **{pending_cnt}** yêu cầu cập nhật từ Staff đang chờ Leader duyệt.")
        if alerts:
            st.warning(" | ".join(alerts))
        else:
            st.success("✅ Các chỉ số KPI đang nằm trong ngưỡng an toàn.")

    if quick_search.strip():
        q_oid = int(quick_search) if quick_search.strip().isdigit() else None
        q_kw = "" if q_oid else quick_search.strip()
        quick_res = trace_items(model, order_id=q_oid, keyword=q_kw, filters=filters, limit=15)
        with st.expander(f"Kết quả tìm kiếm nhanh cho '{quick_search}' ({len(quick_res)} dòng hiển thị)", expanded=True):
            st.dataframe(quick_res, use_container_width=True, hide_index=True)

    top_cards_meta = [
        ("DOANH THU THUẦN (NET SALES)", "Doanh thu thuần", "Sau trừ chiết khấu"),
        ("DOANH THU NIÊM YẾT (LIST SALES)", "Doanh thu niêm yết", "Theo giá gốc trước CK"),
        ("LỢI NHUẬN GỘP (GROSS PROFIT)", "Lợi nhuận gộp", "DT thuần trừ giá vốn"),
        ("BIÊN LỢI NHUẬN GỘP (MARGIN %)", "Biên lợi nhuận", "Lợi nhuận / DT thuần"),
        ("TỔNG ĐƠN HỢP LỆ (VALID ORDERS)", "Số đơn", "Đã lọc bỏ cancelled, created"),
        ("GIÁ TRỊ ĐƠN TRUNG BÌNH (AOV)", "Giá trị đơn trung bình", "DT thuần / Số đơn"),
    ]
    c_top = st.columns(6)
    for col, (title, m_name, sub_txt) in zip(c_top, top_cards_meta):
        col.metric(title, format_value(top_kpi[m_name], FMT[m_name]), help=sub_txt)

    st.divider()

    # ==========================================================================
    # 7 TAB CHỨC NĂNG (ĐIỀU CHỈNH HIỂN THỊ THEO 4 CẤP QUYỀN)
    # ==========================================================================
    tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
        "1. Tổng quan",
        "2. Nhập / Sửa / Xóa & Phê duyệt",
        "3. Report - Data Table",
        "4. Truy vết",
        "5. Đối chiếu Power Pivot - Python - DAX",
        "6. What-if",
        "7. Dự đoán tương lai gần (1 năm)",
    ])

    # ================= TAB 1: TỔNG QUAN =================
    with tab1:
        if role == "staff":
            st.subheader(f"🎯 Hiệu suất Cá nhân: {user['full_name']}")
            target = st.session_state.users_db[user["username"]]["monthly_target"] * 72
            achieved_pct = (top_kpi["Doanh thu thuần"] / target * 100) if target > 0 else 0.0
            est_comm = top_kpi["Doanh thu thuần"] * user["commission_rate"]
            s1, s2, s3 = st.columns(3)
            s1.metric("Doanh số cá nhân phụ trách", format_value(top_kpi["Doanh thu thuần"], "num"))
            s2.metric("% Đạt chỉ tiêu (Target)", f"{achieved_pct:.2f}%", f"Mục tiêu kỳ: {target:,.0f}")
            s3.metric("Hoa hồng dự kiến (2%)", format_value(est_comm, "num"))
            st.divider()

        elif role == "leader":
            st.subheader("👥 Hiệu suất Đội nhóm & So sánh giữa các Nhân viên (Team View)")
            df_staff = pivot(model, ["staff_id", "vung_mien"], ["Doanh thu thuần", "Lợi nhuận gộp", "Biên lợi nhuận", "Số đơn"], filters)
            c_l1, c_l2 = st.columns([3, 2])
            with c_l1:
                show_table(df_staff)
            with c_l2:
                if not df_staff.empty:
                    fig_st = px.bar(
                        df_staff, x="staff_id", y="Doanh thu thuần", color="vung_mien",
                        color_discrete_sequence=[NAVY, ORANGE, TEAL],
                        title="So sánh Doanh số theo từng Nhân viên",
                    )
                    fig_st.update_layout(height=240, margin=dict(l=10, r=10, t=35, b=10), plot_bgcolor="white")
                    st.plotly_chart(fig_st, use_container_width=True)
            st.divider()

        st.subheader("Nhóm 1: Tăng trưởng & Sản lượng (Đánh giá tốc độ mở rộng và hiệu suất)")
        growth_kpis = [
            "Số lượng bán",
            "Giá bán thực tế TB (ASP)",
            "Lợi nhuận TB mỗi đơn",
            "Doanh thu năm trước",
            "Tăng trưởng theo năm",
            "Tăng trưởng lợi nhuận YoY",
        ]
        g_row = pivot(model, [], growth_kpis, filters).iloc[0]
        g_cards = [
            ("SẢN PHẨM BÁN RA (UNITS)", "Số lượng bán", "Tổng sản lượng tiêu thụ"),
            ("GIÁ BÁN THỰC TẾ TB (ASP)", "Giá bán thực tế TB (ASP)", "Doanh thu thuần / Số lượng bán"),
            ("LỢI NHUẬN TB / ĐƠN", "Lợi nhuận TB mỗi đơn", "Lợi nhuận gộp / Số đơn hợp lệ"),
            ("DOANH THU NĂM TRƯỚC (PY)", "Doanh thu năm trước", "Chọn 1 năm ở Slicer để xem cùng kỳ"),
            ("TĂNG TRƯỞNG DOANH THU YoY", "Tăng trưởng theo năm", "Chọn 1 năm ở Slicer để xem % YoY"),
            ("TĂNG TRƯỞNG LỢI NHUẬN YoY", "Tăng trưởng lợi nhuận YoY", "Chọn 1 năm ở Slicer để xem % YoY"),
        ]
        cols_g = st.columns(6)
        for col, (lbl, m_name, tip) in zip(cols_g, g_cards):
            val = g_row[m_name]
            disp = "Chọn 1 năm" if pd.isna(val) else format_value(val, FMT[m_name])
            col.metric(lbl, disp, help=tip)

        df_month = pivot(model, ["Kỳ"], ["Doanh thu thuần", "Số lượng bán", "Biên lợi nhuận"], filters).sort_values("Kỳ")
        df_year = pivot(model, ["Năm"], ["Doanh thu thuần", "Doanh thu năm trước", "Tăng trưởng theo năm", "Tăng trưởng lợi nhuận YoY"], filters).sort_values("Năm")

        c_chart1, c_chart2 = st.columns([3, 2])
        with c_chart1:
            st.markdown("**Xu hướng Doanh thu thuần & Sản lượng bán theo tháng**")
            if not df_month.empty:
                st.plotly_chart(chart_monthly_revenue_and_units(df_month), use_container_width=True)
        with c_chart2:
            st.markdown("**Tăng trưởng Doanh thu & Lợi nhuận qua các năm (YoY %)**")
            if not df_year.empty and df_year["Tăng trưởng theo năm"].notna().any():
                st.plotly_chart(chart_yoy_dual(df_year), use_container_width=True)
            else:
                st.info("Cần chọn từ 2 năm trở lên (hoặc để tất cả các năm) để hiển thị biểu đồ tăng trưởng YoY.")

        st.divider()

        st.subheader("Nhóm 2: Khuyến mãi & Hoàn trả (Chẩn đoán điểm nghẽn & hao hụt lợi nhuận)")
        pr_kpis = [
            "Chiết khấu",
            "Tỷ lệ chiết khấu",
            "Tỷ lệ giảm giá thực",
            "Số lượng trả",
            "Tỷ lệ trả hàng",
            "Tiền hoàn trả",
        ]
        pr_row = pivot(model, [], pr_kpis, filters).iloc[0]
        pr_cards = [
            ("TỔNG TIỀN CHIẾT KHẤU", "Chiết khấu", "Giảm giá ghi trực tiếp trên hóa đơn"),
            ("TỶ LỆ CHIẾT KHẤU HÓA ĐƠN", "Tỷ lệ chiết khấu", "Chiết khấu / Doanh thu gộp"),
            ("TỶ LỆ GIẢM GIÁ THỰC TẾ", "Tỷ lệ giảm giá thực", "(DT niêm yết - DT thuần) / DT niêm yết"),
            ("SỐ LƯỢNG HÀNG BỊ TRẢ", "Số lượng trả", "Tổng sản phẩm khách hoàn lại"),
            ("TỶ LỆ TRẢ HÀNG (%)", "Tỷ lệ trả hàng", "Số lượng trả / Số lượng bán"),
            ("TỔNG TIỀN HOÀN TRẢ", "Tiền hoàn trả", "Thiệt hại tài chính hoàn lại khách"),
        ]
        cols_pr = st.columns(6)
        for col, (lbl, m_name, tip) in zip(cols_pr, pr_cards):
            col.metric(lbl, format_value(pr_row[m_name], FMT[m_name]), help=tip)

        c_pr1, c_pr2 = st.columns(2)
        with c_pr1:
            st.markdown("**Lợi nhuận gộp theo loại khuyến mãi (Cột cam = lỗ)**")
            df_promo = pivot(model, ["loai_khuyen_mai"], ["Lợi nhuận gộp"], filters)
            if not df_promo.empty:
                st.plotly_chart(chart_promo_profit(df_promo), use_container_width=True)
        with c_pr2:
            st.markdown("**Tiền hoàn trả theo từng lý do trả hàng**")
            df_ret = pivot(model, ["ly_do_tra"], ["Tiền hoàn trả"], filters)
            if not df_ret.empty:
                st.plotly_chart(chart_returns_reason(df_ret), use_container_width=True)

        st.divider()

        st.subheader("Hệ thống 10 PivotTable chuẩn & Xuất báo cáo")
        allp = build_all_pivots(model, filters)
        choice = st.selectbox("Chọn bảng Pivot cần xem chi tiết", list(allp.keys()))
        show_table(allp[choice])
        for w in allp[choice].attrs.get("warnings", []):
            st.warning(w)

        if role in ("leader", "director"):
            exp1, exp2, exp3 = st.columns(3)
            exp1.download_button(
                "📥 Xuất 10 PivotTable ra Excel (.xlsx)",
                tables_to_excel_bytes(allp),
                "Sales_10_Pivots_Nhom08.xlsx",
                use_container_width=True,
            )
            exp2.download_button(
                "📥 Xuất 10 PivotTable ra Word (.docx)",
                pivots_to_word_bytes(allp),
                "Sales_10_Pivots_Nhom08.docx",
                use_container_width=True,
            )
            exp3.download_button(
                "📥 Xuất 10 PivotTable ra PDF (.pdf)",
                pivots_to_pdf_bytes(allp),
                "Sales_10_Pivots_Nhom08.pdf",
                use_container_width=True,
            )
        else:
            st.info("🔒 Vai trò **Staff** không có quyền xuất dữ liệu hàng loạt (chỉ Leader/Director được phép xuất Excel/Word/PDF).")

    # ================= TAB 2: NHẬP / SỬA / XÓA & PHÊ DUYỆT LEADER =================
    with tab2:
        if role == "staff":
            st.info("ℹ️ Chế độ **Staff**: Mọi thao tác Thêm/Sửa/Xóa của bạn sẽ được gửi vào **Hàng đợi chờ Leader phê duyệt** trước khi tính vào số liệu chính thức.")
        else:
            st.success("✅ Chế độ **Quản lý (Leader/Director)**: Bạn có quyền phê duyệt đề xuất của Staff và cập nhật trực tiếp dữ liệu.")

        with st.expander(f"📋 Hàng đợi Phê duyệt Cập nhật Dữ liệu ({len(editor.pending_requests)} yêu cầu)", expanded=(len(editor.pending_requests) > 0)):
            if editor.pending_requests:
                req_view = pd.DataFrame([{k: v for k, v in r.items() if k != "payload"} for r in editor.pending_requests])
                st.dataframe(req_view, use_container_width=True, hide_index=True)

                if role in ("leader", "director"):
                    pending_ids = [r["Mã yêu cầu"] for r in editor.pending_requests if r["Trạng thái"] == "Chờ Leader duyệt"]
                    if pending_ids:
                        ap1, ap2, ap3 = st.columns([2, 1, 1])
                        sel_req = ap1.selectbox("Chọn mã yêu cầu cần xử lý", pending_ids)
                        if ap2.button("✅ Phê duyệt & Ghi dữ liệu", type="primary", use_container_width=True):
                            ok, msg = editor.approve_request(sel_req, user["full_name"])
                            if ok:
                                st.success(msg)
                                st.rerun()
                            else:
                                st.error(msg)
                        if ap3.button("❌ Từ chối yêu cầu", use_container_width=True):
                            editor.reject_request(sel_req, user["full_name"])
                            st.warning(f"Đã từ chối {sel_req}.")
                            st.rerun()
            else:
                st.caption("Chưa có yêu cầu đề xuất chỉnh sửa nào từ Staff.")

        T = editor.tables
        t_add, t_upd, t_del = st.tabs(["Thêm dòng hàng", "Sửa dòng hàng", "Xóa dòng hàng"])

        with t_add:
            with st.form("form_add"):
                f1, f2, f3 = st.columns(3)
                oid = f1.number_input("Mã đơn (order_id)", 1, step=1, value=int(T["Orders_Clean"]["order_id"].max()) + 1)
                pid = f2.number_input("Mã sản phẩm (product_id)", 1, step=1, value=int(T["Products_Clean"]["product_id"].iloc[0]))
                qty = f3.number_input("Số lượng", 1, step=1, value=1)

                g1, g2, g3 = st.columns(3)
                price = g1.number_input("Đơn giá bán (unit_price)", 0.0, value=10000.0)
                disc = g2.number_input("Chiết khấu (discount_amount)", 0.0, value=0.0)
                promo = g3.selectbox("Khuyến mãi", sorted(set(T["Promotions_Clean"]["promo_id"].astype(str))))

                st.markdown("*Nếu là đơn hàng mới, điền thêm thông tin đơn:*")
                h1, h2, h3, h4 = st.columns(4)
                odate = h1.date_input(
                    "Ngày đặt",
                    pd.Timestamp("2022-12-31"),
                    min_value=pd.Timestamp(T["DimDate"]["Date"].min()),
                    max_value=pd.Timestamp("2035-12-31"),
                )
                cust = h2.number_input("customer_id", 1, step=1, value=int(T["Orders_Clean"]["customer_id"].iloc[0]))
                zipc = h3.number_input("zip", 0, step=1, value=int(T["Orders_Clean"]["zip"].iloc[0]))
                chan = h4.selectbox("Kênh bán", sorted(T["Orders_Clean"]["channel_group"].astype(str).unique()))

                if st.form_submit_button("Thêm dữ liệu"):
                    exists = oid in set(T["Orders_Clean"]["order_id"])
                    new_order = None if exists else dict(
                        order_date=str(odate),
                        customer_id=int(cust),
                        zip=int(zipc),
                        order_status="delivered",
                        payment_method="credit_card",
                        device_type="mobile",
                        order_source="organic_search",
                        channel_group=chan,
                    )
                    if role == "staff":
                        req_id = editor.submit_pending_request(
                            user["username"], role, "Thêm mới",
                            dict(order_id=int(oid), product_id=int(pid), quantity=int(qty),
                                 unit_price=float(price), discount_amount=float(disc),
                                 promo_id=promo, new_order=new_order),
                            f"Thêm đơn {oid}, SP {pid}, SL {qty}, giá {price:,.0f}",
                        )
                        st.success(f"Đã gửi đề xuất **{req_id}** cho Leader phê duyệt!")
                        st.rerun()
                    else:
                        errs = editor.add_item(int(oid), int(pid), int(qty), float(price), float(disc), promo, new_order, actor=user["full_name"])
                        if errs:
                            st.error("\n".join(map(str, errs)))
                        else:
                            st.success("Đã thêm dòng hàng thành công.")
                            st.rerun()

            st.subheader("Bảng chi tiết các dòng dữ liệu đã thêm (tối đa 25 dòng mới nhất)")
            if not editor.added_rows.empty:
                st.dataframe(editor.added_rows.head(25), use_container_width=True, hide_index=True)
            else:
                st.info("Chưa có dòng dữ liệu nào được thêm mới trong phiên này.")

        with t_upd:
            with st.form("form_upd"):
                u1, u2 = st.columns(2)
                uo = u1.number_input("order_id cần sửa", 1, step=1, key="upd_oid")
                up = u2.number_input("product_id cần sửa", 1, step=1, key="upd_pid")
                v1, v2, v3 = st.columns(3)
                nq = v1.number_input("Số lượng mới (0 = giữ nguyên)", 0, step=1)
                npx = v2.number_input("Đơn giá mới (0 = giữ nguyên)", 0.0)
                nd = v3.number_input("Chiết khấu mới (-1 = giữ nguyên)", -1.0, value=-1.0)
                if st.form_submit_button("Cập nhật"):
                    ch = {
                        k: v
                        for k, v in {
                            "quantity": nq or None,
                            "unit_price": npx or None,
                            "discount_amount": None if nd < 0 else nd,
                        }.items()
                        if v is not None
                    }
                    if role == "staff":
                        req_id = editor.submit_pending_request(
                            user["username"], role, "Cập nhật",
                            dict(where={"order_id": int(uo), "product_id": int(up)}, changes=ch),
                            f"Sửa đơn {uo}, SP {up}: {ch}",
                        )
                        st.success(f"Đã gửi đề xuất sửa **{req_id}** cho Leader phê duyệt!")
                        st.rerun()
                    else:
                        n, errs = editor.update_items({"order_id": int(uo), "product_id": int(up)}, actor=user["full_name"], **ch)
                        if errs:
                            st.error("\n".join(map(str, errs)))
                        else:
                            st.success(f"Đã cập nhật {n} dòng.")
                            st.rerun()

            st.subheader("Đối chiếu dữ liệu đã sửa (tối đa 25 dòng mới nhất)")
            if not editor.updated_before.empty:
                c_old, c_new = st.columns(2)
                with c_old:
                    st.markdown("**1. Bảng dòng dữ liệu CŨ (trước khi sửa)**")
                    st.dataframe(editor.updated_before.head(25), use_container_width=True, hide_index=True)
                with c_new:
                    st.markdown("**2. Bảng dòng dữ liệu MỚI (sau khi sửa)**")
                    st.dataframe(editor.updated_after.head(25), use_container_width=True, hide_index=True)
            else:
                st.info("Chưa có dòng dữ liệu nào được chỉnh sửa trong phiên này.")

        with t_del:
            with st.form("form_del"):
                d1, d2 = st.columns(2)
                do = d1.number_input("order_id cần xóa", 1, step=1, key="del_oid")
                dp = d2.number_input("product_id (0 = xóa cả đơn)", 0, step=1, key="del_pid")
                if st.form_submit_button("Xóa dữ liệu"):
                    cond = {"order_id": int(do)} | ({"product_id": int(dp)} if dp else {})
                    if role == "staff":
                        req_id = editor.submit_pending_request(
                            user["username"], role, "Xóa dòng",
                            dict(where=cond),
                            f"Xóa dữ liệu điều kiện {cond}",
                        )
                        st.success(f"Đã gửi đề xuất xóa **{req_id}** cho Leader phê duyệt!")
                        st.rerun()
                    else:
                        n, errs = editor.delete_items(cond, actor=user["full_name"])
                        if errs:
                            st.error("\n".join(map(str, errs)))
                        else:
                            st.success(f"Đã xóa {n} dòng.")
                            st.rerun()

            if not editor.deleted_rows.empty:
                st.markdown("**Các dòng dữ liệu đã xóa (tối đa 25 dòng mới nhất):**")
                st.dataframe(editor.deleted_rows.head(25), use_container_width=True, hide_index=True)

        if role in ("leader", "director"):
            st.divider()
            st.subheader("🎯 Giao / Điều chỉnh Chỉ tiêu KPI tháng cho Nhân viên (Staff)")
            k_c1, k_c2, k_c3 = st.columns([2, 2, 1])
            staff_accounts = [u for u, info in st.session_state.users_db.items() if info["role"] == "staff"]
            target_staff = k_c1.selectbox("Chọn nhân viên (Staff)", staff_accounts)
            cur_tgt = float(st.session_state.users_db[target_staff]["monthly_target"])
            new_tgt = k_c2.number_input("Chỉ tiêu doanh số tháng mới", 0.0, value=cur_tgt, step=5_000_000.0)
            if k_c3.button("Cập nhật Target", use_container_width=True):
                st.session_state.users_db[target_staff]["monthly_target"] = new_tgt
                _record_access_log(user["username"], role, f"Giao KPI tháng cho {target_staff}: {new_tgt:,.0f}", "Thành công")
                st.success(f"Đã cập nhật chỉ tiêu tháng cho {target_staff} thành {new_tgt:,.0f}!")

        st.divider()
        st.subheader("Lịch sử thay đổi (kèm thời gian thực) & Xuất file")
        if editor.log:
            st.dataframe(pd.DataFrame(editor.log), use_container_width=True, hide_index=True)
        else:
            st.info("Chưa có lịch sử thao tác nào trong phiên làm việc hiện tại.")

        if role in ("leader", "director"):
            b_col1, b_col2 = st.columns(2)
            if b_col1.button("Hoàn tác về dữ liệu sạch ban đầu"):
                st.session_state.editor = DataEditor(clean_tables)
                st.rerun()
            if b_col2.button("Tạo & Lưu file Excel dữ liệu hiện tại"):
                out_path = Path(data_dir).resolve() / "DuLieu_DaSua.xlsx"
                excel_data = tables_to_excel_bytes(editor.tables)
                out_path.write_bytes(excel_data)
                st.success(f"Đã lưu file thành công tại: {out_path}")
                st.download_button("Tải thêm bản sao về thư mục Downloads", excel_data, "DuLieu_DaSua.xlsx")

    # ================= TAB 3: REPORT - DATA TABLE =================
    with tab3:
        st.subheader("Bảng số liệu đối chiếu chi tiết (Report Matrix theo Slicer)")
        st.caption("Chọn các chiều phân nhóm bên dưới kết hợp với 7 Slicer bên trái để trích xuất bảng dữ liệu động.")

        dim_map = {
            "Năm": "Năm",
            "Quý": "Quý",
            "Tháng (Kỳ)": "Kỳ",
            "Kỳ tuần": "Kỳ tuần",
            "Danh mục sản phẩm (category)": "category",
            "Vùng miền (vung_mien)": "vung_mien",
            "Kênh bán hàng (channel_group)": "channel_group",
            "Nhóm tuổi khách hàng (age_group)": "age_group",
            "Loại khuyến mãi (loai_khuyen_mai)": "loai_khuyen_mai",
        }
        chosen_labels = st.multiselect(
            "Chọn các chiều phân tích (Rows)",
            list(dim_map.keys()),
            default=["Năm", "Vùng miền (vung_mien)", "Kênh bán hàng (channel_group)"],
        )
        chosen_dims = [dim_map[lbl] for lbl in chosen_labels]

        report_df = build_report_matrix(model, chosen_dims, filters)
        st.caption(f"Hiển thị **{len(report_df):,}** dòng tổng hợp theo điều kiện lọc hiện tại.")
        st.dataframe(report_df, use_container_width=True, hide_index=True)

        if role in ("leader", "director"):
            r_c1, r_c2 = st.columns(2)
            r_c1.download_button(
                "Tải xuống Bảng tổng hợp số liệu (CSV chuẩn UTF-8)",
                report_df.to_csv(index=False).encode("utf-8-sig"),
                "Report_Matrix_Nhom08.csv",
                use_container_width=True,
            )
            r_c2.download_button(
                "Tải xuống Bảng tổng hợp số liệu (Excel .xlsx)",
                tables_to_excel_bytes({"Report_Matrix": report_df}),
                "Report_Matrix_Nhom08.xlsx",
                use_container_width=True,
            )

        with st.expander("Xem thống kê Dữ liệu bị loại khi lọc Raw Data (Rejected_Sales_Data.xlsx)"):
            st.dataframe(rejected_tables["TongHop_LyDoLoai"], use_container_width=True, hide_index=True)

    # ================= TAB 4: TRUY VẾT =================
    with tab4:
        st.subheader("Truy vết / Tra ngược giao dịch chi tiết theo nhiều tiêu chí")
        q1, q2, q3, q4 = st.columns(4)
        q_oid = q1.number_input("Mã đơn (order_id, 0 = tất cả)", 0, step=1, value=0)
        q_pid = q2.number_input("Mã sản phẩm (product_id, 0 = tất cả)", 0, step=1, value=0)
        q_kw = q3.text_input("Từ khóa (tên SP, danh mục, vùng miền, kênh...)")
        q_lim = q4.number_input("Số dòng hiển thị tối đa", 10, 3000, 300, step=50)

        traced_df = trace_items(
            model,
            order_id=int(q_oid) if q_oid > 0 else None,
            product_id=int(q_pid) if q_pid > 0 else None,
            keyword=q_kw,
            filters=filters,
            limit=int(q_lim),
        )
        st.caption(f"Tìm thấy **{len(traced_df):,}** dòng giao dịch khớp điều kiện (đã áp dụng đồng thời 7 Slicer bên trái).")
        st.dataframe(traced_df, use_container_width=True, hide_index=True)

    # ================= TAB 5: ĐỐI CHIẾU POWER PIVOT - PYTHON - DAX =================
    with tab5:
        st.subheader("Đối chiếu kiểm chứng giữa Power Pivot - Python - DAX")
        group_options = ["Tất cả"] + list(GROUP_LABELS.values())
        sel_group = st.selectbox("Lọc theo nhóm chỉ số", group_options)

        if not editor.log:
            rec_df = reconcile(model)
            matched = int((rec_df["Khớp"] == "✔").sum())
            st.success(f"Khớp tuyệt đối {matched}/{len(rec_df)} chỉ số tổng hợp giữa dữ liệu tự lọc từ Raw CSV và Power Pivot Baseline.")
        else:
            st.info("Dữ liệu đang có chỉnh sửa tạm thời ở Tab 2; bấm 'Hoàn tác về dữ liệu sạch ban đầu' để đối chiếu mốc gốc.")

        comp_df = build_dax_python_comparison_df(model)
        if sel_group != "Tất cả":
            comp_df = comp_df[comp_df["Phân nhóm"] == sel_group].reset_index(drop=True)
        st.dataframe(comp_df, use_container_width=True, hide_index=True)

        st.subheader("Kiểm tra các chỉ số thời gian theo từng năm (Doanh thu năm trước & Tăng trưởng YoY)")
        show_table(pivot(model, ["Năm"], ["Doanh thu thuần", "Doanh thu năm trước", "Tăng trưởng theo năm", "Lợi nhuận gộp", "Tăng trưởng lợi nhuận YoY"]))

    # ================= TAB 6: WHAT-IF =================
    with tab6:
        st.subheader("Giả lập tình huống What-if & Biến động biên lợi nhuận")
        w1, w2, w3 = st.columns(3)
        price_pct = w1.slider("Đổi giá bán (%)", -30.0, 30.0, 0.0, 1.0)
        discount_pct = w2.slider("Đổi mức chiết khấu (%)", -100.0, 100.0, 0.0, 5.0)
        cogs_pct = w3.slider("Đổi giá vốn (%)", -30.0, 30.0, 0.0, 1.0)

        w4, w5, _ = st.columns(3)
        quantity_pct = w4.slider("Đổi số lượng bán (%)", -50.0, 50.0, 0.0, 5.0)
        return_pct = w5.slider("Đổi lượng hàng trả (%)", -50.0, 100.0, 0.0, 5.0)

        sc = Scenario(
            price_pct=price_pct,
            discount_pct=discount_pct,
            cogs_pct=cogs_pct,
            quantity_pct=quantity_pct,
            return_pct=return_pct,
        )

        if sc.is_neutral:
            st.info("Đang ở mức 0% (chưa thay đổi tham số). Kéo thanh trượt để mô phỏng kịch bản.")
        else:
            st.warning("Đang chạy mô phỏng What-if (chỉ xem trước tác động, không ghi đè dữ liệu thật).")

        selected_measures = st.multiselect(
            "Chọn các KPI muốn so sánh trước và sau giả định",
            [m.name for m in MEASURES],
            default=[
                "Doanh thu thuần",
                "Lợi nhuận gộp",
                "Biên lợi nhuận",
                "Số lượng bán",
                "Giá trị đơn trung bình",
                "Tỷ lệ trả hàng",
            ],
        )
        if selected_measures:
            st.dataframe(compare_what_if(model, sc, measures=selected_measures, filters=filters), use_container_width=True, hide_index=True)

        sim_model = SalesModel(editor.tables, sc)
        c_w1, c_w2 = st.columns(2)
        with c_w1:
            yoy_base = pivot(model, ["Năm"], ["Doanh thu thuần"], filters).assign(Kịch_bản="Hiện tại")
            yoy_sim = pivot(sim_model, ["Năm"], ["Doanh thu thuần"], filters).assign(Kịch_bản="What-if")
            chart_y = pd.concat([yoy_base, yoy_sim], ignore_index=True)
            if not chart_y.empty:
                fig_wy = px.bar(
                    chart_y,
                    x="Năm",
                    y="Doanh thu thuần",
                    color="Kịch_bản",
                    barmode="group",
                    color_discrete_map={"Hiện tại": NAVY, "What-if": SOFT_ORANGE},
                    title="So sánh Doanh thu thuần theo năm: Hiện tại vs. What-if",
                )
                fig_wy.update_layout(plot_bgcolor="white", paper_bgcolor="white")
                st.plotly_chart(fig_wy, use_container_width=True)

        with c_w2:
            m_base = pivot(model, ["Kỳ"], ["Biên lợi nhuận"], filters).assign(Kịch_bản="Hiện tại")
            m_sim = pivot(sim_model, ["Kỳ"], ["Biên lợi nhuận"], filters).assign(Kịch_bản="What-if")
            chart_m = pd.concat([m_base, m_sim], ignore_index=True).sort_values("Kỳ")
            if not chart_m.empty:
                fig_wm = px.line(
                    chart_m,
                    x="Kỳ",
                    y="Biên lợi nhuận",
                    color="Kịch_bản",
                    markers=True,
                    color_discrete_map={"Hiện tại": NAVY, "What-if": ORANGE},
                    title="Biên lợi nhuận theo tháng: Hiện tại vs. What-if",
                )
                fig_wm.update_yaxes(tickformat=".1%")
                fig_wm.update_layout(plot_bgcolor="white", paper_bgcolor="white")
                st.plotly_chart(fig_wm, use_container_width=True)

    # ================= TAB 7: DỰ ĐOÁN TƯƠNG LAI GẦN (1 NĂM = 12 THÁNG) =================
    with tab7:
        st.subheader("Dự báo xu hướng 12 tháng tiếp theo (Holt-Winters & Gradient Boosting)")
        st.caption("Kết hợp mô hình chuỗi thời gian Exponential Smoothing (statsmodels) và học máy Gradient Boosting (scikit-learn).")

        fc_metric = st.selectbox(
            "Chọn chỉ tiêu muốn dự báo 12 tháng tới",
            ["Doanh thu thuần", "Lợi nhuận gộp", "Số đơn", "Số lượng bán"],
        )

        fc_df, fc_meta = forecast_next_12_months(model, target_metric=fc_metric, filters=filters)
        m_fmt = BY_NAME[fc_metric].fmt if fc_metric in BY_NAME else "num"

        hw_m = fc_meta["hw_metrics"]
        gbr_m = fc_meta["gbr_metrics"]

        m1, m2, m3 = st.columns(3)
        m1.metric("Tổng dự báo 12 tháng tới (Ensemble)", f"{fc_df['Dự báo kết hợp (Ensemble)'].sum():,.0f}")
        m2.metric("Sai số khớp lịch sử Holt-Winters (MAPE)", f"{hw_m['MAPE']:.2f}%")
        m3.metric("Sai số khớp lịch sử Gradient Boosting (MAPE)", f"{gbr_m['MAPE']:.2f}%")

        hist_recent = fc_meta["hist_df"].tail(24).copy()
        fig_fc = go.Figure()
        fig_fc.add_trace(go.Scatter(
            x=hist_recent["Kỳ"],
            y=hist_recent["Thực tế"],
            name="Dữ liệu thực tế (24 tháng gần nhất)",
            mode="lines+markers",
            line=dict(color=NAVY, width=2.5),
        ))
        fig_fc.add_trace(go.Scatter(
            x=fc_df["Kỳ dự báo"],
            y=fc_df["Holt-Winters (statsmodels)"],
            name="Dự báo Holt-Winters (statsmodels)",
            mode="lines+markers",
            line=dict(color=TEAL, width=2, dash="dash"),
        ))
        fig_fc.add_trace(go.Scatter(
            x=fc_df["Kỳ dự báo"],
            y=fc_df["Gradient Boosting (scikit-learn)"],
            name="Dự báo Gradient Boosting (scikit-learn)",
            mode="lines+markers",
            line=dict(color=AMBER, width=2, dash="dot"),
        ))
        fig_fc.add_trace(go.Scatter(
            x=fc_df["Kỳ dự báo"],
            y=fc_df["Dự báo kết hợp (Ensemble)"],
            name="Dự báo kết hợp (Ensemble)",
            mode="lines+markers",
            line=dict(color=ORANGE, width=3),
        ))
        fig_fc.update_layout(
            title=f"Dự báo {fc_metric} trong 12 tháng tiếp theo",
            height=360,
            plot_bgcolor="white",
            paper_bgcolor="white",
            legend=dict(orientation="h", y=1.15, x=0),
            xaxis=dict(type="category", tickangle=-45, showgrid=False),
            yaxis=dict(tickformat=",.0f", gridcolor="#eaeaea"),
        )
        st.plotly_chart(fig_fc, use_container_width=True)

        disp_fc = fc_df.copy()
        for col in ["Holt-Winters (statsmodels)", "Gradient Boosting (scikit-learn)", "Dự báo kết hợp (Ensemble)"]:
            disp_fc[col] = disp_fc[col].map(lambda v: f"{v:,.0f}")
        st.dataframe(disp_fc, use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("1. Đánh giá & So sánh hiệu năng 2 mô hình dự báo")

        comp_fc_df = pd.DataFrame([
            {
                "Chỉ số đánh giá": "R² (Hệ số xác định)",
                "Holt-Winters (statsmodels)": f"{hw_m['R2']:.4f}",
                "Gradient Boosting (scikit-learn)": f"{gbr_m['R2']:.4f}",
                "Tiêu chí tốt hơn": "Càng gần 1.0 càng tốt (mức độ giải thích biến thiên dữ liệu)",
                "Mô hình vượt trội": "Gradient Boosting" if gbr_m["R2"] > hw_m["R2"] else "Holt-Winters",
            },
            {
                "Chỉ số đánh giá": "MAE (Sai số tuyệt đối TB)",
                "Holt-Winters (statsmodels)": format_value(hw_m["MAE"], m_fmt),
                "Gradient Boosting (scikit-learn)": format_value(gbr_m["MAE"], m_fmt),
                "Tiêu chí tốt hơn": "Càng nhỏ càng tốt (độ lệch trung bình thực tế)",
                "Mô hình vượt trội": "Gradient Boosting" if gbr_m["MAE"] < hw_m["MAE"] else "Holt-Winters",
            },
            {
                "Chỉ số đánh giá": "RMSE (Sai số bình phương gốc)",
                "Holt-Winters (statsmodels)": format_value(hw_m["RMSE"], m_fmt),
                "Gradient Boosting (scikit-learn)": format_value(gbr_m["RMSE"], m_fmt),
                "Tiêu chí tốt hơn": "Càng nhỏ càng tốt (phạt nặng các điểm sai số lớn)",
                "Mô hình vượt trội": "Gradient Boosting" if gbr_m["RMSE"] < hw_m["RMSE"] else "Holt-Winters",
            },
            {
                "Chỉ số đánh giá": "MAPE (Sai số phần trăm TB)",
                "Holt-Winters (statsmodels)": f"{hw_m['MAPE']:.2f}%",
                "Gradient Boosting (scikit-learn)": f"{gbr_m['MAPE']:.2f}%",
                "Tiêu chí tốt hơn": "Càng nhỏ càng tốt (< 10% là dự báo rất chính xác)",
                "Mô hình vượt trội": "Gradient Boosting" if gbr_m["MAPE"] < hw_m["MAPE"] else "Holt-Winters",
            },
        ])
        st.dataframe(comp_fc_df, use_container_width=True, hide_index=True)

        st.success(
            f"**Kết luận lựa chọn mô hình:** **{fc_meta['best_model']}** phù hợp hơn cho bộ dữ liệu đang lọc. "
            f"{fc_meta['best_reason']}"
        )

        st.subheader("2. Hàm số quản trị & Đề xuất chính sách điều hành (12 tháng tới)")

        if not fc_df.empty and not fc_meta["hist_df"].empty:
            pred_col = (
                "Gradient Boosting (scikit-learn)"
                if "Gradient Boosting" in fc_meta["best_model"]
                else ("Holt-Winters (statsmodels)" if "Holt-Winters" in fc_meta["best_model"] else "Dự báo kết hợp (Ensemble)")
            )
            hist_avg = float(fc_meta["hist_df"]["Thực tế"].tail(12).mean())
            fc_avg = float(fc_df[pred_col].mean())
            fc_total = float(fc_df[pred_col].sum())
            growth_rate = ((fc_avg - hist_avg) / hist_avg * 100) if hist_avg != 0 else 0.0

            peak_row = fc_df.loc[fc_df[pred_col].idxmax()]
            low_row = fc_df.loc[fc_df[pred_col].idxmin()]
            best_rmse = gbr_m["RMSE"] if "Gradient Boosting" in pred_col else hw_m["RMSE"]

            c1, c2 = st.columns(2)
            with c1:
                st.markdown("#### 📐 Hàm số quản trị & Định mức mục tiêu")
                st.info(
                    f"**1. Hàm mục tiêu KPI tháng ($Y_{{target, t}}$):**\n"
                    rf"$$Y_{{target, t}} = \hat{{Y}}_t \times (1 + \alpha)$$" + "\n"
                    rf"- $\hat{{Y}}_t$ là giá trị dự báo từ **{pred_col}** (TB **{format_value(fc_avg, m_fmt)}/tháng**, "
                    rf"tổng 12 tháng đạt **{format_value(fc_total, m_fmt)}**), $\alpha$ là hệ số phấn đấu quản trị (đề xuất $+3\%$ đến $+5\%$). " + "\n\n"
                    f"**2. Hàm biên độ an toàn & Cảnh báo sớm ($B_{{safe, t}}$):**\n"
                    rf"$$B_{{safe, t}} = \hat{{Y}}_t \pm 1.96 \times \text{{RMSE}}$$" + "\n"
                    rf"- Với $\text{{RMSE}} = {format_value(best_rmse, m_fmt)}$, hệ thống phát cảnh báo điều chỉnh chính sách khi thực tế lệch khỏi dự báo quá **$\pm {format_value(1.96 * best_rmse, m_fmt)}$**." + "\n\n"
                    f"**3. Hàm phân bổ ngân sách Marketing & Tồn kho ($M_t$):**\n"
                    rf"$$M_t = k \times \frac{{\hat{{Y}}_t}}{{\sum_{{i=1}}^{{12}} \hat{{Y}}_i}} \times B_{{năm}}$$" + "\n"
                    f"- Tập trung tỷ trọng ngân sách cao nhất vào tháng đỉnh điểm **{peak_row['Kỳ dự báo']}** ({format_value(peak_row[pred_col], m_fmt)}) "
                    f"và tiết giảm định phí ở tháng thấp điểm **{low_row['Kỳ dự báo']}** ({format_value(low_row[pred_col], m_fmt)})."
                )

            with c2:
                st.markdown("#### 👥 Chính sách nội bộ & Quản trị nhân viên")
                if growth_rate >= 0:
                    trend_policy = (
                        f"Dự báo xu hướng **tăng trưởng {growth_rate:+.2f}%** so với bình quân 12 tháng gần nhất. "
                        f"Ưu tiên mở rộng năng lực cung ứng và thưởng theo hiệu suất vượt ngưỡng."
                    )
                else:
                    trend_policy = (
                        f"Dự báo xu hướng **chững lại/giảm {growth_rate:+.2f}%** so với bình quân 12 tháng gần nhất. "
                        f"Ưu tiên siết chặt chi phí biến đổi, tăng tỷ lệ giữ chân khách hàng và đẩy mạnh khuyến mãi có chọn lọc."
                    )

                st.warning(
                    f"**Định hướng chung:** {trend_policy}\n\n"
                    f"**1. Chính sách lương thưởng & KPI nhân viên kinh doanh:**\n"
                    rf"- **KPI nền (100% lương cứng/phụ cấp):** Giao khoán linh hoạt theo đường dự báo $\hat{{Y}}_t$ từng tháng thay vì chia đều 12 tháng." + "\n"
                    f"- **Thưởng lũy tiến (Accelerator):** Thưởng thêm $1.5\% - 2\%$ hoa hồng trên phần vượt mốc $Y_{{target, t}}$, đặc biệt kích thưởng vào tháng thấp điểm (**{low_row['Kỳ dự báo']}**).\n\n"
                    f"**2. Chính sách vận hành, kho vận & nhân sự ca kíp:**\n"
                    f"- **Mùa cao điểm ({peak_row['Kỳ dự báo']}):** Tuyển dụng nhân sự thời vụ/tăng ca kho vận trước 3–4 tuần; nâng tồn kho an toàn thêm $15\% - 20\%$.\n"
                    f"- **Mùa thấp điểm ({low_row['Kỳ dự báo']}):** Điều chuyển nhân sự sang đào tạo nội bộ, chăm sóc khách hàng cũ (CRM/Email) và tối ưu chi phí lưu kho.\n\n"
                    f"**3. Cơ chế rà soát nội bộ hàng tuần (Weekly Review):**\n"
                    rf"- Kết hợp cùng **Slicer Kỳ tuần**: nếu doanh số lũy kế 2 tuần đầu tháng thấp hơn $50\% \hat{{Y}}_t - \text{{RMSE}}$, bộ phận Marketing kích hoạt ngay gói kích cầu ngắn hạn."
                )


if __name__ == "__main__":
    main()
