# 📊 HỆ THỐNG PHÂN TÍCH DỮ LIỆU BÁN HÀNG & DỰ BÁO KINH DOANH (NHÓM 08)

**Môn học:** Tin học ứng dụng  
**Trường:** Đại học Công nghệ Kỹ thuật TP.HCM (HCMUTE)  
**Thực hiện:** Nhóm 08  

---

## 1. Giới thiệu tổng quan
Hệ thống được xây dựng bằng **Python** và **Streamlit**, mô phỏng quy trình xử lý dữ liệu bán hàng từ khâu làm sạch dữ liệu thô (ETL), tính toán các chỉ số quản trị (DAX/Power Pivot Measures), trực quan hóa Dashboard tương tác đa chiều cho tới dự báo doanh thu 12 tháng bằng mô hình chuỗi thời gian và học máy.

### Các tính năng chính:
* **Quy trình ETL & Kiểm định toàn vẹn dữ liệu (`measures_engine.py`):** Tự động lọc, chuẩn hóa 7 bảng dữ liệu thô (`orders`, `order_items`, `products`, `customers`, `geography`, `promotions`, `returns`), xuất báo cáo dữ liệu sạch và dữ liệu bị loại.
* **Hệ thống 18 Measures đối chiếu chuẩn Power Pivot:** Tính toán chính xác Doanh thu thuần, Lợi nhuận gộp, Biên lợi nhuận, Tỷ lệ hoàn trả, Giá trị đơn trung bình (AOV), Tăng trưởng YoY/MoM...
* **Phân quyền đăng nhập 4 cấp (`app.py`):**
  * **Director (Giám đốc):** Toàn quyền xem báo cáo tổng hợp toàn quốc, chỉ tiêu KPI và dự báo chiến lược.
  * **Leader / Manager (Trưởng nhóm):** Quản lý khu vực phụ trách, phê duyệt/từ chối dữ liệu do Staff đề xuất, giao chỉ tiêu KPI tháng.
  * **Staff (Nhân viên):** Nhập liệu đơn hàng mới (hỗ trợ cả dữ liệu lịch sử, hiện tại và kế hoạch tương lai) vào hàng đợi chờ Leader phê duyệt.
* **Bộ lọc Slicer đa chiều:** Lọc linh hoạt theo Năm, Quý, Tháng, Kỳ tuần (`YYYY-Www`), Khu vực địa lý, Nhóm ngành hàng và Kênh bán hàng.
* **Dự báo 12 tháng & Đề xuất quản trị:** Tích hợp mô hình **Holt-Winters** và **Gradient Boosting**, tự động sinh hàm mục tiêu KPI, biên độ an toàn $\pm 1.96 \times \text{RMSE}$ và gợi ý phân bổ ngân sách/nhân sự theo mùa vụ.

---

## 2. Cấu trúc thư mục dự án

```text
Sales-Analytics-Nhom08/
├── app.py                  # Giao diện Dashboard Streamlit, phân quyền & tương tác Slicer
├── measures_engine.py      # Lõi ETL, kiểm định ràng buộc, mô hình dữ liệu & 18 KPI Measures
├── text_engine.py          # Tự động tổng hợp nhận xét & báo cáo quản trị
├── run_report.py           # Script điều phối chạy kiểm thử CLI và khởi động Web App
├── requirements.txt        # Danh sách các thư viện Python cần thiết
├── README.md               # Tài liệu hướng dẫn cài đặt và sử dụng
└── *.csv                   # Bộ 7 file dữ liệu thô đầu vào (orders, order_items, products, ...)