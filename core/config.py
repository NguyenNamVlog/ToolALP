"""Cấu hình trung tâm: hồ sơ công ty, vai trò, phân quyền, hằng số nghiệp vụ."""
from pathlib import Path

APP_TITLE = "Hệ Thống Quản Lý An Lộc Phát"

# Thư mục gốc project (chứa app.py, arial.ttf, tieu_de.png, con_dau.png)
ROOT_DIR = Path(__file__).resolve().parent.parent
FONT_PATH = ROOT_DIR / "arial.ttf"  # font người dùng tự cung cấp (ưu tiên nếu có)
HEADER_IMAGE = ROOT_DIR / "tieu_de.png"
STAMP_IMAGE = ROOT_DIR / "con_dau.png"
LOGO_IMAGE = ROOT_DIR / "Logo.png"  # logo góc trái + chìm trong biểu mẫu
LETTERHEAD_IMAGE = ROOT_DIR / "letter_head.png"  # letterhead đầu trang hồ sơ hợp đồng
# Font đóng kèm để PDF luôn có tiếng Việt kể cả khi không có arial.ttf
BUNDLED_FONTS = {
    "": ROOT_DIR / "assets" / "fonts" / "DejaVuSans.ttf",
    "B": ROOT_DIR / "assets" / "fonts" / "DejaVuSans-Bold.ttf",
    "I": ROOT_DIR / "assets" / "fonts" / "DejaVuSans-Oblique.ttf",
    "BI": ROOT_DIR / "assets" / "fonts" / "DejaVuSans-BoldOblique.ttf",
}

# Hồ sơ công ty chuẩn — dùng thống nhất cho báo giá, phiếu giao, hợp đồng.
COMPANY = {
    "name": "CÔNG TY TNHH SẢN XUẤT KINH DOANH THƯƠNG MẠI AN LỘC PHÁT",
    "short_name": "An Lộc Phát",
    "address": "N1/1, Tổ 12, Khu phố 3, Phường Long Hưng, Thành phố Đồng Nai, Việt Nam",
    "mst": "3603995632",
    "phone": "0706 279 379",
    "email": "anlocphat68.ltd@gmail.com",
    "bank_no": "868080",
    "bank_name": "Ngân hàng TMCP Kỹ thương Việt Nam (Techcombank) - THP- TCB TAM HIEP",
    "rep_name": "LÊ VĂN VẠN",
    "rep_role": "Giám đốc",
}

# Google Sheet mặc định (có thể ghi đè bằng st.secrets["sheet_url"])
DEFAULT_SHEET_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1Oq3fo2vK-LGHMZq3djZ3mmX5TZMGVZeJVu-MObC5_cU/edit"
)

# --- Vai trò & phân quyền ---
ROLES = {
    "admin": "Admin",
    "accountant": "Kế toán",
    "staff": "Nhân viên kinh doanh",
}

# Quyền theo vai trò. Thêm/bớt quyền chỉ cần sửa tại đây.
PERMISSIONS = {
    "admin": {
        "dashboard", "view_pl", "create_quote", "view_orders", "move_production",
        "collect_payment", "edit_order", "delete_order", "pay_commission",
        "contracts_view", "contracts_create", "competitive",
        "extra_view", "extra_add", "extra_approve", "extra_manage",
        "cashbook_view", "cashbook_entry", "user_admin", "audit_view",
    },
    "accountant": {
        "dashboard", "view_pl", "view_orders", "collect_payment",
        "contracts_view",
        "extra_view", "extra_add", "extra_approve",
        "cashbook_view", "cashbook_entry",
    },
    "staff": {
        "dashboard", "create_quote", "view_orders", "move_production",
        "contracts_view", "contracts_create",
        "extra_view", "extra_add",
    },
}


def can(role, permission):
    return permission in PERMISSIONS.get(role, set())


# --- Nghiệp vụ đơn hàng ---
ORDER_STATUSES = ["Báo giá", "Thiết kế", "Sản xuất", "Giao hàng", "Công nợ", "Hoàn thành"]
# Nhân viên được chuyển các trạng thái sản xuất này; "Hoàn thành" cần Admin/Kế toán
PRODUCTION_TRANSITIONS = {
    "Báo giá": "Thiết kế",
    "Thiết kế": "Sản xuất",
    "Sản xuất": "Giao hàng",
    "Giao hàng": "Công nợ",
}

STAFF_OPTIONS = ["Nam", "Dương", "Vạn", "Khác"]
USERNAME_TO_STAFF = {"Nam": "Nam", "Duong": "Dương", "Van": "Vạn"}

# Tỷ lệ hoa hồng theo lợi nhuận gộp của từng dòng hàng
COMMISSION_RATES = {"Nam": 0.5, "Dương": 0.5, "Vạn": 0.5}
DEFAULT_COMMISSION_RATE = 0.3


def commission_rate(staff_name):
    return COMMISSION_RATES.get(staff_name, DEFAULT_COMMISSION_RATE)


# --- Báo giá cạnh tranh ---
COMPETITIVE_FACTORS = (1.10, 1.15)  # hệ số nhân đơn giá của 2 đơn vị còn lại

# Công nợ tính tất cả trạng thái trừ Báo giá và Thiết kế
# (theo yêu cầu của công ty ngày 2026-12-16).
DEBT_STATUSES = ["Sản xuất", "Giao hàng", "Công nợ", "Hoàn thành"]
# Hoa hồng chưa chi: đơn Hoàn thành và trạng thái hoa hồng "Chưa chi"
# (không phụ thuộc trạng thái thanh toán của khách).
COMMISSION_UNPAID_STATUS = "Hoàn thành"
