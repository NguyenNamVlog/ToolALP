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

# Các công ty báo giá cạnh tranh (thông tin + logo Olll cung cấp 2026-12-23).
# Mỗi công ty một phong cách trình bày/văn phong riêng: màu chủ đạo, tiêu đề,
# lời mở đầu, điều khoản mặc định và tiền tố số báo giá.
COMPETITOR_COMPANIES = [
    {
        "name": "CÔNG TY TNHH QUẢNG CÁO THIÊN MINH PHÁT",
        "short_name": "Thiên Minh Phát",
        "mst": "3603258685",
        "address": "4/9, KP 4, Phường Long Bình, Thành phố Đồng Nai, Việt Nam",
        "phone": "0908599541", "email": "", "bank_no": "", "bank_name": "",
        "rep_name": "", "rep_role": "Giám đốc",
        "logo": "assets/logos/thien-minh-phat.png",
        "color": (0, 102, 179), "number_prefix": "BG/TMP",
        "title": "BÁO GIÁ DỊCH VỤ",
        "intro": "Thiên Minh Phát xin gửi tới Quý khách hàng bảng báo giá chi tiết "
                 "cho các hạng mục dưới đây. Rất mong nhận được sự hợp tác của Quý khách.",
        "validity_days": 10,
        "delivery": "07 - 10 ngày làm việc kể từ ngày xác nhận đơn hàng",
        "payment": "Tạm ứng 50% khi xác nhận đơn, thanh toán 50% còn lại ngay sau khi bàn giao",
        "closing": "Mọi thắc mắc về báo giá, Quý khách vui lòng liên hệ trực tiếp để được hỗ trợ.",
    },
    {
        "name": "CÔNG TY TNHH TM ĐẠI PHÁT ĐẠT",
        "short_name": "Đại Phát Đạt",
        "mst": "3603922916",
        "address": "3F, KP 6, Phường Trấn Biên, Thành phố Đồng Nai, Việt Nam",
        "phone": "0908961536", "email": "", "bank_no": "", "bank_name": "",
        "rep_name": "", "rep_role": "Giám đốc",
        "logo": "assets/logos/dai-phat-dat.png",
        "color": (178, 24, 24), "number_prefix": "BG/DPD",
        "title": "THƯ BÁO GIÁ",
        "intro": "Đại Phát Đạt trân trọng kính gửi Quý công ty thư báo giá các sản phẩm, "
                 "dịch vụ theo yêu cầu. Kính mong Quý công ty xem xét và phản hồi.",
        "validity_days": 7,
        "delivery": "10 - 14 ngày làm việc sau khi duyệt mẫu và đặt cọc",
        "payment": "Đặt cọc 30% giá trị đơn hàng, thanh toán phần còn lại trước khi giao hàng",
        "closing": "Đại Phát Đạt cam kết chất lượng và tiến độ như đã thỏa thuận. "
                   "Trân trọng cảm ơn Quý công ty!",
    },
    {
        "name": "CÔNG TY CỔ PHẦN ĐẦU TƯ VÀ PHÁT TRIỂN SONG PHƯƠNG",
        "short_name": "Song Phương",
        "mst": "3603010500",
        "address": "46/G, Tổ 9, Khu phố 3, Phường Long Hưng, Thành phố Đồng Nai, Việt Nam",
        "phone": "0963757579", "email": "", "bank_no": "", "bank_name": "",
        "rep_name": "", "rep_role": "Giám đốc",
        "logo": "assets/logos/song-phuong.png",
        "color": (0, 82, 155), "number_prefix": "BG/SP",
        "title": "BẢNG BÁO GIÁ",
        "intro": "Song Phương xin báo giá các hạng mục Quý khách yêu cầu như sau:",
        "validity_days": 20,
        "delivery": "05 - 07 ngày làm việc kể từ ngày ký xác nhận",
        "payment": "Thanh toán 100% sau khi giao hàng, nghiệm thu đạt yêu cầu",
        "closing": "Báo giá trên đã bao gồm chi phí vận chuyển trong nội thành. "
                   "Hân hạnh được phục vụ Quý khách.",
    },
    {
        "name": "CÔNG TY TNHH IN ẤN & QUẢNG CÁO NGUYỄN HÀ",
        "short_name": "Nguyễn Hà",
        "mst": "3603906801",
        "address": "Số 85, đường N9, khu phố Bình Thành, Phường Trấn Biên, Tỉnh Đồng Nai, Việt Nam",
        "phone": "0908088962", "email": "", "bank_no": "", "bank_name": "",
        "rep_name": "", "rep_role": "Giám đốc",
        "logo": "assets/logos/nguyen-ha.png",
        "color": (46, 139, 46), "number_prefix": "BG/NH",
        "title": "BÁO GIÁ IN ẤN & QUẢNG CÁO",
        "intro": "Nguyễn Hà gửi Quý khách báo giá in ấn các hạng mục sau. "
                 "Giá đã gồm thiết kế cơ bản và giao hàng tận nơi.",
        "validity_days": 15,
        "delivery": "03 - 05 ngày làm việc kể từ ngày duyệt file in",
        "payment": "Cọc 50% khi duyệt file, thanh toán phần còn lại khi nhận hàng",
        "closing": "Cảm ơn Quý khách đã quan tâm. Nguyễn Hà sẵn sàng chỉnh sửa mẫu "
                   "theo yêu cầu của Quý khách.",
    },
]

# Công nợ tính tất cả trạng thái trừ Báo giá và Thiết kế
# (theo yêu cầu của công ty ngày 2026-12-16).
DEBT_STATUSES = ["Sản xuất", "Giao hàng", "Công nợ", "Hoàn thành"]
# Hoa hồng chưa chi: đơn Hoàn thành và trạng thái hoa hồng "Chưa chi"
# (không phụ thuộc trạng thái thanh toán của khách).
COMMISSION_UNPAID_STATUS = "Hoàn thành"
