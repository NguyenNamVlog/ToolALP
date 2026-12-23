"""Hàm tiện ích dùng chung: số tiền, đọc tiền bằng chữ, làm tròn giá cạnh tranh."""
import math
import unicodedata
from datetime import datetime
from zoneinfo import ZoneInfo

from num2words import num2words

VN_TZ = ZoneInfo("Asia/Ho_Chi_Minh")


def now_vn():
    """Giờ hiện tại theo múi giờ Việt Nam.

    Streamlit Cloud chạy giờ UTC, nên datetime.now() chậm hơn giờ VN 7 tiếng:
    trước 7h sáng ngày mặc định sẽ là ngày hôm qua và nhật ký ghi sai giờ.
    """
    return datetime.now(VN_TZ).replace(tzinfo=None)


def today_vn():
    """Ngày hôm nay theo múi giờ Việt Nam."""
    return now_vn().date()



def safe_float(value, default=0.0):
    """Chuyển về float an toàn: None/NaN/chuỗi rỗng/không phải số -> default."""
    try:
        if value is None:
            return default
        val = float(value)
        if math.isnan(val) or math.isinf(val):
            return default
        return val
    except (TypeError, ValueError):
        return default


def format_currency(value):
    """Định dạng tiền kiểu Việt Nam: 1.234.567 hoặc 1.234.567,89."""
    if value is None:
        return "0"
    try:
        val = float(value)
        if math.isnan(val) or math.isinf(val):
            return "0"
        # VNĐ hiển thị nguyên đồng, tránh lẻ thập phân do VAT
        return "{:,.0f}".format(round(val)).replace(",", ".")
    except (TypeError, ValueError):
        return "0"


def remove_accents(input_str):
    if not input_str:
        return ""
    s = str(input_str).replace("đ", "d").replace("Đ", "D")
    nfkd_form = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd_form if not unicodedata.combining(c))


def read_money_vietnamese(amount):
    """Đọc số tiền bằng chữ: 'Năm triệu ... đồng chẵn.'"""
    try:
        num = int(round(float(amount)))
        if num == 0:
            return "Không đồng chẵn."
        text = num2words(num, lang="vi").capitalize()
        text = text.replace("mươi một", "mươi mốt")
        return text + " đồng chẵn."
    except Exception:
        return "..................... đồng chẵn."


def parse_date(value):
    """Parse 'YYYY-MM-DD' (hoặc datetime/date) -> date, lỗi thì None."""
    if value is None:
        return None
    if hasattr(value, "date") and not isinstance(value, str):
        try:
            return value.date()
        except Exception:
            return None
    try:
        return datetime.strptime(str(value).strip()[:10], "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None


def _round_step(price):
    """Bước làm tròn theo độ lớn đơn giá, giống cách báo giá thực tế."""
    if price >= 100_000:
        return 1_000
    if price >= 10_000:
        return 500
    if price >= 1_000:
        return 100
    return 10


def round_smart(price):
    step = _round_step(price)
    return int(round(price / step) * step)


def competitive_unit_prices(base_price, factors=(1.10, 1.15)):
    """Đơn giá của 2 đơn vị cạnh tranh từ đơn giá An Lộc Phát.

    Nhân hệ số, làm tròn theo độ lớn, và đảm bảo tăng dần nghiêm ngặt:
    giá gốc < bản 1 < bản 2 (tránh trùng nhau sau khi làm tròn ở giá nhỏ).
    """
    base = safe_float(base_price)
    if base <= 0:
        return 0, 0
    p1 = round_smart(base * factors[0])
    p2 = round_smart(base * factors[1])
    step = _round_step(base)
    if p1 <= base:
        p1 = int(base) + step
    if p2 <= p1:
        p2 = p1 + step
    return p1, p2
