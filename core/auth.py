"""Xác thực & quản lý tài khoản: băm mật khẩu, đăng nhập, tạo/khóa user."""
import hashlib
import hmac
import secrets

import streamlit as st

from core import db
from core.config import ROLES

# User khởi tạo khi sheet Users trống. Nên đổi mật khẩu ngay sau lần đăng nhập
# đầu tiên, hoặc khai báo st.secrets["default_users"] rồi xóa danh sách này.
DEFAULT_USERS = [
    ["Nam", "Emyeu0901", "admin"],
    ["Duong", "Duong", "staff"],
    ["Van", "Van", "staff"],
]

USERS_HEADERS = ["username", "password", "role", "active"]


def hash_password(password):
    salt = secrets.token_hex(8)
    digest = hashlib.sha256(f"{salt}:{password}".encode("utf-8")).hexdigest()
    return f"sha256${salt}${digest}"


def verify_password(password, stored):
    stored = str(stored or "")
    if stored.startswith("sha256$"):
        try:
            _, salt, digest = stored.split("$", 2)
        except ValueError:
            return False
        calc = hashlib.sha256(f"{salt}:{password}".encode("utf-8")).hexdigest()
        return hmac.compare_digest(calc, digest)
    # Tương thích ngược: mật khẩu cũ lưu plain-text trên sheet
    return hmac.compare_digest(stored, str(password))


def is_default_password(username, password):
    return any(username == u[0] and password == u[1] for u in DEFAULT_USERS)


def _users_ws(create=False):
    sh = db._open_sheet()
    if not sh:
        return None
    return db._worksheet(sh, "Users", USERS_HEADERS if create else None, create=create)


def init_users():
    """Tạo sheet Users + user mặc định nếu chưa có ai (chạy 1 lần/session)."""
    try:
        ws = _users_ws(create=True)
        if not ws:
            return
        if len(ws.get_all_values()) > 1:
            return  # đã có user
        seed_users = DEFAULT_USERS
        try:
            if "default_users" in st.secrets:
                seed_users = [list(u) for u in st.secrets["default_users"]]
        except Exception:
            pass
        for username, password, role in seed_users:
            ws.append_row([username, hash_password(password), role, "1"])
        st.cache_data.clear()
    except Exception:
        pass


@st.cache_data(ttl=60)
def list_users():
    try:
        ws = _users_ws()
        if not ws:
            return []
        # numericise_ignore: mật khẩu toàn số không bị mất số 0 đầu
        return ws.get_all_records(
            numericise_ignore=["username", "password", "role", "active"])
    except Exception:
        return []


def _is_active(user):
    val = str(user.get("active", "1")).strip().lower()
    return val not in ("0", "false", "no", "khóa", "khoa", "")


def check_login(username, password):
    """Trả về dict user nếu đúng mật khẩu và tài khoản đang hoạt động."""
    for u in list_users():
        if str(u.get("username", "")).strip() == username:
            stored = str(u.get("password", "")).strip()
            if not verify_password(password, stored):
                return None
            if not _is_active(u):
                return None
            if not stored.startswith("sha256$"):
                # Mật khẩu cũ plain-text: tự nâng cấp lên bản băm
                change_password(username, password)
            return {
                "username": username,
                "role": str(u.get("role", "staff")).strip() or "staff",
            }
    return None


def _find_user_row(ws, username):
    cell = ws.find(str(username), in_column=1)
    return cell.row if cell else None


def _ensure_active_column(ws):
    """Thêm cột 'active' nếu sheet cũ chưa có (tương thích ngược)."""
    headers = ws.row_values(1)
    if "active" not in headers:
        ws.update_cell(1, len(headers) + 1, "active")
        return len(headers) + 1
    return headers.index("active") + 1


def change_password(username, new_password):
    try:
        ws = _users_ws(create=True)
        if not ws:
            return False
        row = _find_user_row(ws, username)
        if not row:
            return False
        ws.update_cell(row, 2, hash_password(new_password))
        st.cache_data.clear()
        return True
    except Exception:
        return False


def create_user(username, password, role):
    """Tạo tài khoản mới. Trả về (thành công, thông báo)."""
    username = str(username or "").strip()
    if not username or not password:
        return False, "Thiếu tên đăng nhập hoặc mật khẩu."
    if role not in ROLES:
        return False, "Vai trò không hợp lệ."
    try:
        ws = _users_ws(create=True)
        if not ws:
            return False, "Không kết nối được Google Sheets."
        if _find_user_row(ws, username):
            return False, "Tên đăng nhập đã tồn tại."
        _ensure_active_column(ws)
        ws.append_row([username, hash_password(password), role, "1"])
        st.cache_data.clear()
        return True, f"Đã tạo tài khoản {username} ({ROLES[role]})."
    except Exception as e:
        return False, f"Lỗi hệ thống: {e}"


def set_user_role(username, role):
    if role not in ROLES:
        return False
    try:
        ws = _users_ws(create=True)
        if not ws:
            return False
        row = _find_user_row(ws, username)
        if not row:
            return False
        ws.update_cell(row, 3, role)
        st.cache_data.clear()
        return True
    except Exception:
        return False


def set_user_active(username, active):
    try:
        ws = _users_ws(create=True)
        if not ws:
            return False
        row = _find_user_row(ws, username)
        if not row:
            return False
        col = _ensure_active_column(ws)
        ws.update_cell(row, col, "1" if active else "0")
        st.cache_data.clear()
        return True
    except Exception:
        return False
