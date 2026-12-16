"""Hệ Thống Quản Lý An Lộc Phát — điểm vào ứng dụng Streamlit.

Chạy trên Streamlit Cloud: đặt file này làm main file, khai báo
[service_account] trong Secrets (xem README.md).
"""
import streamlit as st

from core import auth, db
from core.config import APP_TITLE, COMPANY, ROLES, can
from views import (
    admin_users, cashbook, competitive, contracts, dashboard,
    extra_customers, orders, quotes,
)

# (nhãn menu, quyền cần có, hàm render)
MENU = [
    ("📊 Tổng quan", "dashboard", dashboard.render),
    ("📝 Tạo báo giá", "create_quote", quotes.render),
    ("📦 Đơn hàng", "view_orders", orders.render),
    ("📑 Hợp đồng & chứng từ", "contracts_view", contracts.render),
    ("⚖️ Báo giá cạnh tranh", "competitive", competitive.render),
    ("🧾 Khách thêm", "extra_view", extra_customers.render),
    ("💵 Sổ quỹ", "cashbook_view", cashbook.render),
    ("⚙️ Quản trị", "user_admin", admin_users.render),
]


def _login_screen():
    st.title(f"🏭 {APP_TITLE}")
    st.caption(COMPANY["name"])
    if db.get_client() is None:
        st.error("Chưa cấu hình kết nối Google Sheets. Hãy khai báo "
                 "[service_account] trong Secrets của Streamlit Cloud (xem README.md).")
        return
    with st.form("login"):
        username = st.text_input("Tên đăng nhập")
        password = st.text_input("Mật khẩu", type="password")
        submitted = st.form_submit_button("Đăng nhập", type="primary",
                                          use_container_width=True)
    if submitted:
        user = auth.check_login(username.strip(), password)
        if user:
            st.session_state["user"] = user
            st.session_state["using_default_password"] = auth.is_default_password(
                username.strip(), password)
            db.audit(user["username"], "Đăng nhập", ROLES.get(user["role"], user["role"]))
            st.rerun()
        else:
            st.error("Sai tên đăng nhập/mật khẩu, hoặc tài khoản đã bị khóa.")


def _sidebar(ctx):
    st.sidebar.title(f"🏭 {COMPANY['short_name']}")
    st.sidebar.markdown(f"**{ctx['username']}** — {ROLES.get(ctx['role'], ctx['role'])}")
    available = [(label, render) for label, perm, render in MENU if can(ctx["role"], perm)]
    choice = st.sidebar.radio("Chức năng", [label for label, _ in available],
                              key="menu_choice")
    st.sidebar.divider()
    with st.sidebar.expander("🔑 Đổi mật khẩu"):
        with st.form("change_password", clear_on_submit=True):
            old_password = st.text_input("Mật khẩu hiện tại", type="password")
            new_password = st.text_input("Mật khẩu mới", type="password")
            confirm = st.text_input("Nhập lại mật khẩu mới", type="password")
            submitted = st.form_submit_button("Đổi mật khẩu")
        if submitted:
            if not auth.check_login(ctx["username"], old_password):
                st.error("Mật khẩu hiện tại không đúng.")
            elif len(new_password) < 6:
                st.warning("Mật khẩu mới nên có ít nhất 6 ký tự.")
            elif new_password != confirm:
                st.warning("Mật khẩu nhập lại không khớp.")
            elif auth.change_password(ctx["username"], new_password):
                st.session_state["using_default_password"] = False
                db.audit(ctx["username"], "Đổi mật khẩu", "")
                st.success("Đã đổi mật khẩu.")
            else:
                st.error("Không đổi được mật khẩu.")
    if st.sidebar.button("🚪 Đăng xuất", use_container_width=True):
        st.session_state.clear()
        st.rerun()
    return dict(available)[choice]


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="🏭", layout="wide")
    if "users_initialized" not in st.session_state:
        auth.init_users()
        st.session_state["users_initialized"] = True

    ctx = st.session_state.get("user")
    if not ctx:
        _login_screen()
        return

    if st.session_state.get("using_default_password"):
        st.warning("⚠️ Bạn đang dùng mật khẩu mặc định. Hãy đổi mật khẩu ngay ở "
                   "mục Đổi mật khẩu trong thanh bên trái.")

    render = _sidebar(ctx)
    render(ctx)


if __name__ == "__main__":
    main()
