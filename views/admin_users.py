"""Màn hình Quản trị (Admin): tài khoản & vai trò, nhật ký thao tác."""
import pandas as pd
import streamlit as st

from core import auth, db
from core.config import ROLES, can


def render(ctx):
    st.header("⚙️ Quản trị hệ thống")
    if not can(ctx["role"], "user_admin"):
        st.error("Chức năng này chỉ dành cho Admin.")
        return
    tab_users, tab_audit = st.tabs(["👥 Tài khoản & vai trò", "🕘 Nhật ký thao tác"])
    with tab_users:
        _users(ctx)
    with tab_audit:
        _audit(ctx)


def _users(ctx):
    users = auth.list_users()
    if users:
        df = pd.DataFrame([{
            "Tên đăng nhập": u.get("username", ""),
            "Vai trò": ROLES.get(str(u.get("role", "")).strip(), u.get("role", "")),
            "Trạng thái": "Đang hoạt động" if auth._is_active(u) else "Đã khóa",
        } for u in users])
        st.dataframe(df, use_container_width=True, hide_index=True)

    st.subheader("Tạo tài khoản mới")
    st.caption("Ví dụ: tạo tài khoản kế toán để nhập thu chi và theo dõi tiền mặt "
               "trong Sổ quỹ, thu tiền đơn hàng, duyệt chi khách thêm.")
    with st.form("create_user", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        username = c1.text_input("Tên đăng nhập")
        password = c2.text_input("Mật khẩu", type="password")
        role_label = c3.selectbox("Vai trò", list(ROLES.values()))
        submitted = st.form_submit_button("➕ Tạo tài khoản", type="primary")
    if submitted:
        role = [k for k, v in ROLES.items() if v == role_label][0]
        ok, message = auth.create_user(username, password, role)
        if ok:
            db.audit(ctx["username"], "Tạo tài khoản", f"{username} ({role_label})")
            st.success(message)
            st.rerun()
        else:
            st.error(message)

    if not users:
        return
    st.subheader("Quản lý tài khoản hiện có")
    names = [str(u.get("username", "")) for u in users]
    sel = st.selectbox("Chọn tài khoản", names, key="admin_user_sel")
    target = next(u for u in users if str(u.get("username", "")) == sel)
    is_self = sel == ctx["username"]

    c1, c2 = st.columns(2)
    with c1:
        current_role = str(target.get("role", "staff")).strip()
        role_labels = list(ROLES.values())
        new_label = st.selectbox(
            "Vai trò", role_labels,
            index=role_labels.index(ROLES.get(current_role, "Nhân viên kinh doanh")),
            key=f"role_{sel}", disabled=is_self)
        if st.button("Cập nhật vai trò", disabled=is_self, key=f"role_btn_{sel}"):
            new_role = [k for k, v in ROLES.items() if v == new_label][0]
            if auth.set_user_role(sel, new_role):
                db.audit(ctx["username"], "Đổi vai trò", f"{sel} -> {new_label}")
                st.success(f"Đã đổi vai trò {sel} thành {new_label}.")
                st.rerun()
            else:
                st.error("Không cập nhật được vai trò.")
        if is_self:
            st.caption("Không thể tự đổi vai trò/khóa tài khoản của chính mình.")
    with c2:
        active = auth._is_active(target)
        if st.button("🔒 Khóa tài khoản" if active else "🔓 Mở khóa tài khoản",
                     disabled=is_self, key=f"active_btn_{sel}"):
            if auth.set_user_active(sel, not active):
                db.audit(ctx["username"],
                         "Khóa tài khoản" if active else "Mở khóa tài khoản", sel)
                st.success(f"Đã {'khóa' if active else 'mở khóa'} tài khoản {sel}.")
                st.rerun()
            else:
                st.error("Không cập nhật được trạng thái tài khoản.")

    with st.form(f"reset_pw_{sel}", clear_on_submit=True):
        new_password = st.text_input(f"Mật khẩu mới cho {sel}", type="password")
        submitted = st.form_submit_button("🔑 Đặt lại mật khẩu")
    if submitted:
        if len(new_password) < 6:
            st.warning("Mật khẩu nên có ít nhất 6 ký tự.")
        elif auth.change_password(sel, new_password):
            db.audit(ctx["username"], "Đặt lại mật khẩu", sel)
            st.success(f"Đã đặt lại mật khẩu cho {sel}. Hãy báo mật khẩu mới cho người dùng.")
        else:
            st.error("Không đặt lại được mật khẩu.")


def _audit(ctx):
    if not can(ctx["role"], "audit_view"):
        st.error("Bạn không có quyền xem nhật ký.")
        return
    rows = db.fetch_audit()
    if not rows:
        st.info("Chưa có nhật ký thao tác nào.")
        return
    keyword = st.text_input("Tìm theo người dùng / hành động / nội dung",
                            key="audit_kw").strip().lower()
    filtered = [r for r in rows
                if not keyword or keyword in
                f"{r.get('username','')} {r.get('action','')} {r.get('details','')}".lower()]
    df = pd.DataFrame([{
        "Thời gian": r.get("timestamp", ""), "Người dùng": r.get("username", ""),
        "Hành động": r.get("action", ""), "Chi tiết": r.get("details", ""),
    } for r in filtered])
    st.caption(f"Hiển thị {len(df)} dòng nhật ký gần nhất")
    st.dataframe(df, use_container_width=True, hide_index=True)
