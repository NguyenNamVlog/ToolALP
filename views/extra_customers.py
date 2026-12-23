"""Màn hình Khách thêm: tính hoàn tiền, duyệt chi, quản lý bảng (Admin)."""
import time
from datetime import date

import pandas as pd
import streamlit as st

from core import db
from core.config import can
from core.utils import format_currency, safe_float, today_vn
from views.common import fmt_money


def _compute(pre_tax, actual, vat_rate, pit_tax):
    not_done = max(pre_tax - actual, 0)
    refund = not_done * (1 + vat_rate / 100) - pit_tax
    return not_done, refund


def render(ctx):
    st.header("🧾 Khách thêm — Hoàn tiền phần chưa thực hiện")
    role = ctx["role"]
    if not can(role, "extra_view"):
        st.error("Bạn không có quyền truy cập mục này.")
        return
    st.caption("Công thức: Hoàn = (Giá trước thuế − Thực tế đã làm) × (1 + VAT%) − Thuế TNCN.")

    # --- Thêm khoản mới ---
    if can(role, "extra_add"):
        with st.expander("➕ Thêm khoản khách thêm", expanded=False):
            with st.form("extra_add", clear_on_submit=True):
                customer = st.text_input("Tên khách hàng")
                f1, f2, f3, f4 = st.columns(4)
                pre_tax = f1.number_input("Giá trước thuế", min_value=0.0, step=1000.0, format="%.0f")
                actual = f2.number_input("Thực tế đã làm", min_value=0.0, step=1000.0, format="%.0f")
                vat_rate = f3.number_input("VAT %", min_value=0.0, max_value=100.0, value=8.0)
                pit_tax = f4.number_input("Thuế TNCN", min_value=0.0, step=1000.0, format="%.0f")
                submitted = st.form_submit_button("💾 Lưu khoản", type="primary")
            if submitted:
                if not customer.strip():
                    st.warning("Vui lòng nhập tên khách hàng.")
                else:
                    not_done, refund = _compute(pre_tax, actual, vat_rate, pit_tax)
                    record = {
                        "id": f"KT-{int(time.time() * 1000)}",
                        "customer": customer.strip(),
                        "pre_tax": pre_tax, "actual": actual, "not_done": not_done,
                        "vat_rate": vat_rate, "pit_tax": pit_tax, "refund": refund,
                        "status": "Chưa chi",
                    }
                    if db.save_extra_customer(record):
                        db.audit(ctx["username"], "Thêm khách thêm",
                                 f"{customer.strip()}: hoàn {format_currency(refund)} VNĐ")
                        st.success(f"Đã lưu. Số tiền hoàn dự kiến: "
                                   f"{format_currency(refund)} VNĐ.")
                        st.rerun()
                    else:
                        st.error("Không lưu được khoản khách thêm.")

    records = db.fetch_extra_customers()
    if not records:
        st.info("Chưa có khoản khách thêm nào.")
        return

    df = pd.DataFrame([{
        "Mã": r.get("id", ""), "Khách hàng": r.get("customer", ""),
        "Trước thuế": safe_float(r.get("pre_tax")),
        "Thực tế": safe_float(r.get("actual")),
        "Chưa làm": safe_float(r.get("not_done")),
        "VAT %": safe_float(r.get("vat_rate")),
        "Thuế TNCN": safe_float(r.get("pit_tax")),
        "Hoàn tiền": safe_float(r.get("refund")),
        "Trạng thái": r.get("status", ""),
    } for r in records])
    st.dataframe(fmt_money(df, ["Trước thuế", "Thực tế", "Chưa làm", "Thuế TNCN", "Hoàn tiền"]),
                 use_container_width=True, hide_index=True)
    pending_total = df.loc[df["Trạng thái"] == "Chưa chi", "Hoàn tiền"].sum()
    st.caption(f"Tổng chờ chi: {format_currency(pending_total)} VNĐ")

    # --- Duyệt chi (Admin / Kế toán) ---
    if can(role, "extra_approve"):
        pending = [r for r in records if str(r.get("status")) == "Chưa chi"]
        if pending:
            st.subheader("✅ Duyệt chi hoàn tiền")
            labels = [f"{r.get('customer')} - {format_currency(safe_float(r.get('refund')))} VNĐ "
                      f"({r.get('id')})" for r in pending]
            sel = st.selectbox("Chọn khoản chờ chi", labels, key="extra_sel")
            record = pending[labels.index(sel)]
            method = st.radio("Hình thức chi", ["CK", "TM"], horizontal=True,
                              key="extra_method",
                              format_func=lambda m: "Chuyển khoản" if m == "CK" else "Tiền mặt")
            if st.button("Xác nhận chi hoàn", type="primary"):
                refund = safe_float(record.get("refund"))
                if db.set_extra_status(record.get("id"), "Đã chi"):
                    logged = db.add_cash_log(
                        today_vn().strftime("%Y-%m-%d"), "Chi", refund, method,
                        f"Hoàn tiền khách thêm {record.get('customer')}")
                    db.audit(ctx["username"], "Duyệt chi khách thêm",
                             f"{record.get('customer')}: {format_currency(refund)} VNĐ ({method})")
                    st.success(f"Đã chi hoàn {format_currency(refund)} VNĐ cho "
                               f"{record.get('customer')}."
                               + ("" if logged else " (Chưa ghi được vào sổ quỹ!)"))
                    st.rerun()
                else:
                    st.error("Không cập nhật được trạng thái khoản chi.")

    # --- Quản lý bảng (Admin) ---
    if can(role, "extra_manage"):
        with st.expander("🛠️ Quản lý bảng khách thêm (Admin) — sửa/xóa trực tiếp"):
            editable = pd.DataFrame(records)
            edited = st.data_editor(editable, num_rows="dynamic",
                                    use_container_width=True, hide_index=True,
                                    key="extra_editor")
            if st.button("💾 Lưu toàn bộ bảng"):
                if db.replace_extra_customers(edited.to_dict("records")):
                    db.audit(ctx["username"], "Sửa bảng khách thêm",
                             f"{len(edited)} dòng")
                    st.success("Đã lưu bảng khách thêm.")
                    st.rerun()
                else:
                    st.error("Không lưu được bảng khách thêm.")
