"""Màn hình Đơn hàng: tìm kiếm/lọc, pipeline trạng thái, thu tiền, sửa/xóa, in ấn."""
from datetime import date, timedelta

import pandas as pd
import streamlit as st

from core import db
from core.config import (
    COMPANY, ORDER_STATUSES, PRODUCTION_TRANSITIONS, STAFF_OPTIONS, can, commission_rate,
)
from core.pdf_gen import build_delivery_pdf, build_quote_pdf
from core.utils import format_currency, parse_date, safe_float
from views.common import cart_editor, excel_bytes, reset_cart


def _order_row(o):
    cust = o.get("customer", {}) or {}
    fin = o.get("financial", {}) or {}
    return {
        "Mã đơn": o.get("order_id", ""),
        "Ngày": o.get("date", ""),
        "Khách hàng": cust.get("name", ""),
        "SĐT": cust.get("phone", ""),
        "Trạng thái": o.get("status", ""),
        "Thanh toán": o.get("payment_status", ""),
        "Tổng tiền": safe_float(fin.get("total")),
        "Đã thu": safe_float(fin.get("paid")),
        "Còn nợ": safe_float(fin.get("debt")),
        "Nhân viên": fin.get("staff", ""),
        "Hoa hồng": safe_float(fin.get("total_comm")),
        "HH trạng thái": fin.get("commission_status", ""),
    }


def _filter_orders(orders):
    st.subheader("🔍 Tìm kiếm & lọc")
    c1, c2, c3 = st.columns(3)
    keyword = c1.text_input("Từ khóa (mã đơn / khách / SĐT)", key="ord_kw").strip().lower()
    statuses = c2.multiselect("Trạng thái", ORDER_STATUSES, default=[], key="ord_status")
    staffs = c3.multiselect("Nhân viên", STAFF_OPTIONS, default=[], key="ord_staff")
    c4, c5 = st.columns(2)
    use_date = c4.checkbox("Lọc theo ngày", key="ord_use_date")
    date_range = c5.date_input(
        "Khoảng ngày", value=(date.today() - timedelta(days=90), date.today()),
        key="ord_dates", disabled=not use_date)

    def keep(o):
        cust = o.get("customer", {}) or {}
        fin = o.get("financial", {}) or {}
        if keyword:
            haystack = f"{o.get('order_id','')} {cust.get('name','')} {cust.get('phone','')}".lower()
            if keyword not in haystack:
                return False
        if statuses and o.get("status") not in statuses:
            return False
        if staffs and fin.get("staff") not in staffs:
            return False
        if use_date and isinstance(date_range, tuple) and len(date_range) == 2:
            d = parse_date(o.get("date"))
            if d is None or not (date_range[0] <= d <= date_range[1]):
                return False
        return True

    return [o for o in orders if keep(o)]


def render(ctx):
    st.header("📦 Quản lý đơn hàng")
    orders = db.fetch_orders()
    if not orders:
        st.info("Chưa có đơn hàng nào. Hãy tạo báo giá đầu tiên ở mục Tạo báo giá.")
        return

    filtered = _filter_orders(orders)
    st.caption(f"Hiển thị {len(filtered)}/{len(orders)} đơn hàng")
    df = pd.DataFrame([_order_row(o) for o in filtered])
    if not df.empty:
        st.dataframe(df, use_container_width=True, hide_index=True)
        st.download_button("⬇️ Xuất Excel danh sách đang lọc",
                           data=excel_bytes(df, "DonHang"),
                           file_name="danh_sach_don_hang.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if not filtered:
        st.warning("Không có đơn nào khớp bộ lọc.")
        return

    st.divider()
    labels = [f"{o.get('order_id')} - {(o.get('customer') or {}).get('name','')} "
              f"({o.get('status')})" for o in filtered]
    sel = st.selectbox("Chọn đơn để xử lý", labels, key="ord_sel")
    order = filtered[labels.index(sel)]
    _order_detail(ctx, order)


def _order_detail(ctx, order):
    username, role = ctx["username"], ctx["role"]
    oid = order.get("order_id", "")
    cust = order.get("customer", {}) or {}
    fin = order.get("financial", {}) or {}
    items = order.get("items", []) or []
    status = order.get("status", "")
    total, paid, debt = (safe_float(fin.get("total")), safe_float(fin.get("paid")),
                         safe_float(fin.get("debt")))

    st.subheader(f"Đơn {oid} — {status}")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Tổng tiền", format_currency(total))
    c2.metric("Đã thu", format_currency(paid))
    c3.metric("Còn nợ", format_currency(debt))
    c4.metric("Nhân viên", fin.get("staff", "-"))
    st.markdown(
        f"**Khách hàng:** {cust.get('name','')} | **SĐT:** {cust.get('phone','')} | "
        f"**Địa chỉ:** {cust.get('address','')} | **Ngày:** {order.get('date','')} | "
        f"**Thanh toán:** {order.get('payment_status','')} | "
        f"**Hoa hồng:** {format_currency(fin.get('total_comm', 0))} VNĐ "
        f"({fin.get('commission_status','')})")

    if items:
        items_df = pd.DataFrame([{
            "Hạng mục": it.get("name", ""), "ĐVT": it.get("unit", ""),
            "SL": safe_float(it.get("qty")), "Đơn giá": safe_float(it.get("price")),
            "VAT %": safe_float(it.get("vat_rate")),
            "Thành tiền": safe_float(it.get("qty")) * safe_float(it.get("price")),
        } for it in items])
        st.dataframe(items_df, use_container_width=True, hide_index=True)

    # --- In ấn ---
    p1, p2 = st.columns(2)
    quote_pdf = build_quote_pdf(
        COMPANY, cust, items, number=oid,
        date_str=(parse_date(order.get("date")).strftime("%d/%m/%Y")
                  if parse_date(order.get("date")) else ""),
        intro=f"{COMPANY['short_name']} trân trọng gửi Quý khách báo giá các hạng mục sau:",
        show_stamp=True, use_header_image=True)
    p1.download_button("🖨️ In báo giá PDF", data=quote_pdf,
                       file_name=f"BaoGia_{str(oid).replace('/', '-')}.pdf",
                       mime="application/pdf", use_container_width=True)
    delivery_pdf = build_delivery_pdf(
        cust, items, number=oid, date_str=date.today().strftime("%d/%m/%Y"))
    p2.download_button("🖨️ In phiếu giao hàng PDF", data=delivery_pdf,
                       file_name=f"PhieuGiao_{str(oid).replace('/', '-')}.pdf",
                       mime="application/pdf", use_container_width=True)

    # --- Chuyển trạng thái sản xuất ---
    next_status = PRODUCTION_TRANSITIONS.get(status)
    if next_status and can(role, "move_production"):
        if st.button(f"➡️ Chuyển sang: {next_status}", type="primary"):
            if db.update_order_status(oid, new_status=next_status):
                db.audit(username, "Chuyển trạng thái đơn", f"{oid}: {status} -> {next_status}")
                st.success(f"Đơn {oid} đã chuyển sang {next_status}.")
                st.rerun()
            else:
                st.error("Không cập nhật được trạng thái.")

    # --- Thu tiền (Admin / Kế toán) ---
    if can(role, "collect_payment") and debt > 0:
        with st.expander("💰 Thu tiền đơn hàng", expanded=True):
            amount = st.number_input("Số tiền thu (VNĐ)", min_value=0.0,
                                     value=float(debt), step=1000.0,
                                     key=f"pay_amt_{oid}")
            method = st.radio("Hình thức", ["TM", "CK"], horizontal=True,
                              key=f"pay_method_{oid}",
                              format_func=lambda m: "Tiền mặt" if m == "TM" else "Chuyển khoản")
            if st.button("Xác nhận thu tiền", type="primary", key=f"pay_btn_{oid}"):
                if amount <= 0:
                    st.warning("Số tiền thu phải lớn hơn 0.")
                else:
                    new_debt = max(debt - amount, 0)
                    pay_status = ("Đã thanh toán đủ" if new_debt == 0
                                  else "Đã thanh toán một phần")
                    new_status = "Hoàn thành" if (new_debt == 0 and status == "Công nợ") else None
                    ok = db.update_order_status(oid, new_status=new_status,
                                                new_payment_status=pay_status,
                                                paid_amount=amount)
                    logged = db.add_cash_log(
                        date.today().strftime("%Y-%m-%d"), "Thu", amount, method,
                        f"Thu tiền đơn {oid} - {cust.get('name','')}")
                    if ok:
                        db.audit(username, "Thu tiền đơn",
                                 f"{oid}: {format_currency(amount)} VNĐ ({method}), còn nợ {format_currency(new_debt)}")
                        st.success(f"Đã thu {format_currency(amount)} VNĐ cho đơn {oid}."
                                   + ("" if logged else " (Chưa ghi được vào sổ quỹ!)"))
                        st.rerun()
                    else:
                        st.error("Không cập nhật được đơn hàng.")

    # --- Hoàn thành thủ công (Admin / Kế toán) ---
    if status == "Công nợ" and debt <= 0 and can(role, "collect_payment"):
        if st.button("✅ Đánh dấu Hoàn thành"):
            if db.update_order_status(oid, new_status="Hoàn thành"):
                db.audit(username, "Hoàn thành đơn", oid)
                st.rerun()

    # --- Sửa đơn (Admin) ---
    if can(role, "edit_order"):
        with st.expander("✏️ Chỉnh sửa đơn hàng (Admin)"):
            _edit_order(ctx, order)

    # --- Xóa đơn (Admin) ---
    if can(role, "delete_order"):
        with st.expander("🗑️ Xóa đơn hàng (Admin)"):
            confirm = st.checkbox(f"Tôi chắc chắn muốn xóa đơn {oid}", key=f"del_ok_{oid}")
            if st.button("Xóa đơn", disabled=not confirm, key=f"del_btn_{oid}"):
                if db.delete_order(oid):
                    db.audit(username, "Xóa đơn", f"{oid} - {cust.get('name','')}")
                    st.success(f"Đã xóa đơn {oid}.")
                    st.rerun()
                else:
                    st.error("Không xóa được đơn.")


def _edit_order(ctx, order):
    oid = order.get("order_id", "")
    cust = order.get("customer", {}) or {}
    fin = order.get("financial", {}) or {}
    items = order.get("items", []) or []

    seed_key = f"edit_seeded_{oid}"
    if seed_key not in st.session_state:
        rows = [{
            "name": it.get("name", ""), "unit": it.get("unit", ""),
            "qty": safe_float(it.get("qty")), "price": safe_float(it.get("price")),
            "cost": safe_float(it.get("cost")), "vat_rate": safe_float(it.get("vat_rate")),
        } for it in items] or [{"name": "", "unit": "", "qty": 0, "price": 0, "cost": 0, "vat_rate": 8}]
        st.session_state[f"cart_edit_{oid}"] = pd.DataFrame(rows)
        st.session_state[seed_key] = True

    c1, c2 = st.columns(2)
    name = c1.text_input("Tên khách hàng", value=cust.get("name", ""), key=f"edit_name_{oid}")
    phone = c2.text_input("SĐT", value=cust.get("phone", ""), key=f"edit_phone_{oid}")
    address = st.text_input("Địa chỉ", value=cust.get("address", ""), key=f"edit_addr_{oid}")

    new_items, totals = cart_editor(f"edit_{oid}", with_cost=True)
    staff = fin.get("staff", "")
    rate = commission_rate(staff)
    commission = sum(max(it["qty"] * (it["price"] - it["cost"]), 0) * rate for it in new_items)
    st.markdown(f"Tổng mới: **{format_currency(totals['grand'])} VNĐ** | "
                f"Lợi nhuận: **{format_currency(totals['profit'])} VNĐ** | "
                f"Hoa hồng: **{format_currency(commission)} VNĐ**")

    if st.button("💾 Lưu thay đổi", key=f"edit_save_{oid}"):
        if not name.strip() or not new_items:
            st.warning("Thiếu tên khách hàng hoặc giỏ hàng trống.")
            return
        new_customer = dict(cust, name=name.strip(), phone=phone.strip(),
                            address=address.strip())
        if db.edit_order(oid, new_customer, totals["grand"], new_items,
                         totals["profit"], commission):
            db.audit(ctx["username"], "Sửa đơn",
                     f"{oid}: tổng mới {format_currency(totals['grand'])} VNĐ")
            st.session_state.pop(seed_key, None)
            reset_cart(f"edit_{oid}")
            st.success(f"Đã cập nhật đơn {oid}.")
            st.rerun()
        else:
            st.error("Không lưu được thay đổi.")
