"""Màn hình Đơn hàng: tab theo trạng thái quy trình, bấm chọn đơn để xử lý.

Giao diện theo tool cũ: 1 Báo Giá → 2 Thiết Kế → 3 Sản Xuất → 4 Giao Hàng
→ 5 Công Nợ → ✓ Hoàn Thành; bấm vào một đơn hiện chi tiết + tài chính +
nút in/duyệt/xóa + thu tiền/sửa đơn.
"""
from datetime import date, timedelta

import pandas as pd
import streamlit as st

from core import db
from core.config import (
    COMPANY, ORDER_STATUSES, PRODUCTION_TRANSITIONS, STAFF_OPTIONS, can, commission_rate,
)
from core.docx_gen import build_delivery_docx, build_quote_docx
from core.pdf_gen import build_delivery_pdf, build_quote_pdf
from core.utils import format_currency, parse_date, safe_float
from views.common import cart_editor, excel_bytes, fmt_money, reset_cart

TAB_LABELS = {
    "Báo giá": "1️⃣ Báo Giá",
    "Thiết kế": "2️⃣ Thiết Kế",
    "Sản xuất": "3️⃣ Sản Xuất",
    "Giao hàng": "4️⃣ Giao Hàng",
    "Công nợ": "5️⃣ Công Nợ",
    "Hoàn thành": "✅ Hoàn Thành",
}
NEXT_BUTTON_LABELS = {
    "Báo giá": "➡️ Duyệt + Thiết Kế",
    "Thiết kế": "➡️ Chuyển Sản Xuất",
    "Sản xuất": "➡️ Chuyển Giao Hàng",
    "Giao hàng": "➡️ Chuyển Công Nợ",
}


def _order_row(o):
    cust = o.get("customer", {}) or {}
    fin = o.get("financial", {}) or {}
    return {
        "Mã ĐH": o.get("order_id", ""),
        "Ngày": o.get("date", ""),
        "Khách hàng": cust.get("name", ""),
        "SĐT": cust.get("phone", ""),
        "Tổng tiền": safe_float(fin.get("total")),
        "Đã thu": safe_float(fin.get("paid")),
        "Còn nợ": safe_float(fin.get("debt")),
        "Thanh toán": o.get("payment_status", ""),
        "Nhân viên": fin.get("staff", ""),
        "Hoa hồng": safe_float(fin.get("total_comm")),
        "HH": fin.get("commission_status", ""),
    }


def _filter_bar(orders):
    with st.expander("🔍 Tìm kiếm & lọc", expanded=False):
        c1, c2 = st.columns(2)
        keyword = c1.text_input("Từ khóa (mã đơn / khách / SĐT)", key="ord_kw").strip().lower()
        staffs = c2.multiselect("Nhân viên", STAFF_OPTIONS, default=[], key="ord_staff")
        c3, c4 = st.columns(2)
        use_date = c3.checkbox("Lọc theo ngày", key="ord_use_date")
        date_range = c4.date_input(
            "Khoảng ngày", value=(date.today() - timedelta(days=90), date.today()),
            key="ord_dates", disabled=not use_date)

    def keep(o):
        cust = o.get("customer", {}) or {}
        fin = o.get("financial", {}) or {}
        if keyword:
            haystack = f"{o.get('order_id','')} {cust.get('name','')} {cust.get('phone','')}".lower()
            if keyword not in haystack:
                return False
        if staffs and fin.get("staff") not in staffs:
            return False
        if use_date and isinstance(date_range, tuple) and len(date_range) == 2:
            d = parse_date(o.get("date"))
            if d is None or not (date_range[0] <= d <= date_range[1]):
                return False
        return True

    return [o for o in orders if keep(o)]


def _request_clear_selection():
    """Đánh dấu xóa lựa chọn dòng ở lần chạy kế tiếp.

    Sau khi duyệt/xóa/thu tiền, đơn rời khỏi tab cũ nên chỉ số dòng đã chọn
    có thể vượt quá danh sách mới và gây IndexError nếu giữ nguyên.
    """
    st.session_state["clear_ord_selection"] = True


def render(ctx):
    st.header("🏭 Quy Trình Sản Xuất")
    if st.session_state.pop("clear_ord_selection", False):
        for status in ORDER_STATUSES:
            st.session_state.pop(f"ord_table_{status}", None)
    orders = db.fetch_orders()
    if not orders:
        st.info("Chưa có đơn hàng nào. Hãy tạo báo giá đầu tiên ở mục Tạo báo giá.")
        return

    filtered = _filter_bar(orders)
    by_status = {s: [o for o in filtered if o.get("status") == s] for s in ORDER_STATUSES}

    tabs = st.tabs([f"{TAB_LABELS[s]} ({len(by_status[s])})" for s in ORDER_STATUSES])
    for tab, status in zip(tabs, ORDER_STATUSES):
        with tab:
            group = by_status[status]
            if not group:
                st.caption("Không có đơn nào ở trạng thái này.")
                continue
            df = pd.DataFrame([_order_row(o) for o in group])
            event = st.dataframe(
                fmt_money(df, ["Tổng tiền", "Đã thu", "Còn nợ", "Hoa hồng"]),
                use_container_width=True, hide_index=True,
                on_select="rerun", selection_mode="single-row",
                key=f"ord_table_{status}")
            st.caption("👆 Bấm vào một dòng để xem và xử lý đơn hàng.")
            rows = (event.selection or {}).get("rows", []) if event else []
            if rows and 0 <= rows[0] < len(group):
                st.session_state["selected_order_id"] = group[rows[0]].get("order_id")

    if filtered:
        df_all = pd.DataFrame([_order_row(o) for o in filtered])
        st.download_button("⬇️ Xuất Excel danh sách đang lọc",
                           data=excel_bytes(df_all, "DonHang"),
                           file_name="danh_sach_don_hang.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    selected_id = st.session_state.get("selected_order_id")
    selected = next((o for o in orders if o.get("order_id") == selected_id), None)
    if selected is not None:
        st.divider()
        _order_detail(ctx, selected)
    else:
        st.info("Chọn một đơn hàng trong bảng trên để xem chi tiết và xử lý.")


def _order_detail(ctx, order):
    username, role = ctx["username"], ctx["role"]
    oid = order.get("order_id", "")
    cust = order.get("customer", {}) or {}
    fin = order.get("financial", {}) or {}
    items = order.get("items", []) or []
    status = order.get("status", "")
    total, paid, debt = (safe_float(fin.get("total")), safe_float(fin.get("paid")),
                         safe_float(fin.get("debt")))
    order_date = parse_date(order.get("date"))
    date_str = order_date.strftime("%d/%m/%Y") if order_date else ""

    st.subheader(f"🛠️ Xử lý đơn hàng: {oid}")
    left, right = st.columns([3, 2])
    with left:
        st.markdown(f"**{str(cust.get('name', '')).upper()}**")
        st.markdown(f"SĐT: {cust.get('phone', '')} | Địa chỉ: {cust.get('address', '')}")
        st.markdown(f"Ngày: {order.get('date', '')} | Trạng thái: **{status}** | "
                    f"Thanh toán: **{order.get('payment_status', '')}** | "
                    f"Nhân viên: {fin.get('staff', '-')}")
        st.markdown("**Chi tiết hàng hóa:**")
        if items:
            items_df = pd.DataFrame([{
                "Hạng mục": it.get("name", ""), "ĐVT": it.get("unit", ""),
                "SL": safe_float(it.get("qty")), "Đơn giá": safe_float(it.get("price")),
                "VAT %": safe_float(it.get("vat_rate")),
                "Thành tiền": safe_float(it.get("qty")) * safe_float(it.get("price")),
            } for it in items])
            st.dataframe(fmt_money(items_df, ["SL", "Đơn giá", "Thành tiền"]),
                         use_container_width=True, hide_index=True)
    with right:
        st.markdown("##### 💰 TÀI CHÍNH")
        st.metric("Tổng đơn", format_currency(total) + " VNĐ")
        st.metric("Đã thanh toán", format_currency(paid) + " VNĐ")
        st.metric("CÒN NỢ", format_currency(debt) + " VNĐ")
        if role == "admin":
            with st.expander("👁️ Admin View", expanded=True):
                st.markdown(f"Lợi nhuận: **{format_currency(fin.get('total_profit', 0))} VNĐ**")
                st.markdown(f"Hoa hồng ({fin.get('staff', '')}): "
                            f"**{format_currency(fin.get('total_comm', 0))} VNĐ**")
                st.markdown(f"TT Hoa hồng: **{fin.get('commission_status', '')}**")
                if (fin.get("commission_status") == "Chưa chi"
                        and safe_float(fin.get("total_comm")) > 0):
                    if st.button("💸 Chi Hoa Hồng Ngay", key=f"comm_now_{oid}"):
                        amount = safe_float(fin.get("total_comm"))
                        if db.set_commission_status(oid, "Đã chi"):
                            db.add_cash_log(
                                date.today().strftime("%Y-%m-%d"), "Chi", amount, "CK",
                                f"Chi hoa hồng đơn {oid} cho {fin.get('staff', '')}")
                            db.audit(username, "Chi hoa hồng",
                                     f"Đơn {oid}: {format_currency(amount)} VNĐ")
                            st.success(f"Đã chi hoa hồng {format_currency(amount)} VNĐ "
                                       f"cho đơn {oid} (ghi sổ quỹ CK).")
                            _request_clear_selection()
                            st.rerun()
                        else:
                            st.error("Không cập nhật được trạng thái hoa hồng.")

    # --- Nút thao tác: in ấn (PDF + Word), duyệt trạng thái, xóa ---
    intro = f"{COMPANY['short_name']} trân trọng gửi Quý khách báo giá các hạng mục sau:"
    b1, b2, b3, b4 = st.columns(4)
    with b1:
        st.markdown("**In Báo Giá**")
        st.download_button("PDF", data=build_quote_pdf(
            COMPANY, cust, items, number=oid, date_str=date_str, intro=intro,
            show_stamp=True, use_header_image=True),
            file_name=f"BaoGia_{str(oid).replace('/', '-')}.pdf",
            mime="application/pdf", use_container_width=True, key=f"dl_qpdf_{oid}")
        st.download_button("Word", data=build_quote_docx(
            COMPANY, cust, items, number=oid, date_str=date_str, intro=intro),
            file_name=f"BaoGia_{str(oid).replace('/', '-')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True, key=f"dl_qdocx_{oid}")
    with b2:
        st.markdown("**In Phiếu Giao**")
        today_str = date.today().strftime("%d/%m/%Y")
        st.download_button("PDF", data=build_delivery_pdf(cust, items, number=oid,
                                                          date_str=today_str),
                           file_name=f"PhieuGiao_{str(oid).replace('/', '-')}.pdf",
                           mime="application/pdf", use_container_width=True,
                           key=f"dl_dpdf_{oid}")
        st.download_button("Word", data=build_delivery_docx(cust, items, number=oid,
                                                           date_str=today_str),
                           file_name=f"PhieuGiao_{str(oid).replace('/', '-')}.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           use_container_width=True, key=f"dl_ddocx_{oid}")
    with b3:
        next_status = PRODUCTION_TRANSITIONS.get(status)
        if next_status and can(role, "move_production"):
            st.markdown("**Quy trình**")
            if st.button(NEXT_BUTTON_LABELS.get(status, f"➡️ Chuyển {next_status}"),
                         type="primary", use_container_width=True, key=f"next_{oid}"):
                if db.update_order_status(oid, new_status=next_status):
                    db.audit(username, "Chuyển trạng thái đơn",
                             f"{oid}: {status} -> {next_status}")
                    st.success(f"Đơn {oid} đã chuyển sang {next_status}.")
                    _request_clear_selection()
                    st.rerun()
                else:
                    st.error("Không cập nhật được trạng thái.")
        elif status == "Công nợ" and debt <= 0 and can(role, "collect_payment"):
            st.markdown("**Quy trình**")
            if st.button("✅ Hoàn Thành", type="primary", use_container_width=True,
                         key=f"done_{oid}"):
                if db.update_order_status(oid, new_status="Hoàn thành"):
                    db.audit(username, "Hoàn thành đơn", oid)
                    _request_clear_selection()
                    st.rerun()
    with b4:
        if can(role, "delete_order"):
            st.markdown("**Nguy hiểm**")
            confirm = st.checkbox("Chắc chắn xóa", key=f"del_ok_{oid}")
            if st.button("🗑️ Xóa Đơn", disabled=not confirm, use_container_width=True,
                         key=f"del_btn_{oid}"):
                if db.delete_order(oid):
                    db.audit(username, "Xóa đơn", f"{oid} - {cust.get('name', '')}")
                    st.success(f"Đã xóa đơn {oid}.")
                    st.session_state.pop("selected_order_id", None)
                    _request_clear_selection()
                    st.rerun()
                else:
                    st.error("Không xóa được đơn.")

    # --- Thanh toán & cập nhật (Admin / Kế toán) ---
    if can(role, "collect_payment"):
        st.divider()
        st.subheader("💳 THANH TOÁN & CẬP NHẬT")
        tab_pay, tab_edit = st.tabs(["💵 Thu Tiền", "✏️ Sửa Đơn Hàng"])
        with tab_pay:
            _collect_payment(ctx, order, debt, status)
        with tab_edit:
            if can(role, "edit_order"):
                _edit_order(ctx, order)
            else:
                st.info("Chỉ Admin mới sửa được đơn hàng.")


def _collect_payment(ctx, order, debt, status):
    oid = order.get("order_id", "")
    cust = order.get("customer", {}) or {}
    if debt <= 0:
        st.success("Đơn này đã thanh toán đủ, không còn công nợ.")
        return
    mode = st.radio("Hình thức thu", ["Một phần", "Toàn bộ"], horizontal=True,
                    key=f"pay_mode_{oid}")
    if mode == "Toàn bộ":
        amount = float(debt)
        st.markdown(f"Số tiền thu toàn bộ: **{format_currency(amount)} VNĐ**")
    else:
        amount = st.number_input("Nhập số tiền thu", min_value=0.0, value=float(debt),
                                 step=1000.0, format="%.0f", key=f"pay_amt_{oid}")
    method = st.selectbox("Hình thức thanh toán", ["TM", "CK"], key=f"pay_method_{oid}",
                          format_func=lambda m: "TM - Tiền mặt" if m == "TM" else "CK - Chuyển khoản")
    if st.button(f"✅ Xác nhận thu {format_currency(amount)} VNĐ ({method})",
                 type="primary", key=f"pay_btn_{oid}"):
        if amount <= 0:
            st.warning("Số tiền thu phải lớn hơn 0.")
            return
        new_debt = max(debt - amount, 0)
        pay_status = "Đã TT" if new_debt == 0 else "Cọc/Còn nợ"
        new_status = "Hoàn thành" if (new_debt == 0 and status == "Công nợ") else None
        ok = db.update_order_status(oid, new_status=new_status,
                                    new_payment_status=pay_status,
                                    paid_amount=amount)
        logged = db.add_cash_log(
            date.today().strftime("%Y-%m-%d"), "Thu", amount, method,
            f"Thu tiền đơn {oid} - {cust.get('name', '')}")
        if ok:
            db.audit(ctx["username"], "Thu tiền đơn",
                     f"{oid}: {format_currency(amount)} VNĐ ({method}), "
                     f"còn nợ {format_currency(new_debt)}")
            st.success(f"Đã thu {format_currency(amount)} VNĐ cho đơn {oid}."
                       + ("" if logged else " (Chưa ghi được vào sổ quỹ!)"))
            _request_clear_selection()
            st.rerun()
        else:
            st.error("Không cập nhật được đơn hàng.")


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
            _request_clear_selection()
            st.rerun()
        else:
            st.error("Không lưu được thay đổi.")
