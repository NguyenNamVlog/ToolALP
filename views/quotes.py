"""Màn hình Tạo báo giá: nhập khách + giỏ hàng, lưu đơn, xuất PDF."""
from datetime import date

import streamlit as st

from core import db
from core.config import COMPANY, STAFF_OPTIONS, USERNAME_TO_STAFF, commission_rate
from core.docx_gen import build_quote_docx
from core.pdf_gen import build_quote_pdf
from core.utils import format_currency, today_vn
from views.common import cart_editor, customer_picker, reset_cart, totals_preview


def render(ctx):
    st.header("📝 Tạo báo giá mới")
    username = ctx["username"]

    customer = customer_picker("quote", with_extra=True)

    default_staff = USERNAME_TO_STAFF.get(username, STAFF_OPTIONS[0])
    c1, c2 = st.columns(2)
    staff = c1.selectbox("Nhân viên phụ trách", STAFF_OPTIONS,
                         index=STAFF_OPTIONS.index(default_staff))
    quote_date = c2.date_input("Ngày báo giá", value=today_vn())

    st.subheader("Giỏ hàng")
    items, totals = cart_editor("quote", with_cost=True)
    rate = commission_rate(staff)
    commission = sum(max(it["qty"] * (it["price"] - it["cost"]), 0) * rate for it in items)

    col_left, col_right = st.columns([2, 1])
    with col_right:
        totals_preview(totals, extra_lines=[
            ("Lợi nhuận gộp (dự kiến)", totals["profit"]),
            (f"Hoa hồng {staff} ({int(rate * 100)}% LN)", commission),
        ])

    if st.button("💾 Lưu báo giá & tạo file PDF/Word", type="primary", use_container_width=True):
        if not customer["name"]:
            st.warning("Vui lòng nhập tên khách hàng.")
            return
        if not items:
            st.warning("Giỏ hàng chưa có dòng hàng hợp lệ (cần tên hàng và số lượng > 0).")
            return

        order = {
            "order_id": db.gen_order_id(),
            "date": quote_date.strftime("%Y-%m-%d"),
            "status": "Báo giá",
            "payment_status": "Chưa TT",
            "customer": {
                "name": customer["name"],
                "phone": customer["phone"],
                "address": customer["address"],
                "contact": customer.get("contact", ""),
                "mst": customer.get("mst", ""),
            },
            "items": items,
            "financial": {
                "total": totals["grand"],
                "paid": 0,
                "debt": totals["grand"],
                "staff": staff,
                "total_profit": totals["profit"],
                "total_comm": commission,
                "commission_status": "Chưa chi",
            },
        }
        ok, order_id = db.add_order(order)
        if not ok:
            st.error("Không lưu được báo giá. Kiểm tra kết nối Google Sheets rồi thử lại.")
            return
        db.save_customer(customer["name"], customer["phone"], customer["address"])
        db.audit(username, "Tạo báo giá",
                 f"{order_id} - {customer['name']} - {format_currency(totals['grand'])} VNĐ")

        intro = f"{COMPANY['short_name']} trân trọng gửi Quý khách báo giá các hạng mục sau:"
        pdf_bytes = build_quote_pdf(
            COMPANY, order["customer"], items,
            number=order_id,
            date_str=quote_date.strftime("%d/%m/%Y"),
            intro=intro,
            show_stamp=True, use_header_image=True,
        )
        docx_bytes = build_quote_docx(
            COMPANY, order["customer"], items,
            number=order_id,
            date_str=quote_date.strftime("%d/%m/%Y"),
            intro=intro,
        )
        st.session_state["last_quote_files"] = (order_id, pdf_bytes, docx_bytes)
        st.success(f"Đã lưu báo giá {order_id} cho khách {customer['name']} "
                   f"- Tổng {format_currency(totals['grand'])} VNĐ.")
        reset_cart("quote")

    if "last_quote_files" in st.session_state:
        order_id, pdf_bytes, docx_bytes = st.session_state["last_quote_files"]
        c1, c2 = st.columns(2)
        c1.download_button(
            f"⬇️ Tải PDF báo giá {order_id}",
            data=pdf_bytes,
            file_name=f"BaoGia_{order_id.replace('/', '-')}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        c2.download_button(
            f"⬇️ Tải Word báo giá {order_id}",
            data=docx_bytes,
            file_name=f"BaoGia_{order_id.replace('/', '-')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
