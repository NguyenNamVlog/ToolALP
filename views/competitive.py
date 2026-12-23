"""Màn hình Báo giá cạnh tranh (chỉ Admin).

Form chính là An Lộc Phát; 2 bản còn lại tự tính đơn giá ×1.1 và ×1.15
(làm tròn theo độ lớn, tăng dần nghiêm ngặt). Chọn công ty cạnh tranh có sẵn
(Thiên Minh Phát, Đại Phát Đạt, Song Phương, Nguyễn Hà — kèm logo và phong
cách trình bày/văn phong riêng) hoặc nhập tay; không lưu vào Google Sheets.
"""
import io
import re
import zipfile
from datetime import date

import pandas as pd
import streamlit as st

from core import db
from core.config import (COMPANY, COMPETITIVE_FACTORS, COMPETITOR_COMPANIES,
                         ROOT_DIR, can)
from core.docx_gen import build_quote_docx
from core.pdf_gen import build_quote_pdf
from core.utils import competitive_unit_prices, format_currency, remove_accents, safe_float, today_vn
from views.common import cart_editor, customer_picker, fmt_money, reset_cart


def _slug(text):
    slug = re.sub(r"[^A-Za-z0-9]+", "_", remove_accents(str(text or ""))).strip("_")
    return slug[:40] or "DonVi"


def _terms(validity_days, delivery, payment):
    terms = []
    if validity_days:
        terms.append(f"Báo giá có hiệu lực trong {int(validity_days)} ngày kể từ ngày phát hành.")
    if delivery:
        terms.append(f"Thời gian giao hàng: {delivery}.")
    if payment:
        terms.append(f"Điều khoản thanh toán: {payment}.")
    terms.append("Đơn giá trên đã bao gồm thuế GTGT theo mức ghi trong bảng.")
    return terms


def _competitor_form(tag, factor):
    """Chọn công ty cạnh tranh có sẵn (tự điền thông tin + logo + phong cách)
    hoặc nhập tay. Mọi ô vẫn sửa được trước khi tạo báo giá."""
    options = [c["short_name"] for c in COMPETITOR_COMPANIES] + ["-- Nhập tay --"]
    sel = st.selectbox("Chọn công ty báo giá", options, key=f"comp{tag}_company")
    preset = next((c for c in COMPETITOR_COMPANIES if c["short_name"] == sel), None)
    base = preset or {}
    key_tag = f"{tag}_{sel}"
    st.caption(f"Đơn giá tự tính = đơn giá An Lộc Phát × {factor}, làm tròn theo độ lớn."
               + (f" Phong cách riêng của {sel}: tiêu đề \"{preset['title']}\", "
                  "màu và văn phong theo mẫu công ty." if preset else
                  " Thông tin nhập tay, không lưu lại."))
    if preset and (ROOT_DIR / preset["logo"]).exists():
        st.image(str(ROOT_DIR / preset["logo"]), width=110)
    c1, c2 = st.columns(2)
    name = c1.text_input("Tên đơn vị *", value=base.get("name", ""),
                         key=f"comp{key_tag}_name", placeholder="VD: CÔNG TY TNHH ...")
    mst = c2.text_input("Mã số thuế", value=base.get("mst", ""), key=f"comp{key_tag}_mst")
    address = st.text_input("Địa chỉ", value=base.get("address", ""),
                            key=f"comp{key_tag}_address")
    c3, c4 = st.columns(2)
    phone = c3.text_input("Điện thoại", value=base.get("phone", ""),
                          key=f"comp{key_tag}_phone")
    email = c4.text_input("Email", value=base.get("email", ""), key=f"comp{key_tag}_email")
    c5, c6 = st.columns(2)
    bank_no = c5.text_input("Số tài khoản", value=base.get("bank_no", ""),
                            key=f"comp{key_tag}_bank_no")
    bank_name = c6.text_input("Ngân hàng", value=base.get("bank_name", ""),
                              key=f"comp{key_tag}_bank_name")
    c7, c8 = st.columns(2)
    rep_name = c7.text_input("Người đại diện", value=base.get("rep_name", ""),
                             key=f"comp{key_tag}_rep")
    rep_role = c8.text_input("Chức vụ", value=base.get("rep_role", "Giám đốc"),
                             key=f"comp{key_tag}_role")
    default_number = (f"{preset['number_prefix']}-{today_vn().strftime('%y%m%d')}"
                      if preset else "")
    c9, c10, c11 = st.columns(3)
    number = c9.text_input("Số báo giá", value=default_number,
                           key=f"comp{key_tag}_number", placeholder="VD: 012/BG-2026")
    qdate = c10.date_input("Ngày báo giá", value=today_vn(), key=f"comp{key_tag}_date")
    validity = c11.number_input("Hiệu lực (ngày)", min_value=1,
                                value=int(base.get("validity_days", 15)),
                                key=f"comp{key_tag}_validity")
    delivery = st.text_input("Thời gian giao hàng", value=base.get("delivery", ""),
                             key=f"comp{key_tag}_delivery",
                             placeholder="VD: 07 - 10 ngày làm việc kể từ ngày xác nhận đơn")
    payment = st.text_input("Điều khoản thanh toán", value=base.get("payment", ""),
                            key=f"comp{key_tag}_payment",
                            placeholder="VD: Tạm ứng 50%, thanh toán phần còn lại sau nghiệm thu")
    company = {
        "name": name.strip(), "short_name": base.get("short_name", name.strip()),
        "address": address.strip(), "mst": mst.strip(),
        "phone": phone.strip(), "email": email.strip(),
        "bank_no": bank_no.strip(), "bank_name": bank_name.strip(),
        "rep_name": rep_name.strip(), "rep_role": rep_role.strip(),
        "logo": base.get("logo"), "color": base.get("color"),
        "closing": base.get("closing"),
    }
    meta = {"number": number.strip(), "date": qdate,
            "title": base.get("title", "BÁO GIÁ"),
            "intro": base.get("intro"),
            "terms": _terms(validity, delivery.strip(), payment.strip())}
    return company, meta


def render(ctx):
    st.header("⚖️ Báo giá cạnh tranh")
    if not can(ctx["role"], "competitive"):
        st.error("Chức năng này chỉ dành cho Admin.")
        return
    st.caption("Một giỏ hàng, ba bản báo giá: An Lộc Phát (giá gốc), "
               "đơn vị 2 (×1.1), đơn vị 3 (×1.15).")

    customer = customer_picker("comp", with_extra=True)

    # --- Nguồn giỏ hàng: nhập tay hoặc lấy từ đơn có sẵn ---
    source = st.radio("Giỏ hàng", ["Nhập tay", "Lấy từ đơn hàng có sẵn"],
                      horizontal=True, key="comp_source")
    if source == "Lấy từ đơn hàng có sẵn":
        orders = db.fetch_orders()
        if orders:
            labels = [f"{o.get('order_id')} - {(o.get('customer') or {}).get('name','')}"
                      for o in orders]
            sel = st.selectbox("Chọn đơn hàng", labels, key="comp_order_sel")
            if st.button("⬇️ Nạp giỏ hàng từ đơn đã chọn"):
                order = orders[labels.index(sel)]
                rows = [{
                    "name": it.get("name", ""), "unit": it.get("unit", ""),
                    "qty": safe_float(it.get("qty")), "price": safe_float(it.get("price")),
                    "cost": 0.0, "vat_rate": safe_float(it.get("vat_rate")),
                } for it in (order.get("items") or [])]
                if rows:
                    st.session_state["cart_competitive"] = pd.DataFrame(rows)
                    st.session_state.pop("editor_competitive", None)
                    st.success(f"Đã nạp {len(rows)} dòng hàng từ đơn {order.get('order_id')}. "
                               "Bạn có thể chỉnh lại đơn giá An Lộc Phát bên dưới.")
                    st.rerun()
                else:
                    st.warning("Đơn này không có dòng hàng nào.")
        else:
            st.info("Chưa có đơn hàng nào để lấy giỏ hàng.")

    st.subheader("Giỏ hàng — đơn giá An Lộc Phát")
    items, totals = cart_editor("competitive", with_cost=False)

    # --- Bảng so sánh giá ---
    comp_items = [[], []]
    for it in items:
        p1, p2 = competitive_unit_prices(it["price"], COMPETITIVE_FACTORS)
        comp_items[0].append(dict(it, price=p1))
        comp_items[1].append(dict(it, price=p2))

    def grand_of(lst):
        return sum(it["qty"] * it["price"] * (1 + it["vat_rate"] / 100) for it in lst)

    if items:
        st.subheader("So sánh đơn giá")
        compare_df = pd.DataFrame([{
            "Hạng mục": it["name"], "ĐVT": it["unit"], "SL": it["qty"],
            "An Lộc Phát": it["price"],
            "Đơn vị 2 (×1.1)": comp_items[0][i]["price"],
            "Đơn vị 3 (×1.15)": comp_items[1][i]["price"],
        } for i, it in enumerate(items)])
        st.dataframe(fmt_money(compare_df, ["SL", "An Lộc Phát", "Đơn vị 2 (×1.1)", "Đơn vị 3 (×1.15)"]),
                     use_container_width=True, hide_index=True)
        g0, g1, g2 = grand_of(items), grand_of(comp_items[0]), grand_of(comp_items[1])
        c1, c2, c3 = st.columns(3)
        c1.metric("Tổng An Lộc Phát (gồm VAT)", format_currency(g0) + " VNĐ")
        c2.metric("Tổng đơn vị 2", format_currency(g1) + " VNĐ",
                  delta=f"+{format_currency(g1 - g0)}" if g0 else None)
        c3.metric("Tổng đơn vị 3", format_currency(g2) + " VNĐ",
                  delta=f"+{format_currency(g2 - g0)}" if g0 else None)

    # --- Thông tin 3 bản báo giá ---
    tab_alp, tab_2, tab_3 = st.tabs(
        ["🏢 An Lộc Phát (giá gốc)", "Đơn vị 2 (×1.1)", "Đơn vị 3 (×1.15)"])
    with tab_alp:
        c1, c2, c3 = st.columns(3)
        alp_number = c1.text_input(
            "Số báo giá", value=f"BG/ALP-{today_vn().strftime('%y%m%d')}",
            key="comp_alp_number")
        alp_date = c2.date_input("Ngày báo giá", value=today_vn(), key="comp_alp_date")
        alp_validity = c3.number_input("Hiệu lực (ngày)", min_value=1, value=15,
                                       key="comp_alp_validity")
        alp_delivery = st.text_input(
            "Thời gian giao hàng", key="comp_alp_delivery",
            value="05 - 07 ngày làm việc kể từ ngày xác nhận đơn và nhận tạm ứng (nếu có)")
        alp_payment = st.text_input(
            "Điều khoản thanh toán", key="comp_alp_payment",
            value="Thanh toán 100% sau khi giao hàng và nghiệm thu, hoặc theo thỏa thuận riêng")
    with tab_2:
        company2, meta2 = _competitor_form("2", COMPETITIVE_FACTORS[0])
    with tab_3:
        company3, meta3 = _competitor_form("3", COMPETITIVE_FACTORS[1])

    if st.button("📄 Tạo 3 bản báo giá (PDF + Word)", type="primary", use_container_width=True):
        problems = []
        if not customer["name"]:
            problems.append("thiếu tên khách hàng nhận báo giá")
        if not items:
            problems.append("giỏ hàng trống")
        if not company2["name"]:
            problems.append("thiếu tên đơn vị 2")
        if not company3["name"]:
            problems.append("thiếu tên đơn vị 3")
        if company2["name"] and company2["name"] == company3["name"]:
            problems.append("đơn vị 2 và đơn vị 3 đang trùng một công ty")
        if problems:
            st.warning("Chưa tạo được: " + "; ".join(problems) + ".")
            return

        alp_intro = f"{COMPANY['short_name']} trân trọng gửi Quý khách báo giá các hạng mục sau:"
        alp_terms = _terms(alp_validity, alp_delivery.strip(), alp_payment.strip())
        intro2 = meta2.get("intro") or f"{company2['name']} trân trọng gửi Quý khách báo giá các hạng mục sau:"
        intro3 = meta3.get("intro") or f"{company3['name']} trân trọng gửi Quý khách báo giá các hạng mục sau:"
        pdf_alp = build_quote_pdf(
            COMPANY, customer, items, number=alp_number.strip(),
            date_str=alp_date.strftime("%d/%m/%Y"), intro=alp_intro,
            terms=alp_terms, show_stamp=True, use_header_image=True)
        pdf_2 = build_quote_pdf(
            company2, customer, comp_items[0], number=meta2["number"],
            title=meta2.get("title", "BÁO GIÁ"),
            date_str=meta2["date"].strftime("%d/%m/%Y"), intro=intro2,
            terms=meta2["terms"])
        pdf_3 = build_quote_pdf(
            company3, customer, comp_items[1], number=meta3["number"],
            title=meta3.get("title", "BÁO GIÁ"),
            date_str=meta3["date"].strftime("%d/%m/%Y"), intro=intro3,
            terms=meta3["terms"])
        docx_alp = build_quote_docx(
            COMPANY, customer, items, number=alp_number.strip(),
            date_str=alp_date.strftime("%d/%m/%Y"), intro=alp_intro, terms=alp_terms)
        docx_2 = build_quote_docx(
            company2, customer, comp_items[0], number=meta2["number"],
            title=meta2.get("title", "BÁO GIÁ"),
            date_str=meta2["date"].strftime("%d/%m/%Y"), intro=intro2, terms=meta2["terms"])
        docx_3 = build_quote_docx(
            company3, customer, comp_items[1], number=meta3["number"],
            title=meta3.get("title", "BÁO GIÁ"),
            date_str=meta3["date"].strftime("%d/%m/%Y"), intro=intro3, terms=meta3["terms"])

        files = [
            (f"BaoGia_AnLocPhat_{_slug(alp_number)}.pdf", pdf_alp),
            (f"BaoGia_{_slug(company2['name'])}.pdf", pdf_2),
            (f"BaoGia_{_slug(company3['name'])}.pdf", pdf_3),
            (f"BaoGia_AnLocPhat_{_slug(alp_number)}.docx", docx_alp),
            (f"BaoGia_{_slug(company2['name'])}.docx", docx_2),
            (f"BaoGia_{_slug(company3['name'])}.docx", docx_3),
        ]
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for filename, data in files:
                zf.writestr(filename, data)
        st.session_state["competitive_files"] = files
        st.session_state["competitive_zip"] = zip_buffer.getvalue()
        db.audit(ctx["username"], "Xuất báo giá cạnh tranh",
                 f"Khách {customer['name']}, tổng An Lộc Phát "
                 f"{format_currency(grand_of(items))} VNĐ")
        st.success("Đã tạo xong 3 bản báo giá (PDF + Word). Tải xuống bên dưới.")

    if "competitive_files" in st.session_state:
        st.subheader("Tải xuống")
        for filename, data in st.session_state["competitive_files"]:
            mime = ("application/pdf" if filename.endswith(".pdf")
                    else "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            st.download_button(f"⬇️ {filename}", data=data, file_name=filename,
                               mime=mime, use_container_width=True,
                               key=f"dl_{filename}")
        st.download_button("⬇️ Tải tất cả PDF + Word (.zip)",
                           data=st.session_state["competitive_zip"],
                           file_name="BaoGiaCanhTranh.zip", mime="application/zip",
                           use_container_width=True)
        if st.button("🧹 Xóa giỏ hàng để làm bộ mới"):
            reset_cart("competitive")
            st.session_state.pop("competitive_files", None)
            st.session_state.pop("competitive_zip", None)
            st.rerun()
