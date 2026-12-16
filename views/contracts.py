"""Màn hình Hợp đồng & chứng từ: tạo trọn bộ 5 văn bản, danh sách, xuất lại."""
from datetime import date

import pandas as pd
import streamlit as st

from core import db
from core.config import can
from core.docx_gen import build_contract_bundle
from core.utils import format_currency, parse_date, safe_float
from views.common import cart_editor, customer_picker, fmt_money, reset_cart, totals_preview


def render(ctx):
    st.header("📑 Hợp đồng & chứng từ")
    tabs = []
    if can(ctx["role"], "contracts_create"):
        tabs.append("Tạo hồ sơ mới")
    if can(ctx["role"], "contracts_view"):
        tabs.append("Danh sách hợp đồng")
    if not tabs:
        st.error("Bạn không có quyền truy cập mục này.")
        return
    tab_objs = st.tabs(tabs)
    for tab, name in zip(tab_objs, tabs):
        with tab:
            if name == "Tạo hồ sơ mới":
                _create(ctx)
            else:
                _list(ctx)


def _create(ctx):
    numbers = db.next_contract_numbers()
    st.info(f"Số hồ sơ tiếp theo: **{numbers['so_hd']}** "
            f"(BBGN {numbers['so_bbgn']}, BBNT {numbers['so_bbnt']}, "
            f"ĐNTT {numbers['so_dntt']}, BBTL {numbers['so_bbtl']})")

    customer = customer_picker("contract", with_extra=True)
    c1, c2, c3 = st.columns(3)
    chuc_vu = c1.text_input("Chức vụ người đại diện", key="contract_chucvu",
                            placeholder="Giám đốc")
    email_kh = c2.text_input("Email khách hàng", key="contract_email")
    ngay_ky = c3.date_input("Ngày ký", value=date.today(), key="contract_date")

    st.subheader("Hạng mục hợp đồng")
    items, totals = cart_editor("contract", with_cost=False)
    totals_preview(totals)

    c4, c5 = st.columns(2)
    dot1_pct = c4.number_input("Tạm ứng đợt 1 (%)", min_value=0.0, max_value=100.0,
                               value=50.0, step=5.0, key="contract_dot1")
    dot1_amt = totals["grand"] * dot1_pct / 100
    dot2_pct = 100 - dot1_pct
    dot2_amt = totals["grand"] - dot1_amt
    c5.markdown(f"Đợt 1: **{format_currency(dot1_amt)} VNĐ**  \n"
                f"Đợt 2 ({format_currency(dot2_pct)}%): **{format_currency(dot2_amt)} VNĐ**")

    thoi_gian_giao = st.text_input(
        "Thời gian giao hàng", key="contract_delivery_time",
        value="05 - 07 ngày làm việc kể từ ngày ký hợp đồng và nhận tạm ứng đợt 1")
    dia_diem_giao = st.text_input("Địa điểm giao hàng", key="contract_delivery_place",
                                  placeholder="Địa chỉ giao hàng")
    with st.expander("Thông tin thanh lý (dùng cho biên bản thanh lý)"):
        thanh_ly_reason = st.text_input(
            "Lý do thanh lý", key="contract_ly_reason",
            value="Hai bên đã hoàn thành đầy đủ nghĩa vụ theo hợp đồng")
        thanh_ly_note = st.text_input("Ghi chú thanh lý", key="contract_ly_note",
                                      value="Không có phát sinh")

    if st.button("📄 Tạo hồ sơ Word & lưu", type="primary", use_container_width=True):
        if not customer["name"]:
            st.warning("Vui lòng nhập tên khách hàng.")
            return
        if not items:
            st.warning("Chưa có hạng mục nào trong hợp đồng.")
            return
        c_data = {
            **numbers,
            "ngay_ky": ngay_ky,
            "ten_kh": customer["name"],
            "dia_chi_kh": customer["address"],
            "mst_kh": customer.get("mst", ""),
            "sdt_kh": customer["phone"],
            "email_kh": email_kh.strip(),
            "nguoi_dd": customer.get("contact", ""),
            "chuc_vu": chuc_vu.strip(),
            "items": items,
            "tong_tien": totals["grand"],
            "vat_total": totals["vat_total"],
            "dot1_pct": dot1_pct, "dot1_amt": dot1_amt,
            "dot2_pct": dot2_pct, "dot2_amt": dot2_amt,
            "thoi_gian_giao": thoi_gian_giao.strip(),
            "dia_diem_giao": dia_diem_giao.strip(),
            "thanh_ly_reason": thanh_ly_reason.strip(),
            "thanh_ly_note": thanh_ly_note.strip(),
        }
        docx_bytes = build_contract_bundle(c_data)
        extra_info = {k: c_data[k] for k in (
            "so_bbgn", "so_bbnt", "so_dntt", "so_bbtl", "dia_chi_kh", "sdt_kh",
            "email_kh", "chuc_vu", "vat_total", "dot1_pct", "dot2_pct",
            "thoi_gian_giao", "dia_diem_giao", "thanh_ly_reason", "thanh_ly_note")}
        saved = db.save_contract({
            "so_hd": numbers["so_hd"],
            "ngay_ky": ngay_ky.strftime("%Y-%m-%d"),
            "khach_hang": customer["name"],
            "mst": customer.get("mst", ""),
            "nguoi_dd": customer.get("contact", ""),
            "tong_tien": totals["grand"],
            "dot1_amt": dot1_amt, "dot2_amt": dot2_amt,
            "items": items, "extra_info": extra_info,
        })
        if saved:
            db.save_customer(customer["name"], customer["phone"], customer["address"])
            db.audit(ctx["username"], "Tạo hợp đồng",
                     f"{numbers['so_hd']} - {customer['name']} - "
                     f"{format_currency(totals['grand'])} VNĐ")
            st.success(f"Đã lưu hợp đồng {numbers['so_hd']} và tạo trọn bộ 5 văn bản.")
        else:
            st.warning(f"Số hợp đồng {numbers['so_hd']} đã tồn tại (có thể vừa được tạo "
                       "bởi người khác). File Word vẫn tải được bên dưới; hãy tải lại "
                       "trang để lấy số mới rồi tạo lại để lưu đúng số.")
        st.session_state["last_contract_docx"] = (numbers["so_hd"], docx_bytes)
        reset_cart("contract")

    if "last_contract_docx" in st.session_state:
        so_hd, docx_bytes = st.session_state["last_contract_docx"]
        st.download_button(
            f"⬇️ Tải hồ sơ Word {so_hd} (HĐMB + BBGN + BBNT + ĐNTT + BBTL)",
            data=docx_bytes,
            file_name=f"HoSo_{so_hd.replace('/', '-')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True)


def _list(ctx):
    contracts = db.fetch_contracts()
    if not contracts:
        st.info("Chưa có hợp đồng nào được lưu.")
        return
    df = pd.DataFrame([{
        "Số HĐ": c.get("so_hd", ""), "Ngày ký": c.get("ngay_ky", ""),
        "Khách hàng": c.get("khach_hang", ""), "MST": c.get("mst", ""),
        "Người đại diện": c.get("nguoi_dd", ""),
        "Tổng tiền": safe_float(c.get("tong_tien")),
        "Đợt 1": safe_float(c.get("dot1_amt")),
        "Đợt 2": safe_float(c.get("dot2_amt")),
    } for c in contracts])
    st.dataframe(fmt_money(df, ["Tổng tiền", "Đợt 1", "Đợt 2"]),
                 use_container_width=True, hide_index=True)

    labels = [f"{c.get('so_hd')} - {c.get('khach_hang')}" for c in contracts]
    sel = st.selectbox("Chọn hợp đồng để xuất lại hồ sơ Word", labels, key="contract_list_sel")
    contract = contracts[labels.index(sel)]
    if st.button("📄 Xuất lại hồ sơ Word"):
        extra = contract.get("extra_info", {}) or {}
        ngay_ky = parse_date(contract.get("ngay_ky")) or date.today()
        c_data = {
            "so_hd": contract.get("so_hd", ""),
            "so_bbgn": extra.get("so_bbgn", ""), "so_bbnt": extra.get("so_bbnt", ""),
            "so_dntt": extra.get("so_dntt", ""), "so_bbtl": extra.get("so_bbtl", ""),
            "ngay_ky": ngay_ky,
            "ten_kh": contract.get("khach_hang", ""),
            "dia_chi_kh": extra.get("dia_chi_kh", ""),
            "mst_kh": contract.get("mst", ""),
            "sdt_kh": extra.get("sdt_kh", ""),
            "email_kh": extra.get("email_kh", ""),
            "nguoi_dd": contract.get("nguoi_dd", ""),
            "chuc_vu": extra.get("chuc_vu", ""),
            "items": contract.get("items", []),
            "tong_tien": safe_float(contract.get("tong_tien")),
            "vat_total": safe_float(extra.get("vat_total")),
            "dot1_pct": safe_float(extra.get("dot1_pct")),
            "dot1_amt": safe_float(contract.get("dot1_amt")),
            "dot2_pct": safe_float(extra.get("dot2_pct")),
            "dot2_amt": safe_float(contract.get("dot2_amt")),
            "thoi_gian_giao": extra.get("thoi_gian_giao", ""),
            "dia_diem_giao": extra.get("dia_diem_giao", ""),
            "thanh_ly_reason": extra.get("thanh_ly_reason", ""),
            "thanh_ly_note": extra.get("thanh_ly_note", ""),
        }
        st.session_state["reexport_docx"] = (
            contract.get("so_hd", ""), build_contract_bundle(c_data))
        db.audit(ctx["username"], "Xuất lại hồ sơ hợp đồng", str(contract.get("so_hd", "")))

    if "reexport_docx" in st.session_state:
        so_hd, docx_bytes = st.session_state["reexport_docx"]
        st.download_button(
            f"⬇️ Tải hồ sơ Word {so_hd}", data=docx_bytes,
            file_name=f"HoSo_{str(so_hd).replace('/', '-')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True)
