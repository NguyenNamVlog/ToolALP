"""Màn hình Sổ quỹ: tồn quỹ TM/CK, nhập thu chi (Kế toán/Admin), lọc & xuất Excel."""
from collections import defaultdict
from datetime import date, timedelta

import pandas as pd
import streamlit as st

from core import db
from core.config import can
from core.utils import format_currency, parse_date, safe_float, today_vn
from views.common import excel_bytes, fmt_money


def _balance(rows, method=None):
    total = 0.0
    for r in rows:
        if method and str(r.get("TM/CK")) != method:
            continue
        amount = safe_float(r.get("Amount"))
        total += amount if str(r.get("Content")) == "Thu" else -amount
    return total


def render(ctx):
    st.header("💵 Sổ quỹ — Thu chi & tiền mặt")
    if not can(ctx["role"], "cashbook_view"):
        st.error("Bạn không có quyền truy cập sổ quỹ.")
        return

    rows = db.fetch_cashbook()
    c1, c2, c3 = st.columns(3)
    c1.metric("Tồn quỹ tiền mặt (TM)", format_currency(_balance(rows, "TM")) + " VNĐ")
    c2.metric("Tồn quỹ chuyển khoản (CK)", format_currency(_balance(rows, "CK")) + " VNĐ")
    c3.metric("Tổng tồn quỹ", format_currency(_balance(rows)) + " VNĐ")

    # --- Nhập thu chi ---
    if can(ctx["role"], "cashbook_entry"):
        with st.expander("➕ Nhập khoản thu / chi", expanded=True):
            with st.form("cash_entry", clear_on_submit=True):
                f1, f2, f3 = st.columns(3)
                entry_date = f1.date_input("Ngày", value=today_vn())
                type_ = f2.selectbox("Loại", ["Thu", "Chi"])
                method = f3.selectbox("Hình thức", ["TM", "CK"],
                                      format_func=lambda m: "Tiền mặt" if m == "TM" else "Chuyển khoản")
                f4, f5 = st.columns([1, 2])
                amount = f4.number_input("Số tiền (VNĐ)", min_value=0.0, step=1000.0, format="%.0f")
                note = f5.text_input("Nội dung / ghi chú",
                                     placeholder="VD: Thu tiền mặt khách A, Chi mua vật tư...")
                submitted = st.form_submit_button("💾 Ghi sổ quỹ", type="primary")
            if submitted:
                if amount <= 0 or not note.strip():
                    st.warning("Vui lòng nhập số tiền lớn hơn 0 và nội dung.")
                elif db.add_cash_log(entry_date.strftime("%Y-%m-%d"), type_, amount,
                                     method, note.strip()):
                    db.audit(ctx["username"], f"Sổ quỹ {type_}",
                             f"{format_currency(amount)} VNĐ ({method}) - {note.strip()}")
                    st.success(f"Đã ghi {type_} {format_currency(amount)} VNĐ ({method}).")
                    st.rerun()
                else:
                    st.error("Không ghi được vào sổ quỹ.")

    # --- Lọc & bảng kê ---
    st.subheader("Bảng kê thu chi")
    f1, f2, f3 = st.columns(3)
    method_filter = f1.selectbox("Hình thức", ["Tất cả", "TM", "CK"], key="cash_method")
    type_filter = f2.selectbox("Loại", ["Tất cả", "Thu", "Chi"], key="cash_type")
    keyword = f3.text_input("Tìm theo nội dung", key="cash_kw").strip().lower()
    use_date = st.checkbox("Lọc theo khoảng ngày", key="cash_use_date")
    date_range = st.date_input(
        "Khoảng ngày", value=(today_vn() - timedelta(days=90), today_vn()),
        key="cash_dates", disabled=not use_date)

    filtered = []
    for r in rows:
        if method_filter != "Tất cả" and str(r.get("TM/CK")) != method_filter:
            continue
        if type_filter != "Tất cả" and str(r.get("Content")) != type_filter:
            continue
        if keyword and keyword not in str(r.get("Note", "")).lower():
            continue
        if use_date and isinstance(date_range, tuple) and len(date_range) == 2:
            d = parse_date(r.get("Date"))
            if d is None or not (date_range[0] <= d <= date_range[1]):
                continue
        filtered.append(r)

    if filtered:
        df = pd.DataFrame([{
            "Ngày": r.get("Date", ""), "Loại": r.get("Content", ""),
            "Số tiền": safe_float(r.get("Amount")),
            "Hình thức": r.get("TM/CK", ""), "Nội dung": r.get("Note", ""),
        } for r in filtered]).sort_values("Ngày", ascending=False)
        thu = df.loc[df["Loại"] == "Thu", "Số tiền"].sum()
        chi = df.loc[df["Loại"] == "Chi", "Số tiền"].sum()
        st.caption(f"{len(df)} dòng | Thu: {format_currency(thu)} VNĐ | "
                   f"Chi: {format_currency(chi)} VNĐ | "
                   f"Chênh lệch: {format_currency(thu - chi)} VNĐ")
        st.dataframe(fmt_money(df, ["Số tiền"]), use_container_width=True, hide_index=True)
        st.download_button("⬇️ Xuất Excel bảng kê", data=excel_bytes(df, "SoQuy"),
                           file_name="so_quy.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("Không có dòng thu chi nào khớp bộ lọc.")

    # --- Tổng hợp theo tháng ---
    if rows:
        st.subheader("Tổng hợp thu chi theo tháng")
        monthly = defaultdict(lambda: {"Thu": 0.0, "Chi": 0.0})
        for r in rows:
            d = parse_date(r.get("Date"))
            if not d:
                continue
            key = d.strftime("%Y-%m")
            if str(r.get("Content")) == "Thu":
                monthly[key]["Thu"] += safe_float(r.get("Amount"))
            else:
                monthly[key]["Chi"] += safe_float(r.get("Amount"))
        mdf = pd.DataFrame([
            {"Tháng": k, "Thu": v["Thu"], "Chi": v["Chi"], "Chênh lệch": v["Thu"] - v["Chi"]}
            for k, v in sorted(monthly.items())[-12:]
        ])
        st.dataframe(fmt_money(mdf, ["Thu", "Chi", "Chênh lệch"]),
                     use_container_width=True, hide_index=True)
