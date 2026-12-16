"""Thành phần giao diện dùng chung: giỏ hàng, chọn khách, xuất Excel."""
import io

import pandas as pd
import streamlit as st

from core import db
from core.utils import format_currency, safe_float

CART_COLUMNS = ["name", "unit", "qty", "price", "cost", "vat_rate"]


def empty_cart(rows=5, vat_default=8):
    return pd.DataFrame({
        "name": [""] * rows,
        "unit": [""] * rows,
        "qty": [0.0] * rows,
        "price": [0.0] * rows,
        "cost": [0.0] * rows,
        "vat_rate": [float(vat_default)] * rows,
    })


def cart_editor(key, with_cost=True, vat_default=8, height=240):
    """Bảng nhập giỏ hàng. Trả về (items, totals).

    items: list dict name/unit/qty/price/cost/vat_rate (chỉ dòng hợp lệ).
    totals: subtotal, vat_total, grand, total_cost, profit.
    """
    state_key = f"cart_{key}"
    if state_key not in st.session_state:
        st.session_state[state_key] = empty_cart(vat_default=vat_default)

    col_config = {
        "name": st.column_config.TextColumn("Tên hàng hóa / dịch vụ", width="large"),
        "unit": st.column_config.TextColumn("ĐVT", width="small"),
        "qty": st.column_config.NumberColumn("Số lượng", min_value=0, format="%.2f"),
        "price": st.column_config.NumberColumn("Đơn giá (chưa VAT)", min_value=0, format="%,.0f"),
        "vat_rate": st.column_config.NumberColumn("VAT %", min_value=0, max_value=100, format="%.1f"),
    }
    if with_cost:
        col_config["cost"] = st.column_config.NumberColumn("Giá vốn", min_value=0, format="%,.0f")
    columns = CART_COLUMNS if with_cost else [c for c in CART_COLUMNS if c != "cost"]

    edited = st.data_editor(
        st.session_state[state_key][columns],
        key=f"editor_{key}",
        num_rows="dynamic",
        use_container_width=True,
        height=height,
        column_config=col_config,
        hide_index=True,
    )
    # Giữ lại trạng thái đầy đủ (kể cả cột cost khi ẩn)
    full = edited.copy()
    if "cost" not in full.columns:
        full["cost"] = 0.0
    st.session_state[state_key] = full[CART_COLUMNS]

    items = []
    for _, row in full.iterrows():
        name = str(row.get("name") or "").strip()
        qty = safe_float(row.get("qty"))
        if not name or name.lower() == "nan" or qty <= 0:
            continue
        items.append({
            "name": name,
            "unit": str(row.get("unit") or "").strip(),
            "qty": qty,
            "price": safe_float(row.get("price")),
            "cost": safe_float(row.get("cost")),
            "vat_rate": safe_float(row.get("vat_rate")),
        })

    subtotal = sum(it["qty"] * it["price"] for it in items)
    vat_total = sum(it["qty"] * it["price"] * it["vat_rate"] / 100 for it in items)
    total_cost = sum(it["qty"] * it["cost"] for it in items)
    totals = {
        "subtotal": subtotal,
        "vat_total": vat_total,
        "grand": subtotal + vat_total,
        "total_cost": total_cost,
        "profit": subtotal - total_cost,
    }
    return items, totals


def reset_cart(key, vat_default=8):
    st.session_state[f"cart_{key}"] = empty_cart(vat_default=vat_default)
    st.session_state.pop(f"editor_{key}", None)


def totals_preview(totals, extra_lines=None):
    """Hiển thị khối tổng tiền bên phải giỏ hàng."""
    lines = [
        ("Cộng tiền hàng (chưa VAT)", totals["subtotal"]),
        ("Thuế GTGT", totals["vat_total"]),
        ("**Tổng thanh toán**", totals["grand"]),
    ]
    if extra_lines:
        lines += extra_lines
    for label, value in lines:
        st.markdown(f"{label}: **{format_currency(value)} VNĐ**")


def customer_picker(prefix, with_extra=False):
    """Chọn khách có sẵn hoặc nhập tay. Trả về dict name/phone/address
    (+ contact/mst nếu with_extra=True)."""
    customers = db.fetch_customers()
    options = ["-- Khách mới / nhập tay --"] + [
        f"{c.get('name', '')} - {c.get('phone', '')}" for c in customers
        if str(c.get("name", "")).strip()
    ]
    sel = st.selectbox("Khách hàng có sẵn", options, key=f"{prefix}_sel")
    base = {"name": "", "phone": "", "address": ""}
    if sel != options[0]:
        idx = options.index(sel) - 1
        c = customers[idx]
        base = {
            "name": str(c.get("name", "")),
            "phone": str(c.get("phone", "")),
            "address": str(c.get("address", "")),
        }
    tag = sel  # đổi lựa chọn -> ô nhập reset theo khách đã chọn
    c1, c2 = st.columns(2)
    name = c1.text_input("Tên khách hàng / công ty *", value=base["name"],
                         key=f"{prefix}_name_{tag}")
    phone = c2.text_input("Số điện thoại", value=base["phone"],
                          key=f"{prefix}_phone_{tag}")
    address = st.text_input("Địa chỉ", value=base["address"],
                            key=f"{prefix}_address_{tag}")
    result = {"name": name.strip(), "phone": phone.strip(), "address": address.strip()}
    if with_extra:
        c3, c4 = st.columns(2)
        result["contact"] = c3.text_input("Người nhận / người đại diện",
                                          key=f"{prefix}_contact_{tag}").strip()
        result["mst"] = c4.text_input("Mã số thuế",
                                      key=f"{prefix}_mst_{tag}").strip()
    return result


def excel_bytes(df, sheet_name="Data"):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    return buffer.getvalue()


def fmt_money(df, columns):
    """Bản sao DataFrame với các cột tiền định dạng phân cách hàng ngàn (1.234.567)
    để hiển thị. File Excel xuất ra vẫn giữ số gốc để kế toán tính toán."""
    display = df.copy()
    for col in columns:
        if col in display.columns:
            display[col] = display[col].apply(
                lambda v: format_currency(v) if isinstance(v, (int, float)) else v)
    return display
