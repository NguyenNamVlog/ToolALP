"""Màn hình Tổng quan: KPI, biểu đồ doanh thu, công nợ, P&L, chi hoa hồng."""
from collections import defaultdict
from datetime import date, timedelta

import pandas as pd
import plotly.express as px
import streamlit as st

from core import db
from core.config import COMMISSION_UNPAID_STATUS, COMPANY, DEBT_STATUSES, can
from core.docx_gen import build_debt_letter_docx, build_report_docx
from core.pdf_gen import build_debt_letter_pdf
from core.utils import format_currency, parse_date, safe_float, today_vn
from views.common import excel_bytes, fmt_money

CONFIRMED_STATUSES = ["Thiết kế", "Sản xuất", "Giao hàng", "Công nợ", "Hoàn thành"]
ACTIVE_STATUSES = ["Thiết kế", "Sản xuất", "Giao hàng", "Công nợ"]


def _scope_orders(ctx, orders):
    """Nhân viên kinh doanh chỉ thấy số liệu của mình; Admin/Kế toán thấy tất cả."""
    if ctx["role"] == "staff":
        from core.config import USERNAME_TO_STAFF
        my_name = USERNAME_TO_STAFF.get(ctx["username"])
        if my_name:
            return [o for o in orders
                    if (o.get("financial") or {}).get("staff") == my_name]
    return orders


def render(ctx):
    st.header("📊 Tổng quan")
    role = ctx["role"]
    orders = _scope_orders(ctx, db.fetch_orders())
    today = today_vn()
    month_key = today.strftime("%Y-%m")

    confirmed = [o for o in orders if o.get("status") in CONFIRMED_STATUSES]
    revenue_month = sum(safe_float((o.get("financial") or {}).get("total"))
                        for o in confirmed if str(o.get("date", ""))[:7] == month_key)
    active = [o for o in orders if o.get("status") in ACTIVE_STATUSES]
    total_debt = sum(safe_float((o.get("financial") or {}).get("debt"))
                     for o in orders if o.get("status") in DEBT_STATUSES)

    cols = st.columns(4)
    cols[0].metric("Doanh thu tháng này", format_currency(revenue_month) + " VNĐ")
    cols[1].metric("Đơn đang xử lý", len(active))
    cols[2].metric("Tổng công nợ", format_currency(total_debt) + " VNĐ")
    if can(role, "cashbook_view"):
        cash = db.fetch_cashbook()
        balance = sum(safe_float(r.get("Amount")) if str(r.get("Content")) == "Thu"
                      else -safe_float(r.get("Amount")) for r in cash)
        cols[3].metric("Tồn quỹ (TM + CK)", format_currency(balance) + " VNĐ")
    else:
        unpaid_comm = sum(safe_float((o.get("financial") or {}).get("total_comm"))
                          for o in orders
                          if o.get("status") == COMMISSION_UNPAID_STATUS
                          and (o.get("financial") or {}).get("commission_status") == "Chưa chi")
        cols[3].metric("Hoa hồng chưa chi của bạn", format_currency(unpaid_comm) + " VNĐ")

    # --- Doanh thu 12 tháng gần nhất ---
    by_month = defaultdict(float)
    for o in confirmed:
        d = parse_date(o.get("date"))
        if d:
            by_month[d.strftime("%Y-%m")] += safe_float((o.get("financial") or {}).get("total"))
    if by_month:
        months = sorted(by_month)[-12:]
        chart_df = pd.DataFrame({"Tháng": months,
                                 "Doanh thu": [by_month[m] for m in months]})
        fig = px.bar(chart_df, x="Tháng", y="Doanh thu", title="Doanh thu theo tháng (VNĐ)")
        fig.update_layout(yaxis_tickformat=",")
        st.plotly_chart(fig, use_container_width=True)

    # --- Doanh thu theo nhân viên & khách hàng lớn (Admin/Kế toán) ---
    if role in ("admin", "accountant") and confirmed:
        c1, c2 = st.columns(2)
        by_staff = defaultdict(float)
        by_customer = defaultdict(float)
        for o in confirmed:
            fin = o.get("financial") or {}
            by_staff[fin.get("staff", "Khác")] += safe_float(fin.get("total"))
            by_customer[(o.get("customer") or {}).get("name", "")] += safe_float(fin.get("total"))
        with c1:
            st.subheader("Doanh thu theo nhân viên")
            st.dataframe(fmt_money(pd.DataFrame(
                [{"Nhân viên": k, "Doanh thu": v} for k, v in
                 sorted(by_staff.items(), key=lambda x: -x[1])]), ["Doanh thu"]),
                use_container_width=True, hide_index=True)
        with c2:
            st.subheader("Khách hàng lớn nhất")
            st.dataframe(fmt_money(pd.DataFrame(
                [{"Khách hàng": k, "Doanh thu": v} for k, v in
                 sorted(by_customer.items(), key=lambda x: -x[1])[:10]]), ["Doanh thu"]),
                use_container_width=True, hide_index=True)

    # --- Công nợ & tuổi nợ ---
    debt_orders = [o for o in orders if o.get("status") in DEBT_STATUSES
                   and safe_float((o.get("financial") or {}).get("debt")) > 0]
    debt_total = sum(safe_float((o.get("financial") or {}).get("debt")) for o in debt_orders)
    st.subheader(f"💳 Công nợ ({len(debt_orders)} đơn, {format_currency(debt_total)} VNĐ)")
    st.caption("Tính tất cả trạng thái trừ Báo giá và Thiết kế.")
    if debt_orders:
        rows = []
        buckets = {"0-30 ngày": 0.0, "31-60 ngày": 0.0, "61-90 ngày": 0.0, "Trên 90 ngày": 0.0}
        for o in debt_orders:
            fin = o.get("financial") or {}
            debt = safe_float(fin.get("debt"))
            d = parse_date(o.get("date"))
            age = (today - d).days if d else 0
            if age <= 30:
                buckets["0-30 ngày"] += debt
            elif age <= 60:
                buckets["31-60 ngày"] += debt
            elif age <= 90:
                buckets["61-90 ngày"] += debt
            else:
                buckets["Trên 90 ngày"] += debt
            rows.append({
                "Mã đơn": o.get("order_id", ""), "Ngày": o.get("date", ""),
                "Khách hàng": (o.get("customer") or {}).get("name", ""),
                "SĐT": (o.get("customer") or {}).get("phone", ""),
                "Trạng thái": o.get("status", ""),
                "Tổng tiền": safe_float(fin.get("total")),
                "Đã thu": safe_float(fin.get("paid")),
                "Còn nợ": debt, "Tuổi nợ (ngày)": age,
                "Nhân viên": fin.get("staff", ""),
            })
        bcols = st.columns(4)
        for col, (label, value) in zip(bcols, buckets.items()):
            col.metric(label, format_currency(value))
        debt_df = pd.DataFrame(rows).sort_values("Tuổi nợ (ngày)", ascending=False)
        st.dataframe(fmt_money(debt_df, ["Tổng tiền", "Đã thu", "Còn nợ"]),
                     use_container_width=True, hide_index=True)
        dc1, dc2 = st.columns(2)
        dc1.download_button("⬇️ Xuất Excel công nợ", data=excel_bytes(debt_df, "CongNo"),
                            file_name="cong_no.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True)
        dc2.download_button(
            "⬇️ Xuất Word công nợ",
            data=build_report_docx(
                "BÁO CÁO CÔNG NỢ",
                list(debt_df.columns),
                [[format_currency(v) if isinstance(v, (int, float)) else v
                  for v in row] for row in debt_df.itertuples(index=False)],
                subtitle=f"Ngày xuất: {today.strftime('%d/%m/%Y')}",
                footer_line=f"Tổng công nợ: {format_currency(total_debt)} VNĐ"),
            file_name="bao_cao_cong_no.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True)
        # --- Thư xác nhận công nợ theo từng khách ---
        st.subheader("✉️ Thư xác nhận công nợ theo khách")
        by_customer = {}
        for o in debt_orders:
            name = (o.get("customer") or {}).get("name", "") or "(Chưa có tên)"
            fin = o.get("financial") or {}
            by_customer.setdefault(name, []).append({
                "order_id": o.get("order_id", ""), "date": o.get("date", ""),
                "status": o.get("status", ""), "total": safe_float(fin.get("total")),
                "paid": safe_float(fin.get("paid")), "debt": safe_float(fin.get("debt")),
            })
        labels = [f"{name} — {format_currency(sum(r['debt'] for r in rows))} VNĐ "
                  f"({len(rows)} đơn)"
                  for name, rows in sorted(
                      by_customer.items(),
                      key=lambda kv: -sum(r["debt"] for r in kv[1]))]
        sel = st.selectbox("Chọn khách hàng", labels, key="debt_letter_customer")
        cust_name = sorted(by_customer.items(),
                           key=lambda kv: -sum(r["debt"] for r in kv[1]))[
                               labels.index(sel)][0]
        cust_rows = by_customer[cust_name]
        cust_total = sum(r["debt"] for r in cust_rows)
        lc1, lc2 = st.columns(2)
        as_of = lc1.date_input("Công nợ tính đến ngày", value=today,
                               key="debt_letter_as_of")
        deadline = lc2.date_input("Hạn thanh toán đề nghị",
                                  value=today + timedelta(days=10),
                                  key="debt_letter_deadline")
        as_of_str = as_of.strftime("%d/%m/%Y")
        deadline_str = deadline.strftime("%d/%m/%Y")
        from core.utils import remove_accents
        slug = remove_accents(cust_name).replace(" ", "_")[:40] or "KhachHang"
        dl1, dl2 = st.columns(2)
        dl1.download_button(
            "⬇️ Thư xác nhận công nợ (PDF)",
            data=build_debt_letter_pdf(cust_name, cust_rows, as_of_str, deadline_str),
            file_name=f"ThuXacNhanCongNo_{slug}.pdf", mime="application/pdf",
            use_container_width=True)
        dl2.download_button(
            "⬇️ Thư xác nhận công nợ (Word)",
            data=build_debt_letter_docx(cust_name, cust_rows, as_of_str, deadline_str),
            file_name=f"ThuXacNhanCongNo_{slug}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True)
        st.caption("Tin nhắn Zalo copy-dán gửi kèm:")
        st.code(
            f"Kính chào Quý khách {cust_name},\n\n"
            f"An Lộc Phát xin gửi lời cảm ơn Quý khách đã tin tưởng và đồng hành "
            f"cùng chúng tôi. Để tiện cho việc chốt sổ, chúng tôi xin xác nhận "
            f"khoản công nợ hiện tại của Quý khách tính đến ngày {as_of_str} là "
            f"{format_currency(cust_total)} VNĐ (chi tiết các đơn hàng trong thư "
            f"đính kèm). Quý khách vui lòng kiểm tra giúp, nếu số liệu chưa khớp "
            f"xin phản hồi lại để hai bên cùng đối chiếu.\n\n"
            f"Quý khách có thể thanh toán chuyển khoản về: {COMPANY['bank_no']} — "
            f"{COMPANY['bank_name']} — {COMPANY['name']}, nội dung: "
            f"{cust_name} thanh toán công nợ, trước ngày {deadline_str}.\n\n"
            f"Trân trọng,\nAn Lộc Phát — {COMPANY['phone']}",
            language=None)
    else:
        st.success("Không có công nợ tồn đọng.")

    # --- P&L ước tính (Admin/Kế toán) ---
    if can(role, "view_pl"):
        st.subheader("📈 Kết quả kinh doanh (ước tính)")
        revenue = sum(safe_float((o.get("financial") or {}).get("total")) for o in confirmed)
        gross_profit = sum(safe_float((o.get("financial") or {}).get("total_profit"))
                           for o in confirmed)
        cash = db.fetch_cashbook()
        expenses = sum(safe_float(r.get("Amount")) for r in cash
                       if str(r.get("Content")) == "Chi")
        pcols = st.columns(4)
        pcols[0].metric("Doanh thu (đơn đã xác nhận)", format_currency(revenue) + " VNĐ")
        pcols[1].metric("Lợi nhuận gộp", format_currency(gross_profit) + " VNĐ")
        pcols[2].metric("Chi phí từ sổ quỹ", format_currency(expenses) + " VNĐ")
        pcols[3].metric("Lợi nhuận ròng ước tính",
                        format_currency(gross_profit - expenses) + " VNĐ")
        st.caption("Ước tính: lợi nhuận gộp của các đơn đã xác nhận trừ toàn bộ khoản Chi "
                   "trong sổ quỹ. Hoa hồng và hoàn khách thêm khi ghi vào sổ quỹ sẽ nằm "
                   "trong chi phí này.")

    # --- Chi hoa hồng (Admin) ---
    if can(role, "pay_commission"):
        _commission_section(ctx, orders)


def _commission_section(ctx, orders):
    st.subheader("🎁 Chi hoa hồng")
    unpaid = [o for o in orders
              if o.get("status") == COMMISSION_UNPAID_STATUS
              and (o.get("financial") or {}).get("commission_status") == "Chưa chi"
              and safe_float((o.get("financial") or {}).get("total_comm")) > 0]
    if not unpaid:
        st.info("Không có đơn Hoàn thành nào đang chờ chi hoa hồng.")
        return

    # --- Bảng tổng kết theo nhân viên ---
    st.markdown("**Tổng kết hoa hồng chưa chi theo nhân viên**")
    st.caption("Chỉ tính đơn Hoàn thành và trạng thái hoa hồng Chưa chi.")
    summary = defaultdict(lambda: {"count": 0, "total": 0.0})
    for o in unpaid:
        fin = o.get("financial") or {}
        staff_name = fin.get("staff", "Khác")
        summary[staff_name]["count"] += 1
        summary[staff_name]["total"] += safe_float(fin.get("total_comm"))
    summary_rows = [{
        "Nhân viên": name,
        "Số đơn chưa chi": data["count"],
        "Tổng hoa hồng chưa chi": data["total"],
    } for name, data in sorted(summary.items(), key=lambda x: -x[1]["total"])]
    summary_df = pd.DataFrame(summary_rows)
    st.dataframe(fmt_money(summary_df, ["Tổng hoa hồng chưa chi"]),
                 use_container_width=True, hide_index=True)
    grand_unpaid = sum(r["Tổng hoa hồng chưa chi"] for r in summary_rows)
    st.markdown(f"Tổng hoa hồng chưa chi toàn công ty: **{format_currency(grand_unpaid)} VNĐ**")

    # --- Bảng chi tiết + lọc theo trạng thái thanh toán của đơn ---
    st.markdown("**Chi tiết hoa hồng chưa chi**")
    pay_filter = st.selectbox(
        "Lọc theo thanh toán của đơn",
        ["Tất cả", "Đã TT", "Chưa TT (gồm Cọc/Còn nợ)"],
        key="comm_pay_filter")

    def pay_keep(o):
        status = str(o.get("payment_status", "")).strip()
        if pay_filter == "Đã TT":
            return status == "Đã TT"
        if pay_filter.startswith("Chưa TT"):
            return status != "Đã TT"
        return True

    detail = [o for o in unpaid if pay_keep(o)]
    rows = [{
        "Mã đơn": o.get("order_id", ""),
        "Khách hàng": (o.get("customer") or {}).get("name", ""),
        "Nhân viên": (o.get("financial") or {}).get("staff", ""),
        "Hoa hồng": safe_float((o.get("financial") or {}).get("total_comm")),
        "Trạng thái đơn": o.get("status", ""),
        "Thanh toán": o.get("payment_status", ""),
    } for o in detail]
    if not rows:
        st.info("Không có đơn nào khớp bộ lọc thanh toán.")
        return
    df = pd.DataFrame(rows)
    st.dataframe(fmt_money(df, ["Hoa hồng"]), use_container_width=True, hide_index=True)
    ec1, ec2 = st.columns(2)
    ec1.download_button("⬇️ Xuất Excel hoa hồng", data=excel_bytes(df, "HoaHong"),
                        file_name="hoa_hong_chua_chi.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True)
    ec2.download_button(
        "⬇️ Xuất Word hoa hồng",
        data=build_report_docx(
            "BÁO CÁO HOA HỒNG CHƯA CHI",
            list(df.columns),
            [[format_currency(v) if isinstance(v, (int, float)) else v
              for v in row] for row in df.itertuples(index=False)],
            subtitle=f"Lọc thanh toán: {pay_filter} | Ngày xuất: {today_vn().strftime('%d/%m/%Y')}",
            footer_line="Tổng kết theo nhân viên: " + "; ".join(
                f"{r['Nhân viên']}: {format_currency(r['Tổng hoa hồng chưa chi'])} VNĐ "
                f"({r['Số đơn chưa chi']} đơn)" for r in summary_rows)
            + f" | Tổng cộng: {format_currency(grand_unpaid)} VNĐ"),
        file_name="bao_cao_hoa_hong.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True)

    labels = [f"{r['Mã đơn']} - {r['Nhân viên']} - {format_currency(r['Hoa hồng'])} VNĐ"
              for r in rows]
    chosen = st.multiselect("Chọn đơn để chi hoa hồng", labels, key="comm_sel")
    chosen_rows = [rows[labels.index(c)] for c in chosen]
    total = sum(r["Hoa hồng"] for r in chosen_rows)
    c1, c2 = st.columns(2)
    method = c1.radio("Hình thức chi", ["TM", "CK"], horizontal=True, key="comm_method",
                      format_func=lambda m: "Tiền mặt" if m == "TM" else "Chuyển khoản")
    log_cash = c2.checkbox("Ghi vào sổ quỹ (khoản Chi)", value=True, key="comm_log")
    st.markdown(f"Tổng chi: **{format_currency(total)} VNĐ**")
    if st.button("💸 Xác nhận chi hoa hồng", type="primary", disabled=not chosen_rows):
        ids = [r["Mã đơn"] for r in chosen_rows]
        if db.set_commission_status_many(ids, "Đã chi"):
            if log_cash:
                by_staff = defaultdict(float)
                for r in chosen_rows:
                    by_staff[r["Nhân viên"]] += r["Hoa hồng"]
                for staff_name, amount in by_staff.items():
                    db.add_cash_log(today_vn().strftime("%Y-%m-%d"), "Chi", amount,
                                    method, f"Chi hoa hồng cho {staff_name} "
                                            f"({len([r for r in chosen_rows if r['Nhân viên'] == staff_name])} đơn)")
            db.audit(ctx["username"], "Chi hoa hồng",
                     f"{len(ids)} đơn, {format_currency(total)} VNĐ ({method})")
            st.success(f"Đã chi hoa hồng {format_currency(total)} VNĐ cho {len(ids)} đơn.")
            st.rerun()
        else:
            st.error("Không cập nhật được trạng thái hoa hồng.")
