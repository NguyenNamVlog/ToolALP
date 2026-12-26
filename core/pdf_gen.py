"""Sinh PDF báo giá / phiếu giao hàng theo mẫu chuyên nghiệp thống nhất.

Dùng cho cả báo giá An Lộc Phát và 2 bản báo giá cạnh tranh:
chỉ khác thông tin đơn vị phát hành (company) và đơn giá.
Nếu có Logo.png cạnh app.py: logo hiện ở góc trái trên và làm logo chìm
(watermark mờ giữa trang) trên mọi biểu mẫu.
"""
import io

from fpdf import FPDF

from core.config import (BUNDLED_FONTS, COMPANY, FONT_PATH, HEADER_IMAGE, LOGO_IMAGE,
                         ROOT_DIR, STAMP_IMAGE)
from core.utils import format_currency, read_money_vietnamese, remove_accents, safe_float

_watermark_cache = {}


def _company_logo(company):
    """Đường dẫn logo của công ty phát hành (mặc định Logo.png của An Lộc Phát)."""
    logo = (company or {}).get("logo")
    if logo:
        path = ROOT_DIR / logo
        return path if path.exists() else None
    return LOGO_IMAGE if LOGO_IMAGE.exists() else None


def _logo_watermark(company=None):
    """Bytes PNG logo công ty đã làm mờ để đóng chìm; None nếu không có logo."""
    logo_path = _company_logo(company)
    key = str(logo_path)
    if key in _watermark_cache:
        return _watermark_cache[key]
    data = None
    if logo_path is not None:
        try:
            from PIL import Image
            img = Image.open(logo_path).convert("RGBA")
            alpha = img.getchannel("A").point(lambda a: int(a * 0.13))
            img.putalpha(alpha)
            buffer = io.BytesIO()
            img.save(buffer, format="PNG")
            data = (buffer.getvalue(), img.width, img.height)
        except Exception:
            data = None
    _watermark_cache[key] = data
    return data

DEFAULT_TERMS = [
    "Báo giá có hiệu lực trong 15 ngày kể từ ngày phát hành.",
    "Thời gian giao hàng: 05 - 07 ngày làm việc kể từ ngày xác nhận đơn và nhận tạm ứng (nếu có).",
    "Điều khoản thanh toán: thanh toán 100% sau khi giao hàng và nghiệm thu, hoặc theo thỏa thuận riêng.",
    "Đơn giá trên đã bao gồm thuế GTGT theo mức ghi trong bảng; chưa bao gồm chi phí vận chuyển ngoài phạm vi thỏa thuận (nếu có).",
]


class _Doc(FPDF):
    def __init__(self, company, use_header_image=False):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.company = company or {}
        self.use_header_image = use_header_image
        self.set_auto_page_break(auto=True, margin=18)
        self.set_margins(10, 10, 10)
        if FONT_PATH.exists():
            for style in ("", "B", "I", "BI"):
                self.add_font("Arial", style, str(FONT_PATH))
            self.font_name = "Arial"
            self.unicode_ok = True
        elif BUNDLED_FONTS[""].exists():
            for style, path in BUNDLED_FONTS.items():
                self.add_font("DejaVu", style, str(path))
            self.font_name = "DejaVu"
            self.unicode_ok = True
        else:
            self.font_name = "helvetica"
            self.unicode_ok = False

    def t(self, text):
        text = "" if text is None else str(text)
        return text if self.unicode_ok else remove_accents(text)

    def mc(self, w, h, text, align="L", **kwargs):
        """multi_cell luôn về lề trái, xuống dòng (tránh mặc định fpdf2)."""
        kwargs.setdefault("new_x", "LMARGIN")
        kwargs.setdefault("new_y", "NEXT")
        return self.multi_cell(w, h, text, align=align, **kwargs)

    def header(self):
        # Logo chìm giữa trang (vẽ trước để nội dung nằm trên)
        watermark = _logo_watermark(self.company)
        if watermark:
            data, img_w, img_h = watermark
            w = 115
            h = w * img_h / img_w if img_w else w
            self.image(io.BytesIO(data), x=(210 - w) / 2, y=(297 - h) / 2, w=w)
        c = self.company
        if self.use_header_image and HEADER_IMAGE.exists():
            self.image(str(HEADER_IMAGE), x=10, y=8, w=190)
            self.set_y(8 + 190 * 0.22)
            return
        # Logo góc trái trên, khối tiêu đề dịch phải cho cân đối, không đè chữ
        text_x, text_w = 10, 190
        logo_path = _company_logo(c)
        if logo_path is not None:
            try:
                self.image(str(logo_path), x=10, y=8, w=24)
                text_x, text_w = 38, 162
            except Exception:
                pass
        self.set_font(self.font_name, "B", 13)
        self.set_x(text_x)
        self.mc(text_w, 6, self.t(c.get("name", "")), align="C")
        self.set_font(self.font_name, "", 9.5)
        lines = []
        if c.get("address"):
            lines.append(f"Địa chỉ: {c['address']}")
        contact = "  |  ".join(filter(None, [
            f"MST: {c['mst']}" if c.get("mst") else "",
            f"Điện thoại: {c['phone']}" if c.get("phone") else "",
            f"Email: {c['email']}" if c.get("email") else "",
        ]))
        if contact:
            lines.append(contact)
        if c.get("bank_no"):
            bank = f"Số tài khoản: {c['bank_no']}"
            if c.get("bank_name"):
                bank += f" tại {c['bank_name']}"
            lines.append(bank)
        for line in lines:
            self.set_x(text_x)
            self.mc(text_w, 5, self.t(line), align="C")
        self.ln(1)
        self.set_line_width(0.4)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(3)

    def footer(self):
        self.set_y(-14)
        self.set_font(self.font_name, "I", 8)
        name = self.company.get("short_name") or self.company.get("name", "")
        self.cell(0, 5, self.t(f"{name}  -  Trang {self.page_no()}/{{nb}}"), align="C")


def _items_totals(items):
    subtotal = 0.0
    vat_total = 0.0
    for it in items:
        line = safe_float(it.get("qty")) * safe_float(it.get("price"))
        subtotal += line
        vat_total += line * safe_float(it.get("vat_rate", 0)) / 100.0
    return subtotal, vat_total, subtotal + vat_total


def _customer_block(pdf, customer):
    pdf.set_font(pdf.font_name, "", 10.5)
    name = customer.get("name", "")
    pdf.cell(28, 6, pdf.t("Kính gửi:"))
    pdf.set_font(pdf.font_name, "B", 10.5)
    pdf.mc(0, 6, pdf.t(name.upper()))
    pdf.set_font(pdf.font_name, "", 10.5)
    rows = [
        ("Người nhận:", customer.get("contact")),
        ("Địa chỉ:", customer.get("address")),
        ("Điện thoại:", customer.get("phone")),
        ("Mã số thuế:", customer.get("mst")),
    ]
    for label, value in rows:
        if value:
            pdf.cell(28, 5.5, pdf.t(label))
            pdf.mc(0, 5.5, pdf.t(value))
    pdf.ln(2)


def _items_table(pdf, items, with_prices=True, color=(31, 78, 120)):
    if with_prices:
        widths = [10, 68, 14, 18, 38, 42]
        headers = ["STT", "Hạng mục", "ĐVT", "SL", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
        aligns = ["C", "L", "C", "C", "R", "R"]
    else:
        widths = [10, 105, 18, 18, 39]
        headers = ["STT", "Hạng mục", "ĐVT", "SL", "Ghi chú"]
        aligns = ["C", "L", "C", "C", "L"]

    pdf.set_fill_color(*color)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font(pdf.font_name, "B", 10)
    for w, h, a in zip(widths, headers, aligns):
        pdf.cell(w, 8, pdf.t(h), border=1, align=a, fill=True)
    pdf.ln()
    pdf.set_text_color(0, 0, 0)
    pdf.set_font(pdf.font_name, "", 10)

    for i, it in enumerate(items, 1):
        qty = safe_float(it.get("qty"))
        price = safe_float(it.get("price"))
        if with_prices:
            cells = [str(i), str(it.get("name", "")), str(it.get("unit", "")),
                     format_currency(qty), format_currency(price),
                     format_currency(qty * price)]
        else:
            cells = [str(i), str(it.get("name", "")), str(it.get("unit", "")),
                     format_currency(qty), str(it.get("note", ""))]
        # Chiều cao dòng theo ô tên hàng (có thể xuống dòng)
        name_h = pdf.mc(widths[1] - 2, 5.5, pdf.t(cells[1]),
                                dry_run=True, output="HEIGHT")
        row_h = max(7.5, name_h + 2)
        if pdf.get_y() + row_h > 272:
            pdf.add_page()
        x0, y0 = pdf.get_x(), pdf.get_y()
        x = x0
        for w, text, a in zip(widths, cells, aligns):
            pdf.rect(x, y0, w, row_h)
            pdf.set_xy(x + 1, y0 + 1)
            pdf.mc(w - 2, 5.5, pdf.t(text), align=a)
            x += w
        pdf.set_xy(x0, y0 + row_h)


def _summary_block(pdf, items, color=(31, 78, 120)):
    subtotal, vat_total, grand = _items_totals(items)
    rates = sorted({safe_float(it.get("vat_rate", 0)) for it in items})
    vat_label = "Thuế GTGT"
    if len(rates) == 1:
        vat_label += f" ({format_currency(rates[0])}%)"
    x_label, w_label, w_val = 108, 50, 42
    pdf.ln(2)
    pdf.set_font(pdf.font_name, "", 10.5)
    for label, value, bold in [
        ("Cộng tiền hàng:", subtotal, False),
        (vat_label + ":", vat_total, False),
        ("TỔNG THANH TOÁN:", grand, True),
    ]:
        pdf.set_x(x_label)
        pdf.set_font(pdf.font_name, "B" if bold else "", 11 if bold else 10.5)
        if bold:
            pdf.set_fill_color(*[int(ch + (255 - ch) * 0.82) for ch in color])
        pdf.cell(w_label, 7, pdf.t(label), border=1, align="L", fill=bold)
        pdf.cell(w_val, 7, pdf.t(format_currency(value)), border=1, align="R", fill=bold)
        pdf.ln()
    pdf.ln(1)
    pdf.set_font(pdf.font_name, "I", 10.5)
    pdf.mc(0, 6, pdf.t(f"Bằng chữ: {read_money_vietnamese(grand)}"))
    return grand


def _signature_block(pdf, left_title, right_title, rep_name="", show_stamp=False):
    if pdf.get_y() > 235:
        pdf.add_page()
    pdf.ln(4)
    y = pdf.get_y()
    pdf.set_font(pdf.font_name, "B", 10.5)
    pdf.set_xy(10, y)
    pdf.cell(90, 6, pdf.t(left_title), align="C")
    pdf.set_xy(110, y)
    pdf.cell(90, 6, pdf.t(right_title), align="C")
    pdf.set_font(pdf.font_name, "I", 9.5)
    pdf.set_xy(10, y + 6)
    pdf.cell(90, 5, pdf.t("(Ký, ghi rõ họ tên)"), align="C")
    pdf.set_xy(110, y + 6)
    pdf.cell(90, 5, pdf.t("(Ký, ghi rõ họ tên, đóng dấu)"), align="C")
    if show_stamp and STAMP_IMAGE.exists():
        pdf.image(str(STAMP_IMAGE), x=128, y=y + 10, w=42)
    pdf.set_font(pdf.font_name, "B", 10.5)
    pdf.set_xy(110, y + 34)
    pdf.cell(90, 6, pdf.t(rep_name), align="C")
    pdf.set_y(y + 42)


def build_quote_pdf(company, customer, items, number="", date_str="",
                    title="BÁO GIÁ", intro=None, terms=None,
                    show_stamp=False, use_header_image=False):
    """Báo giá PDF. company/customer/items theo cấu trúc ở đầu file."""
    pdf = _Doc(company, use_header_image=use_header_image)
    pdf.alias_nb_pages()
    pdf.add_page()
    color = tuple((company or {}).get("color") or (31, 78, 120))

    pdf.set_font(pdf.font_name, "B", 18)
    pdf.set_text_color(*color)
    pdf.cell(0, 10, pdf.t(title), align="C")
    pdf.set_text_color(0, 0, 0)
    pdf.ln(11)
    pdf.set_font(pdf.font_name, "", 10.5)
    meta = "   |   ".join(filter(None, [
        f"Số: {number}" if number else "",
        f"Ngày: {date_str}" if date_str else "",
    ]))
    if meta:
        pdf.cell(0, 6, pdf.t(meta), align="R")
        pdf.ln(8)

    _customer_block(pdf, customer or {})
    if intro:
        pdf.set_font(pdf.font_name, "", 10.5)
        pdf.mc(0, 6, pdf.t(intro))
        pdf.ln(2)

    _items_table(pdf, items, with_prices=True, color=color)
    _summary_block(pdf, items, color=color)

    terms = DEFAULT_TERMS if terms is None else terms
    if terms:
        pdf.ln(2)
        pdf.set_font(pdf.font_name, "B", 10.5)
        pdf.cell(0, 6, pdf.t("Điều khoản:"))
        pdf.ln(6)
        pdf.set_font(pdf.font_name, "", 10)
        for term in terms:
            pdf.mc(0, 5.5, pdf.t(f"- {term}"))

    closing = (company or {}).get("closing")
    if closing:
        pdf.ln(2)
        pdf.set_font(pdf.font_name, "I", 10.5)
        pdf.mc(0, 6, pdf.t(closing))
    rep = (company or {}).get("rep_name", "")
    _signature_block(pdf, "XÁC NHẬN CỦA KHÁCH HÀNG", "ĐẠI DIỆN ĐƠN VỊ BÁO GIÁ",
                     rep_name=rep, show_stamp=show_stamp)
    return bytes(pdf.output())


def build_delivery_pdf(customer, items, number="", date_str=""):
    """Phiếu giao hàng An Lộc Phát (không giá, có dấu nếu có file con_dau.png)."""
    pdf = _Doc(COMPANY, use_header_image=True)
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.set_font(pdf.font_name, "B", 18)
    pdf.cell(0, 10, pdf.t("PHIẾU GIAO HÀNG"), align="C")
    pdf.ln(11)
    pdf.set_font(pdf.font_name, "", 10.5)
    meta = "   |   ".join(filter(None, [
        f"Số: {number}" if number else "",
        f"Ngày: {date_str}" if date_str else "",
    ]))
    if meta:
        pdf.cell(0, 6, pdf.t(meta), align="R")
        pdf.ln(8)
    _customer_block(pdf, customer or {})
    _items_table(pdf, items, with_prices=False)
    _signature_block(pdf, "ĐẠI DIỆN BÊN NHẬN", "ĐẠI DIỆN BÊN GIAO",
                     rep_name=COMPANY.get("rep_name", ""), show_stamp=True)
    return bytes(pdf.output())


def build_debt_letter_pdf(customer_name, debt_rows, as_of_str, deadline_str):
    """Thư xác nhận công nợ theo từng khách (PDF, letterhead/logo An Lộc Phát)."""
    pdf = _Doc(COMPANY, use_header_image=True)
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.set_font(pdf.font_name, "B", 17)
    pdf.cell(0, 10, pdf.t("THƯ XÁC NHẬN CÔNG NỢ"), align="C")
    pdf.ln(12)
    pdf.set_font(pdf.font_name, "", 11)
    pdf.mc(0, 6.5, pdf.t(f"Kính gửi: {customer_name.upper()}"))
    pdf.mc(0, 6.5, pdf.t(
        f"{COMPANY['name'].title()} (MST: {COMPANY['mst']}; địa chỉ: "
        f"{COMPANY['address']}) xin gửi bảng đối chiếu công nợ phát sinh từ "
        f"các đơn hàng giữa hai bên tính đến ngày {as_of_str}."))
    pdf.ln(2)
    widths = [12, 30, 62, 32, 27, 27]
    headers = ["STT", "Mã đơn", "Ngày / Trạng thái", "Tổng tiền", "Đã thu", "Còn nợ"]
    aligns = ["C", "L", "L", "R", "R", "R"]
    pdf.set_fill_color(31, 78, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font(pdf.font_name, "B", 10)
    for w, h, a in zip(widths, headers, aligns):
        pdf.cell(w, 8, pdf.t(h), border=1, align=a, fill=True)
    pdf.ln()
    pdf.set_text_color(0, 0, 0)
    pdf.set_font(pdf.font_name, "", 10)
    total_debt = 0.0
    for i, r in enumerate(debt_rows, 1):
        total_debt += safe_float(r.get("debt"))
        cells = [str(i), str(r.get("order_id", "")),
                 f"{r.get('date', '')} / {r.get('status', '')}",
                 format_currency(r.get("total")), format_currency(r.get("paid")),
                 format_currency(r.get("debt"))]
        for w, text, a in zip(widths, cells, aligns):
            pdf.cell(w, 7.5, pdf.t(text), border=1, align=a)
        pdf.ln()
    pdf.set_font(pdf.font_name, "B", 11)
    pdf.cell(sum(widths[:5]), 8, pdf.t("TỔNG CÔNG NỢ CÒN PHẢI THANH TOÁN:"), border=1, align="R")
    pdf.cell(widths[5], 8, pdf.t(format_currency(total_debt)), border=1, align="R")
    pdf.ln(10)
    pdf.set_font(pdf.font_name, "I", 11)
    pdf.mc(0, 6.5, pdf.t(f"Bằng chữ: {read_money_vietnamese(total_debt)}"))
    pdf.set_font(pdf.font_name, "", 11)
    pdf.mc(0, 6.5, pdf.t(
        f"Kính đề nghị Quý khách kiểm tra, xác nhận số liệu trên và sắp xếp "
        f"thanh toán trước ngày {deadline_str} về tài khoản: "
        f"{COMPANY['bank_no']} — {COMPANY['bank_name']}, chủ tài khoản: "
        f"{COMPANY['name']}. Nội dung chuyển khoản: {customer_name} thanh toán công nợ."))
    pdf.mc(0, 6.5, pdf.t(
        f"Trường hợp số liệu chưa khớp, Quý khách vui lòng liên hệ "
        f"{COMPANY['phone']} hoặc {COMPANY['email']} để hai bên đối chiếu lại. "
        f"Xin chân thành cảm ơn sự hợp tác của Quý khách."))
    _signature_block(pdf, "XÁC NHẬN CỦA KHÁCH HÀNG", "ĐẠI DIỆN AN LỘC PHÁT",
                     rep_name=COMPANY.get("rep_name", ""), show_stamp=True)
    return bytes(pdf.output())
