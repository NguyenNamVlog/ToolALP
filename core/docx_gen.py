"""Sinh trọn bộ 5 văn bản hợp đồng Word: HĐMB, BBGN, BBNT, ĐNTT, BBTL.

Thông tin bên bán lấy từ core.config.COMPANY (hồ sơ chuẩn duy nhất).
c_data: dict gồm so_hd/so_bbgn/so_bbnt/so_dntt/so_bbtl, ngay_ky (date),
ten_kh, dia_chi_kh, mst_kh, sdt_kh, email_kh, nguoi_dd, chuc_vu,
items[{name, unit, qty, price, vat_rate}], tong_tien, vat_total,
dot1_pct/dot1_amt, dot2_pct/dot2_amt, thoi_gian_giao, dia_diem_giao,
thanh_ly_reason, thanh_ly_note.
"""
import copy
import io

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from core.config import COMPANY, LETTERHEAD_IMAGE, LOGO_IMAGE, ROOT_DIR
from core.utils import format_currency, read_money_vietnamese, safe_float


def _company_logo_path(company):
    logo = (company or {}).get("logo")
    if logo:
        path = ROOT_DIR / logo
        return path if path.exists() else None
    return LOGO_IMAGE if LOGO_IMAGE.exists() else None


def _add_watermark(doc, logo_path=None):
    """Logo chìm giữa trang trên mọi trang (logo của công ty phát hành)."""
    if logo_path is None:
        logo_path = LOGO_IMAGE if LOGO_IMAGE.exists() else None
    if logo_path is None:
        return
    try:
        section = doc.sections[0]
        header = section.header
        paragraph = header.paragraphs[0]
        run = paragraph.add_run()
        inline = run.add_picture(str(logo_path), width=Cm(12))
        inline_el = inline._inline
        # Độ mờ cho ảnh chìm
        blip = inline_el.find('.//' + qn('a:blip'))
        if blip is not None:
            alpha = OxmlElement('a:alphaModFix')
            alpha.set('amt', '13000')  # 13% độ đậm
            blip.append(alpha)
        # Chuyển ảnh inline thành ảnh nổi sau chữ, căn giữa trang
        anchor = OxmlElement('wp:anchor')
        for attr, val in [('behindDoc', '1'), ('locked', '0'), ('layoutInCell', '1'),
                          ('allowOverlap', '1'), ('relativeHeight', '251659264'),
                          ('simplePos', '0')]:
            anchor.set(attr, val)
        simple_pos = OxmlElement('wp:simplePos')
        simple_pos.set('x', '0')
        simple_pos.set('y', '0')
        anchor.append(simple_pos)
        for tag in ('wp:positionH', 'wp:positionV'):
            pos = OxmlElement(tag)
            pos.set('relativeFrom', 'page')
            align = OxmlElement('wp:align')
            align.text = 'center'
            pos.append(align)
            anchor.append(pos)
        anchor.append(copy.deepcopy(inline_el.find(qn('wp:extent'))))
        effect = OxmlElement('wp:effectExtent')
        for attr in ('l', 't', 'r', 'b'):
            effect.set(attr, '0')
        anchor.append(effect)
        anchor.append(OxmlElement('wp:wrapNone'))
        anchor.append(copy.deepcopy(inline_el.find(qn('wp:docPr'))))
        anchor.append(copy.deepcopy(inline_el.find(qn('a:graphic'))))
        inline_el.getparent().replace(inline_el, anchor)
    except Exception:
        pass


def _add_header_logo(doc):
    """Logo nhỏ góc trái trên mỗi trang (dùng cho hồ sơ hợp đồng)."""
    if not LOGO_IMAGE.exists():
        return
    try:
        section = doc.sections[0]
        section.header_distance = Cm(0.6)
        paragraph = section.header.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run()
        run.add_picture(str(LOGO_IMAGE), width=Cm(2.4))
    except Exception:
        pass


def _setup_doc(watermark_logo=None):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(1.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(13)
    style.paragraph_format.space_after = Pt(3)
    style.paragraph_format.line_spacing = 1.15
    _add_watermark(doc, watermark_logo)
    return doc


def _p(doc, text, bold=False, italic=False, align=None, size=13, space_after=3):
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if align is not None:
        para.alignment = align
    para.paragraph_format.space_after = Pt(space_after)
    return para


def _header(doc):
    _p(doc, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, size=13, space_after=0)
    _p(doc, "Độc lập - Tự do - Hạnh phúc", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, size=13, space_after=0)
    _p(doc, "-----------------------", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)


def _seller_block(doc, label="BÊN BÁN (BÊN B)"):
    _p(doc, f"{label}: {COMPANY['name']}", bold=True)
    _p(doc, f"Địa chỉ: {COMPANY['address']}")
    _p(doc, f"Mã số thuế: {COMPANY['mst']}")
    _p(doc, f"Điện thoại: {COMPANY['phone']}")
    _p(doc, f"Email: {COMPANY['email']}")
    _p(doc, f"Số tài khoản: {COMPANY['bank_no']} tại {COMPANY['bank_name']}")
    _p(doc, f"Người đại diện: {COMPANY['rep_name']}          Chức vụ: {COMPANY['rep_role']}")


def _buyer_block(doc, d, label="BÊN MUA (BÊN A)"):
    _p(doc, f"{label}: {str(d.get('ten_kh', '')).upper()}", bold=True)
    _p(doc, f"Địa chỉ: {d.get('dia_chi_kh', '')}")
    _p(doc, f"Mã số thuế: {d.get('mst_kh', '')}")
    _p(doc, f"Điện thoại: {d.get('sdt_kh', '')}")
    if d.get("email_kh"):
        _p(doc, f"Email: {d['email_kh']}")
    _p(doc, f"Người đại diện: {d.get('nguoi_dd', '')}          Chức vụ: {d.get('chuc_vu', '')}")


def _shade_cell(cell, rgb):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), '%02X%02X%02X' % rgb)
    cell._tc.get_or_add_tcPr().append(shading)


def _items_table(doc, items, with_price=True, color=None):
    if with_price:
        headers = ["STT", "Tên hàng hóa/dịch vụ", "ĐVT", "Số lượng", "Đơn giá", "Thành tiền"]
        widths = [Cm(1.0), Cm(6.0), Cm(1.5), Cm(2.0), Cm(3.0), Cm(3.5)]
    else:
        headers = ["STT", "Tên hàng hóa/dịch vụ", "ĐVT", "Số lượng", "Ghi chú"]
        widths = [Cm(1.0), Cm(8.0), Cm(2.0), Cm(2.5), Cm(3.5)]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = widths[i]
        run = cell.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(12)
        if color:
            _shade_cell(cell, color)
            run.font.color.rgb = RGBColor(255, 255, 255)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for idx, it in enumerate(items, 1):
        qty, price = safe_float(it.get("qty")), safe_float(it.get("price"))
        if with_price:
            values = [str(idx), str(it.get("name", "")), str(it.get("unit", "")),
                      format_currency(qty), format_currency(price),
                      format_currency(qty * price)]
        else:
            values = [str(idx), str(it.get("name", "")), str(it.get("unit", "")),
                      format_currency(qty), ""]
        row = table.add_row()
        for i, v in enumerate(values):
            cell = row.cells[i]
            cell.width = widths[i]
            run = cell.paragraphs[0].add_run(v)
            run.font.size = Pt(12)
            if i in (0, 2, 3):
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif with_price and i in (4, 5):
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _totals(doc, d):
    items = d.get("items", [])
    subtotal = sum(safe_float(it.get("qty")) * safe_float(it.get("price")) for it in items)
    vat_total = safe_float(d.get("vat_total"))
    rates = sorted({safe_float(it.get("vat_rate", 0)) for it in items})
    vat_label = "Thuế GTGT"
    if len(rates) == 1:
        vat_label += f" ({format_currency(rates[0])}%)"
    _p(doc, f"Cộng tiền hàng: {format_currency(subtotal)} VNĐ")
    _p(doc, f"{vat_label}: {format_currency(vat_total)} VNĐ")
    _p(doc, f"Tổng giá trị hợp đồng: {format_currency(d.get('tong_tien', 0))} VNĐ", bold=True)
    _p(doc, f"Bằng chữ: {read_money_vietnamese(d.get('tong_tien', 0))}", italic=True)


def _signature(doc, left_title, right_title, left_name="", right_name=None):
    table = doc.add_table(rows=1, cols=2)
    table.autofit = True
    for cell, title, name in (
        (table.rows[0].cells[0], left_title, left_name),
        (table.rows[0].cells[1], right_title, right_name or COMPANY["rep_name"]),
    ):
        p1 = cell.paragraphs[0]
        run = p1.add_run(title)
        run.bold = True
        run.font.size = Pt(13)
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2 = cell.add_paragraph()
        run2 = p2.add_run("(Ký, ghi rõ họ tên, đóng dấu)")
        run2.italic = True
        run2.font.size = Pt(11)
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for _ in range(3):
            cell.add_paragraph()
        p3 = cell.add_paragraph()
        run3 = p3.add_run(name)
        run3.bold = True
        run3.font.size = Pt(13)
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _date_line(doc, d):
    ngay = d.get("ngay_ky")
    if ngay:
        _p(doc, f"Đồng Nai, ngày {ngay.day} tháng {ngay.month} năm {ngay.year}",
           italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT)


def _add_letterhead(doc):
    """Letterhead ngang đầu trang (letter_head.png cạnh app.py) trên mọi trang."""
    if not LETTERHEAD_IMAGE.exists():
        return False
    try:
        section = doc.sections[0]
        section.top_margin = Cm(3.4)
        section.header_distance = Cm(0.5)
        paragraph = section.header.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run()
        run.add_picture(str(LETTERHEAD_IMAGE), width=Cm(17.0))
        return True
    except Exception:
        return False


def _cp(doc, text, bold=False, italic=False, align=None, size=11, space_after=3):
    return _p(doc, text, bold=bold, italic=italic, align=align,
              size=size, space_after=space_after)


def _quoc_hieu(doc):
    _cp(doc, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=0)
    _cp(doc, "Độc lập - Tự do - Hạnh phúc", bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=0)
    _cp(doc, "-------------------", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)


def _doc_title(doc, title, number, subtitle=None):
    _cp(doc, title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, space_after=0)
    _cp(doc, f"Số: {number}", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    if subtitle:
        _cp(doc, subtitle, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    else:
        _cp(doc, "", space_after=2)


def _seller_party(doc):
    _cp(doc, f"BÊN BÁN (BÊN A): {COMPANY['name']}", bold=True)
    _cp(doc, f"• Địa chỉ trụ sở: {COMPANY['address']}")
    _cp(doc, f"• Mã số thuế: {COMPANY['mst']}")
    _cp(doc, f"• Điện thoại: {COMPANY['phone']}               • Email: {COMPANY['email']}")
    _cp(doc, f"• Tài khoản ngân hàng số: {COMPANY['bank_no']} tại {COMPANY['bank_name']}")
    _cp(doc, f"• Đại diện bởi: Ông {COMPANY['rep_name']}            • Chức vụ: {COMPANY['rep_role']}")


def _buyer_party(doc, d):
    _cp(doc, f"BÊN MUA (BÊN B): {str(d.get('ten_kh', '')).upper()}", bold=True)
    _cp(doc, f"• Địa chỉ trụ sở: {d.get('dia_chi_kh', '')}")
    _cp(doc, f"• Mã số thuế: {d.get('mst_kh', '')}")
    _cp(doc, f"• Điện thoại: {d.get('sdt_kh', '')}               • Email: {d.get('email_kh', '')}")
    _cp(doc, f"• Tài khoản ngân hàng số: {d.get('stk_kh', '')} tại Ngân hàng: {d.get('ngan_hang_kh', '')}")
    _cp(doc, f"• Đại diện bởi: {str(d.get('nguoi_dd', '')).upper()}            • Chức vụ: {d.get('chuc_vu', '')}")


def _sign_table(doc, left_title, right_title, d, left_note="(Ký tên, đóng dấu)",
                right_note="(Ký tên, đóng dấu)"):
    table = doc.add_table(rows=1, cols=2)
    table.autofit = True
    for cell, title, note, name in (
        (table.rows[0].cells[0], left_title, left_note, COMPANY["rep_name"]),
        (table.rows[0].cells[1], right_title, right_note, str(d.get("nguoi_dd", "")).upper()),
    ):
        p1 = cell.paragraphs[0]
        run = p1.add_run(title)
        run.bold = True
        run.font.size = Pt(11)
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if note:
            p2 = cell.add_paragraph()
            run2 = p2.add_run(note)
            run2.italic = True
            run2.font.size = Pt(11)
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for _ in range(4):
            cell.add_paragraph()
        p3 = cell.add_paragraph()
        run3 = p3.add_run(name)
        run3.bold = True
        run3.font.size = Pt(11)
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _grid_table(doc, headers, rows, widths, aligns=None, total_row=None):
    ncols = len(headers) if headers else len(rows[0])
    table = doc.add_table(rows=0, cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    if headers:
        table.add_row()
    for i, h in enumerate(headers or []):
        cell = table.rows[0].cells[i]
        cell.width = widths[i]
        run = cell.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(11)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row_values in rows:
        row = table.add_row()
        for i, v in enumerate(row_values):
            cell = row.cells[i]
            cell.width = widths[i]
            run = cell.paragraphs[0].add_run(str(v))
            run.font.size = Pt(11)
            if aligns and aligns[i] is not None:
                cell.paragraphs[0].alignment = aligns[i]
    if total_row:
        row = table.add_row()
        label_cell = row.cells[0]
        for i in range(1, ncols - 1):
            label_cell = label_cell.merge(row.cells[i])
        run = label_cell.paragraphs[0].add_run(total_row[0])
        run.bold = True
        run.font.size = Pt(11)
        label_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        value_cell = row.cells[ncols - 1]
        run = value_cell.paragraphs[0].add_run(total_row[1])
        run.bold = True
        run.font.size = Pt(11)
        value_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _ngay_thang_nam(d):
    ngay = d.get("ngay_ky")
    if ngay:
        return f"ngày {ngay.day} tháng {ngay.month} năm {ngay.year}"
    return "ngày .... tháng .... năm ........"


def build_contract_bundle(d):
    """Trả về bytes file .docx gồm 5 văn bản theo mẫu hồ sơ hợp đồng An Lộc Phát:
    HĐMB, BBGN, BBNT, ĐNTT, BBTL — mỗi văn bản một trang, có letterhead."""
    doc = _setup_doc()
    if not _add_letterhead(doc):
        _add_header_logo(doc)
    items = d.get("items", [])
    tong = safe_float(d.get("tong_tien"))
    dot1_pct = safe_float(d.get("dot1_pct", 50))
    dot2_pct = safe_float(d.get("dot2_pct", 100 - dot1_pct))
    dot1_amt = safe_float(d.get("dot1_amt", tong * dot1_pct / 100))
    dot2_amt = safe_float(d.get("dot2_amt", tong - dot1_amt))
    ngay = _ngay_thang_nam(d)
    dia_diem_giao = d.get("dia_diem_giao") or d.get("dia_chi_kh", "")
    thoi_gian_giao = d.get("thoi_gian_giao") or "5 ngày làm việc kể từ ngày hoàn tất nghĩa vụ tạm ứng"
    center = WD_ALIGN_PARAGRAPH.CENTER
    right = WD_ALIGN_PARAGRAPH.RIGHT

    # ---------------- 1. HỢP ĐỒNG MUA BÁN HÀNG HÓA ----------------
    _quoc_hieu(doc)
    _doc_title(doc, "HỢP ĐỒNG MUA BÁN HÀNG HÓA", d.get("so_hd", ""))
    _cp(doc, "- Căn cứ Bộ luật Dân sự số 91/2015/QH13 được Quốc hội nước CHXHCN Việt Nam "
             "thông qua ngày 24/11/2015 và các văn bản hướng dẫn thi hành;")
    _cp(doc, "- Căn cứ Luật Thương mại số 36/2005/QH11 được Quốc hội nước CHXHCN Việt Nam "
             "thông qua ngày 14/06/2005 và các văn bản hướng dẫn thi hành;")
    _cp(doc, "- Căn cứ nhu cầu mua bán hàng hóa và năng lực thực tế của hai Bên,")
    _cp(doc, f"Hôm nay, {ngay}, tại trụ sở {COMPANY['name']}, hai Bên gồm có:")
    _seller_party(doc)
    _buyer_party(doc, d)
    _cp(doc, "Sau khi bàn bạc và thống nhất trên tinh thần bình đẳng và cùng có lợi, hai Bên "
             "thỏa thuận ký kết Hợp đồng mua bán hàng hóa với các điều khoản và điều kiện "
             "cụ thể sau đây:")
    _cp(doc, "ĐIỀU 1. ĐỐI TƯỢNG HÀNG HÓA VÀ GIÁ CẢ", bold=True)
    _cp(doc, "1.1. Bên Bán đồng ý bán và Bên Mua đồng ý mua danh mục hàng hóa với quy cách, "
             "số lượng và đơn giá chi tiết như sau:")
    rows = []
    for idx, it in enumerate(items, 1):
        qty, price = safe_float(it.get("qty")), safe_float(it.get("price"))
        vat_rate = safe_float(it.get("vat_rate", 0))
        line_total = qty * price * (1 + vat_rate / 100)
        rows.append([str(idx), str(it.get("name", "")), str(it.get("unit", "")),
                     format_currency(qty), format_currency(price),
                     f"{format_currency(vat_rate)}%", format_currency(line_total)])
    _grid_table(
        doc,
        ["STT", "Tên hàng hóa / Mô tả quy cách", "ĐVT", "Số lượng",
         "Đơn giá (VNĐ)", "Thuế GTGT", "Thành tiền (VNĐ)"],
        rows,
        [Cm(1.0), Cm(6.2), Cm(1.3), Cm(1.8), Cm(2.4), Cm(1.8), Cm(2.5)],
        aligns=[center, None, center, center, right, center, right],
        total_row=("TỔNG CỘNG GIÁ TRỊ HỢP ĐỒNG (ĐÃ BAO GỒM THUẾ GTGT):",
                   format_currency(tong)),
    )
    _cp(doc, f"1.2. Tổng giá trị Hợp đồng bằng chữ: {read_money_vietnamese(tong)}")
    _cp(doc, "1.3. Đơn giá nêu trên đã bao gồm thuế Giá trị gia tăng (GTGT), chi phí đóng gói "
             "chuẩn của nhà sản xuất. Mọi chi phí phát sinh ngoài thỏa thuận chỉ có hiệu lực "
             "khi hai Bên lập phụ lục văn bản có đóng dấu xác nhận.")
    _cp(doc, "ĐIỀU 2. TIÊU CHUẨN CHẤT LƯỢNG VÀ BẢO HÀNH", bold=True)
    _cp(doc, "2.1. Hàng hóa do Bên Bán cung cấp phải mới 100%, chưa qua sử dụng, đúng chủng "
             "loại, đúng tiêu chuẩn kỹ thuật của nhà sản xuất.")
    _cp(doc, "2.2. Thời hạn bảo hành sản phẩm: 12 tháng kể từ ngày hai Bên ký kết Biên bản "
             "nghiệm thu và bàn giao hàng hóa hoàn tất.")
    _cp(doc, "2.3. Điều kiện bảo hành: Bên Bán chỉ chịu trách nhiệm bảo hành đối với các "
             "khuyết tật, hư hỏng do lỗi kỹ thuật của nhà sản xuất. Miễn trừ trách nhiệm bảo "
             "hành do bảo quản sai hướng dẫn, tự ý tháo dỡ hoặc can thiệp kỹ thuật trái phép.")
    _cp(doc, "ĐIỀU 3. THỜI HẠN, ĐỊA ĐIỂM VÀ PHƯƠNG THỨC GIAO NHẬN", bold=True)
    _cp(doc, f"3.1. Thời hạn giao hàng: Bên Bán sẽ giao hàng cho Bên Mua trong vòng "
             f"{thoi_gian_giao}.")
    _cp(doc, f"3.2. Địa điểm giao hàng: Giao tại kho của Bên Mua tại: {dia_diem_giao}")
    _cp(doc, "3.3. Chi phí bốc xếp và vận chuyển: Do bên bán chịu trách nhiệm chi trả và "
             "được tính vào giá hàng hóa.")
    _cp(doc, "ĐIỀU 4. PHƯƠNG THỨC VÀ TIẾN ĐỘ THANH TOÁN", bold=True)
    _cp(doc, "4.1. Hình thức thanh toán: Chuyển khoản vào tài khoản ngân hàng của Bên Bán.")
    _cp(doc, "4.2. Tiến độ thanh toán: Bên Mua thanh toán cho Bên Bán làm 02 đợt:")
    _cp(doc, f"• Đợt 1 (Tạm ứng): Bên Mua thanh toán {format_currency(dot1_pct)}% tổng giá trị "
             f"Hợp đồng, tương đương: {format_currency(dot1_amt)} VNĐ trong vòng 03 ngày làm "
             f"việc kể từ ngày ký Hợp đồng.")
    _cp(doc, f"• Đợt 2 (Dứt điểm): Bên Mua thanh toán toàn bộ {format_currency(dot2_pct)}% giá "
             f"trị còn lại, tương đương: {format_currency(dot2_amt)} VNĐ trước khi nhận hàng "
             f"hoặc trong 05 ngày làm việc kể từ ngày nghiệm thu và nhận đầy đủ bộ chứng từ "
             f"thanh toán: Hóa đơn GTGT, Biên bản giao nhận hàng hóa, Biên bản nghiệm thu.")
    _cp(doc, "ĐIỀU 5. QUYỀN VÀ NGHĨA VỤ CỦA CÁC BÊN", bold=True)
    _cp(doc, "5.1. Quyền và nghĩa vụ của Bên Bán:")
    _cp(doc, "• Giao hàng đúng số lượng, chủng loại, chất lượng và thời hạn đã thỏa thuận "
             "tại Điều 1 và Điều 3 của Hợp đồng này;")
    _cp(doc, "• Cung cấp đầy đủ chứng từ kèm theo hàng hóa, bao gồm: Hóa đơn giá trị gia "
             "tăng, Biên bản giao nhận hàng hóa, Biên bản nghiệm thu hàng hóa;")
    _cp(doc, "• Thực hiện nghĩa vụ bảo hành theo Điều 2 của Hợp đồng này;")
    _cp(doc, "• Được yêu cầu Bên Mua thanh toán đầy đủ, đúng hạn theo Điều 4 của Hợp đồng này.")
    _cp(doc, "5.2. Quyền và nghĩa vụ của Bên Mua:")
    _cp(doc, "• Thanh toán đầy đủ, đúng hạn cho Bên Bán theo Điều 4 của Hợp đồng này;")
    _cp(doc, "• Cử đại diện tiếp nhận, kiểm tra và nghiệm thu hàng hóa tại địa điểm giao "
             "hàng theo Điều 3 của Hợp đồng này;")
    _cp(doc, "• Thông báo cho Bên Bán bằng văn bản trong vòng 03 ngày làm việc kể từ ngày "
             "nhận hàng nếu phát hiện hàng hóa không đúng số lượng, chủng loại hoặc chất "
             "lượng theo thỏa thuận;")
    _cp(doc, "• Được yêu cầu Bên Bán giao hàng đúng thỏa thuận và thực hiện bảo hành theo "
             "Điều 2 của Hợp đồng này.")
    _cp(doc, "ĐIỀU 6. TRÁCH NHIỆM DO VI PHẠM HỢP ĐỒNG", bold=True)
    _cp(doc, "6.1. Bên nào vi phạm nghĩa vụ theo Hợp đồng này thì phải chịu phạt vi phạm "
             "theo quy định của Luật Thương mại, mức phạt không vượt quá 08% giá trị phần "
             "nghĩa vụ hợp đồng bị vi phạm, đồng thời phải bồi thường thiệt hại thực tế phát "
             "sinh cho Bên còn lại (nếu có).")
    _cp(doc, "6.2. Trường hợp Bên Bán giao hàng chậm so với thời hạn tại Điều 3 mà không có "
             "lý do chính đáng được Bên Mua chấp thuận bằng văn bản, Bên Bán chịu phạt chậm "
             "giao hàng theo khoản 6.1 Điều này.")
    _cp(doc, "6.3. Trường hợp Bên Mua chậm thanh toán so với tiến độ tại Điều 4, Bên Mua phải "
             "trả thêm tiền lãi chậm trả tính trên số tiền chậm trả, theo lãi suất nợ quá hạn "
             "trung bình trên thị trường tại thời điểm thanh toán theo quy định của pháp luật.")
    _cp(doc, "ĐIỀU 7. SỰ KIỆN BẤT KHẢ KHÁNG", bold=True)
    _cp(doc, "7.1. Sự kiện bất khả kháng là sự kiện xảy ra một cách khách quan, không thể "
             "lường trước và không thể khắc phục được mặc dù đã áp dụng mọi biện pháp cần "
             "thiết và khả năng cho phép, bao gồm nhưng không giới hạn: thiên tai, dịch bệnh, "
             "hỏa hoạn, chiến tranh, quyết định của cơ quan nhà nước có thẩm quyền.")
    _cp(doc, "7.2. Bên gặp sự kiện bất khả kháng phải thông báo bằng văn bản cho Bên còn lại "
             "trong vòng 03 ngày làm việc kể từ ngày xảy ra sự kiện và được miễn trách nhiệm "
             "đối với phần nghĩa vụ không thực hiện được do sự kiện bất khả kháng gây ra, với "
             "điều kiện đã thực hiện đầy đủ nghĩa vụ thông báo theo khoản này.")
    _cp(doc, "ĐIỀU 8. CHẤM DỨT HỢP ĐỒNG", bold=True)
    _cp(doc, "Hợp đồng này chấm dứt trong các trường hợp sau đây:")
    _cp(doc, "• Hai Bên đã hoàn thành đầy đủ nghĩa vụ theo Hợp đồng và ký Biên bản thanh lý "
             "hợp đồng;")
    _cp(doc, "• Hai Bên thỏa thuận chấm dứt Hợp đồng bằng văn bản;")
    _cp(doc, "• Một Bên đơn phương chấm dứt Hợp đồng do Bên còn lại vi phạm nghiêm trọng "
             "nghĩa vụ theo Hợp đồng này, sau khi đã thông báo bằng văn bản trước ít nhất 07 "
             "ngày làm việc mà Bên vi phạm không khắc phục.")
    _cp(doc, "ĐIỀU 9. GIẢI QUYẾT TRANH CHẤP", bold=True)
    _cp(doc, "Mọi tranh chấp phát sinh từ hoặc liên quan đến Hợp đồng này trước hết được giải "
             "quyết thông qua thương lượng, hòa giải giữa hai Bên trong thời hạn 30 ngày kể từ "
             "ngày một Bên thông báo tranh chấp bằng văn bản. Trường hợp không thương lượng, "
             "hòa giải được, một trong hai Bên có quyền khởi kiện tại Tòa án nhân dân có thẩm "
             "quyền tại thành phố Đồng Nai để giải quyết theo quy định của pháp luật "
             "Việt Nam.")
    _cp(doc, "ĐIỀU 10. ĐIỀU KHOẢN CHUNG VÀ HIỆU LỰC HỢP ĐỒNG", bold=True)
    _cp(doc, "10.1. Mọi sửa đổi, bổ sung Hợp đồng này chỉ có hiệu lực khi được lập thành phụ "
             "lục văn bản có chữ ký và đóng dấu xác nhận của hai Bên. Phụ lục hợp đồng là bộ "
             "phận không tách rời của Hợp đồng này.")
    _cp(doc, "10.2. Hai Bên cam kết thực hiện đúng các điều khoản đã thỏa thuận trong Hợp "
             "đồng này trên tinh thần hợp tác, bình đẳng và cùng có lợi.")
    _cp(doc, "10.3. Hợp đồng này có hiệu lực kể từ ngày ký,và được lập thành 04 bản có giá "
             "trị pháp lý như nhau, mỗi Bên giữ 02 bản để thực hiện.")
    _sign_table(doc, "ĐẠI DIỆN BÊN BÁN (BÊN A)", "ĐẠI DIỆN BÊN MUA (BÊN B)", d)
    doc.add_page_break()

    # ---------------- 2. BIÊN BẢN GIAO NHẬN HÀNG HÓA ----------------
    _quoc_hieu(doc)
    _doc_title(doc, "BIÊN BẢN GIAO NHẬN HÀNG HÓA", d.get("so_bbgn", ""),
               subtitle=f"(Kèm theo Hợp đồng mua bán số: {d.get('so_hd', '')})")
    _cp(doc, f"Hôm nay, {ngay}, tại: {dia_diem_giao}. Chúng tôi gồm có:")
    _seller_party(doc)
    _buyer_party(doc, d)
    _cp(doc, "Hai bên cùng tiến hành bàn giao và tiếp nhận hàng hóa theo các nội dung chi "
             "tiết dưới đây:")
    rows = [[str(idx), str(it.get("name", "")), str(it.get("unit", "")),
             format_currency(safe_float(it.get("qty"))),
             format_currency(safe_float(it.get("qty")))]
            for idx, it in enumerate(items, 1)]
    _grid_table(doc, ["STT", "Tên hàng hóa / Quy cách", "ĐVT", "SL theo HĐ", "SL thực giao"],
                rows, [Cm(1.0), Cm(8.5), Cm(1.8), Cm(2.7), Cm(3.0)],
                aligns=[center, None, center, center, center])
    _cp(doc, "Xác nhận: Bên Mua đã kiểm tra số lượng và ngoại quan hàng hóa thực tế đối chiếu "
             "với chứng từ giao nhận, xác nhận Bên Bán đã giao đúng, đủ số lượng và hàng hóa "
             "nguyên vẹn.")
    _sign_table(doc, "ĐẠI DIỆN BÊN GIAO HÀNG", "ĐẠI DIỆN BÊN NHẬN HÀNG", d,
                left_note="", right_note="")
    doc.add_page_break()

    # ---------------- 3. BIÊN BẢN NGHIỆM THU HÀNG HÓA ----------------
    _quoc_hieu(doc)
    _doc_title(doc, "BIÊN BẢN NGHIỆM THU HÀNG HÓA", d.get("so_bbnt", ""),
               subtitle=f"(Căn cứ theo Hợp đồng mua bán số: {d.get('so_hd', '')})")
    _cp(doc, f"Hôm nay, {ngay}, hai bên tiến hành kiểm tra nghiệm thu:")
    _seller_party(doc)
    _buyer_party(doc, d)
    _cp(doc, "Hai Bên cùng tiến hành nghiệm thu và thống nhất hàng hóa theo các nội dung chi "
             "tiết dưới đây:")
    rows = [[str(idx), str(it.get("name", "")), str(it.get("unit", "")),
             format_currency(safe_float(it.get("qty"))),
             "Đúng số lượng, đạt tiêu chuẩn"]
            for idx, it in enumerate(items, 1)]
    _grid_table(doc, ["STT", "Tên hàng hóa / Quy cách", "ĐVT", "Số lượng", "Đánh giá"],
                rows, [Cm(1.0), Cm(7.5), Cm(1.8), Cm(2.2), Cm(4.5)],
                aligns=[center, None, center, center, None])
    _cp(doc, "KẾT LUẬN CỦA HỘI ĐỒNG NGHIỆM THU:", bold=True)
    _cp(doc, "1. Về số lượng & quy cách: Hàng hóa được cung cấp đủ số lượng, đúng chủng loại "
             "thỏa thuận.")
    _cp(doc, "2. Về chất lượng & vận hành: Đạt đầy đủ các thông số kỹ thuật tiêu chuẩn, không "
             "có lỗi hư hỏng.")
    _cp(doc, "3. Thời điểm kích hoạt bảo hành: 12 tháng chính thức được tính kể từ ngày ký "
             "Biên bản này.")
    _sign_table(doc, "ĐẠI DIỆN KỸ THUẬT BÊN BÁN", "ĐẠI DIỆN NGHIỆM THU BÊN MUA", d,
                left_note="", right_note="")
    doc.add_page_break()

    # ---------------- 4. GIẤY ĐỀ NGHỊ THANH TOÁN ----------------
    _quoc_hieu(doc)
    _doc_title(doc, "GIẤY ĐỀ NGHỊ THANH TOÁN", d.get("so_dntt", ""))
    _cp(doc, f"Kính gửi: BAN GIÁM ĐỐC - {str(d.get('ten_kh', '')).upper()}", bold=True)
    _cp(doc, f"Địa chỉ: {d.get('dia_chi_kh', '')}")
    _cp(doc, f"- Căn cứ Hợp đồng mua bán hàng hóa số: {d.get('so_hd', '')} giữa hai bên;")
    _cp(doc, f"- Căn cứ Biên bản giao nhận hàng hóa số: {d.get('so_bbgn', '')} và Biên bản "
             f"nghiệm thu số: {d.get('so_bbnt', '')};")
    _cp(doc, f"Công ty {COMPANY['short_name']} trân trọng đề nghị Quý Công ty thanh toán khoản "
             f"tiền mua hàng như sau:")
    _grid_table(doc, None, [
        ["1. Tổng giá trị Hợp đồng (bao gồm VAT):", f"{format_currency(tong)} VNĐ"],
        ["2. Số tiền Bên Mua đã thanh toán tạm ứng (Đợt 1):",
         f"{format_currency(dot1_amt)} VNĐ"],
        ["3. Số tiền đề nghị thanh toán đợt này (Đợt 2 / Quyết toán):",
         f"{format_currency(dot2_amt)} VNĐ"],
        ["4. Số tiền bằng chữ:", read_money_vietnamese(dot2_amt)],
    ], [Cm(11.0), Cm(6.0)], aligns=[None, right])
    _cp(doc, "THÔNG TIN TÀI KHOẢN THỤ HƯỞNG CỦA BÊN BÁN:", bold=True)
    _cp(doc, f"• Tên đơn vị thụ hưởng: {COMPANY['name']}")
    _cp(doc, f"• Số tài khoản: {COMPANY['bank_no']}")
    _cp(doc, f"• Mở tại Ngân hàng: {COMPANY['bank_name']}")
    _cp(doc, f"• Nội dung chuyển khoản: Thanh toán tiền hàng theo HĐ số {d.get('so_hd', '')}")
    table = doc.add_table(rows=1, cols=2)
    table.autofit = True
    cell = table.rows[0].cells[1]
    p1 = cell.paragraphs[0]
    run = p1.add_run("GIÁM ĐỐC")
    run.bold = True
    run.font.size = Pt(11)
    p1.alignment = center
    p2 = cell.add_paragraph()
    run2 = p2.add_run("(Ký tên, đóng dấu)")
    run2.italic = True
    run2.font.size = Pt(11)
    p2.alignment = center
    for _ in range(4):
        cell.add_paragraph()
    p3 = cell.add_paragraph()
    run3 = p3.add_run(COMPANY["rep_name"])
    run3.bold = True
    run3.font.size = Pt(11)
    p3.alignment = center
    doc.add_page_break()

    # ---------------- 5. BIÊN BẢN THANH LÝ HỢP ĐỒNG MUA BÁN ----------------
    _quoc_hieu(doc)
    ngay_ky = d.get("ngay_ky")
    ngay_ky_str = ngay_ky.strftime("%d/%m/%Y") if ngay_ky else ""
    _doc_title(doc, "BIÊN BẢN THANH LÝ HỢP ĐỒNG MUA BÁN", d.get("so_bbtl", ""),
               subtitle=f"(Căn cứ Hợp đồng mua bán hàng hóa số: {d.get('so_hd', '')}, "
                        f"ký ngày {ngay_ky_str})")
    _cp(doc, f"Hôm nay, {ngay}, hai Bên gồm có:")
    _seller_party(doc)
    _buyer_party(doc, d)
    _cp(doc, "Hai Bên cùng thống nhất nghiệm thu thanh lý Hợp đồng:")
    _cp(doc, "ĐIỀU 1. ĐÁNH GIÁ NGHĨA VỤ GIAO NHẬN HÀNG HÓA", bold=True)
    _cp(doc, "Bên Bán đã hoàn thành việc giao toàn bộ hàng hóa đúng số lượng, chất lượng theo "
             "thỏa thuận.")
    _cp(doc, "ĐIỀU 2. ĐỐI SOÁT VÀ QUYẾT TOÁN TÀI CHÍNH", bold=True)
    _cp(doc, f"• Tổng giá trị Hợp đồng thanh toán (đã có VAT): {format_currency(tong)} VNĐ.")
    _cp(doc, f"• Số tiền Bên Mua đã thanh toán cho Bên Bán: {format_currency(tong)} VNĐ.")
    _cp(doc, "• Số tiền còn lại Bên Mua phải thanh toán: 0 (Không) đồng. Hai Bên hoàn tất "
             "nghĩa vụ tài chính.")
    _cp(doc, "ĐIỀU 3. DUY TRÌ NGHĨA VỤ BẢO HÀNH", bold=True)
    _cp(doc, "Trách nhiệm bảo hành kỹ thuật của Bên Bán vẫn tiếp tục có hiệu lực cho đến hết "
             "ngày hết hạn bảo hành.")
    _sign_table(doc, "ĐẠI DIỆN BÊN BÁN (BÊN A)", "ĐẠI DIỆN BÊN MUA (BÊN B)", d,
                left_note="", right_note="")

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# Giữ tên hàm cũ để tương thích nếu nơi khác import
create_contract_bundle = build_contract_bundle


# ---------------------------------------------------------------- báo giá / phiếu giao (Word)
def _company_header_docx(doc, company):
    """Tiêu đề công ty kèm logo góc trái (nếu có Logo.png), cân đối hai bên."""
    lines = [(str(company.get("name", "")).upper(), True, 14)]
    if company.get("address"):
        lines.append((f"Địa chỉ: {company['address']}", False, 11))
    contact = "  |  ".join(filter(None, [
        f"MST: {company['mst']}" if company.get("mst") else "",
        f"Điện thoại: {company['phone']}" if company.get("phone") else "",
        f"Email: {company['email']}" if company.get("email") else "",
    ]))
    if contact:
        lines.append((contact, False, 11))
    if company.get("bank_no"):
        bank = f"Số tài khoản: {company['bank_no']}"
        if company.get("bank_name"):
            bank += f" tại {company['bank_name']}"
        lines.append((bank, False, 11))

    def fill(cell, first=False):
        for i, (text, bold, size) in enumerate(lines):
            para = cell.paragraphs[0] if (first and i == 0) else cell.add_paragraph()
            run = para.add_run(text)
            run.bold = bold
            run.font.size = Pt(size)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.space_after = Pt(0)

    logo_path = _company_logo_path(company)
    if logo_path is not None:
        table = doc.add_table(rows=1, cols=2)
        table.autofit = False
        table.columns[0].width = Cm(3.2)
        table.columns[1].width = Cm(13.8)
        logo_cell, info_cell = table.rows[0].cells
        logo_cell.width = Cm(3.2)
        info_cell.width = Cm(13.8)
        try:
            run = logo_cell.paragraphs[0].add_run()
            run.add_picture(str(logo_path), width=Cm(2.6))
        except Exception:
            pass
        fill(info_cell, first=True)
    else:
        for text, bold, size in lines:
            _p(doc, text, bold=bold, align=WD_ALIGN_PARAGRAPH.CENTER,
               size=size, space_after=0)
    _p(doc, "------------------------------------------------------------",
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)


def _customer_docx(doc, customer):
    _p(doc, f"Kính gửi: {str(customer.get('name', '')).upper()}", bold=True)
    if customer.get("contact"):
        _p(doc, f"Người nhận: {customer['contact']}")
    if customer.get("address"):
        _p(doc, f"Địa chỉ: {customer['address']}")
    if customer.get("phone"):
        _p(doc, f"Điện thoại: {customer['phone']}")
    if customer.get("mst"):
        _p(doc, f"Mã số thuế: {customer['mst']}")


def build_quote_docx(company, customer, items, number="", date_str="",
                     title="BÁO GIÁ", intro=None, terms=None):
    """Bản Word của báo giá — cùng nội dung với bản PDF."""
    from core.pdf_gen import DEFAULT_TERMS
    color = tuple(company.get("color") or (31, 78, 120))
    doc = _setup_doc(watermark_logo=_company_logo_path(company))
    _company_header_docx(doc, company)
    title_para = _p(doc, title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                    size=18, space_after=0)
    title_para.runs[0].font.color.rgb = RGBColor(*color)
    meta = "   |   ".join(filter(None, [
        f"Số: {number}" if number else "",
        f"Ngày: {date_str}" if date_str else "",
    ]))
    if meta:
        _p(doc, meta, align=WD_ALIGN_PARAGRAPH.RIGHT, size=11)
    _customer_docx(doc, customer or {})
    if intro:
        _p(doc, intro)
    _items_table(doc, items, with_price=True, color=color)
    subtotal = sum(safe_float(it.get("qty")) * safe_float(it.get("price")) for it in items)
    vat_total = sum(safe_float(it.get("qty")) * safe_float(it.get("price"))
                    * safe_float(it.get("vat_rate", 0)) / 100 for it in items)
    rates = sorted({safe_float(it.get("vat_rate", 0)) for it in items})
    vat_label = "Thuế GTGT" + (f" ({format_currency(rates[0])}%)" if len(rates) == 1 else "")
    _p(doc, f"Cộng tiền hàng: {format_currency(subtotal)} VNĐ")
    _p(doc, f"{vat_label}: {format_currency(vat_total)} VNĐ")
    _p(doc, f"TỔNG THANH TOÁN: {format_currency(subtotal + vat_total)} VNĐ", bold=True)
    _p(doc, f"Bằng chữ: {read_money_vietnamese(subtotal + vat_total)}", italic=True)
    terms = DEFAULT_TERMS if terms is None else terms
    if terms:
        _p(doc, "Điều khoản:", bold=True)
        for term in terms:
            _p(doc, f"- {term}", size=12)
    if company.get("closing"):
        _p(doc, company["closing"], italic=True)
    _signature(doc, "XÁC NHẬN CỦA KHÁCH HÀNG", "ĐẠI DIỆN ĐƠN VỊ BÁO GIÁ",
               right_name=company.get("rep_name", ""))
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def build_delivery_docx(customer, items, number="", date_str=""):
    """Bản Word của phiếu giao hàng An Lộc Phát."""
    doc = _setup_doc()
    _company_header_docx(doc, COMPANY)
    _p(doc, "PHIẾU GIAO HÀNG", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
       size=18, space_after=0)
    meta = "   |   ".join(filter(None, [
        f"Số: {number}" if number else "",
        f"Ngày: {date_str}" if date_str else "",
    ]))
    if meta:
        _p(doc, meta, align=WD_ALIGN_PARAGRAPH.RIGHT, size=11)
    _customer_docx(doc, customer or {})
    _items_table(doc, items, with_price=False)
    _signature(doc, "ĐẠI DIỆN BÊN NHẬN", "ĐẠI DIỆN BÊN GIAO")
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def build_report_docx(title, headers, rows, subtitle=None, footer_line=None):
    """Báo cáo Word dạng bảng: tiêu đề + bảng dữ liệu + dòng tổng kết."""
    doc = _setup_doc()
    _company_header_docx(doc, COMPANY)
    _p(doc, title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16, space_after=0)
    if subtitle:
        _p(doc, subtitle, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=11)
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        run = cell.paragraphs[0].add_run(str(h))
        run.bold = True
        run.font.size = Pt(11)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            run = cells[i].paragraphs[0].add_run(str(value))
            run.font.size = Pt(11)
    if footer_line:
        _p(doc, footer_line, bold=True)
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def build_debt_letter_docx(customer_name, debt_rows, as_of_str, deadline_str):
    """Thư xác nhận công nợ theo từng khách (Word, letterhead/logo An Lộc Phát)."""
    doc = _setup_doc()
    _company_header_docx(doc, COMPANY)
    _p(doc, "THƯ XÁC NHẬN CÔNG NỢ", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
       size=17, space_after=6)
    _p(doc, f"Kính gửi: {customer_name.upper()}", bold=True)
    _p(doc, f"{COMPANY['name'].title()} (MST: {COMPANY['mst']}; địa chỉ: "
            f"{COMPANY['address']}) xin gửi bảng đối chiếu công nợ phát sinh từ "
            f"các đơn hàng giữa hai bên tính đến ngày {as_of_str}.")
    headers = ["STT", "Mã đơn", "Ngày / Trạng thái", "Tổng tiền", "Đã thu", "Còn nợ"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        run = cell.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(11)
        _shade_cell(cell, (31, 78, 120))
        run.font.color.rgb = RGBColor(255, 255, 255)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    total_debt = 0.0
    for i, r in enumerate(debt_rows, 1):
        total_debt += safe_float(r.get("debt"))
        values = [str(i), str(r.get("order_id", "")),
                  f"{r.get('date', '')} / {r.get('status', '')}",
                  format_currency(r.get("total")), format_currency(r.get("paid")),
                  format_currency(r.get("debt"))]
        cells = table.add_row().cells
        for j, v in enumerate(values):
            run = cells[j].paragraphs[0].add_run(v)
            run.font.size = Pt(11)
            if j >= 3:
                cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _p(doc, f"TỔNG CÔNG NỢ CÒN PHẢI THANH TOÁN: {format_currency(total_debt)} VNĐ",
       bold=True)
    _p(doc, f"Bằng chữ: {read_money_vietnamese(total_debt)}", italic=True)
    _p(doc, f"Kính đề nghị Quý khách kiểm tra, xác nhận số liệu trên và sắp xếp "
            f"thanh toán trước ngày {deadline_str} về tài khoản: "
            f"{COMPANY['bank_no']} — {COMPANY['bank_name']}, chủ tài khoản: "
            f"{COMPANY['name']}. Nội dung chuyển khoản: {customer_name} thanh toán công nợ.")
    _p(doc, f"Trường hợp số liệu chưa khớp, Quý khách vui lòng liên hệ "
            f"{COMPANY['phone']} hoặc {COMPANY['email']} để hai bên đối chiếu lại. "
            f"Xin chân thành cảm ơn sự hợp tác của Quý khách.")
    _signature(doc, "XÁC NHẬN CỦA KHÁCH HÀNG", "ĐẠI DIỆN AN LỘC PHÁT",
               right_name=COMPANY.get("rep_name", ""))
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()
