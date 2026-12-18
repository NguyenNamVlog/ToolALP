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
from docx.shared import Cm, Pt

from core.config import COMPANY, LOGO_IMAGE
from core.utils import format_currency, read_money_vietnamese, safe_float


def _add_watermark(doc):
    """Logo chìm giữa trang trên mọi trang (nếu có Logo.png cạnh app.py)."""
    if not LOGO_IMAGE.exists():
        return
    try:
        section = doc.sections[0]
        header = section.header
        paragraph = header.paragraphs[0]
        run = paragraph.add_run()
        inline = run.add_picture(str(LOGO_IMAGE), width=Cm(12))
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


def _setup_doc():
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
    _add_watermark(doc)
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


def _items_table(doc, items, with_price=True):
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


def build_contract_bundle(d):
    """Trả về bytes file .docx gồm 5 văn bản, mỗi văn bản một trang riêng."""
    doc = _setup_doc()
    _add_header_logo(doc)
    items = d.get("items", [])

    # ---------------- 1. HỢP ĐỒNG MUA BÁN ----------------
    _header(doc)
    _p(doc, "HỢP ĐỒNG CUNG CẤP HÀNG HÓA, DỊCH VỤ", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16)
    _p(doc, f"Số: {d.get('so_hd', '')}", align=WD_ALIGN_PARAGRAPH.CENTER)
    _date_line(doc, d)
    _p(doc, "- Căn cứ Bộ luật Dân sự số 91/2015/QH13 ngày 24/11/2015 và các văn bản pháp luật liên quan;")
    _p(doc, "- Căn cứ Luật Thương mại số 36/2005/QH11 ngày 14/06/2005 và các văn bản pháp luật liên quan;")
    _p(doc, "- Căn cứ nhu cầu và khả năng của hai bên;")
    _p(doc, "Hôm nay, chúng tôi gồm có:, italic=True ")
    _buyer_block(doc, d)
    _seller_block(doc)
    _p(doc, "Hai bên thống nhất ký kết hợp đồng với các điều khoản sau:, italic=True ")
    _p(doc, "ĐIỀU 1: NỘI DUNG HỢP ĐỒNG", bold=True)
    _p(doc, "Bên B đồng ý bán và Bên A đồng ý mua các hàng hóa/dịch vụ sau:")
    _items_table(doc, items, with_price=True)
    _totals(doc, d)
    _p(doc, "ĐIỀU 2: THỜI GIAN VÀ ĐỊA ĐIỂM GIAO HÀNG", bold=True)
    _p(doc, f"Thời gian giao hàng: {d.get('thoi_gian_giao', '')}")
    _p(doc, f"Địa điểm giao hàng: {d.get('dia_diem_giao', '')}")
    _p(doc, "- Bên Mua: có trách nhiệm kiểm tra hàng hóa khi nhận. Mọi sự thiếu sót hoặc hư hỏng phải được lập biên bản và có thông báo cho Bên Bán trong vòng 2 ngày làm việc.")
    _p(doc, "ĐIỀU 3: THANH TOÁN", bold=True)
    _p(doc, f"Đợt 1: Bên A thanh toán {format_currency(d.get('dot1_pct', 0))}% giá trị hợp đồng, "
            f"tương ứng {format_currency(d.get('dot1_amt', 0))} VNĐ ngay sau khi ký hợp đồng.")
    _p(doc, f"Đợt 2: Bên A thanh toán {format_currency(d.get('dot2_pct', 0))}% còn lại, "
            f"tương ứng {format_currency(d.get('dot2_amt', 0))} VNĐ ,Sau khi Bên Mua nhận đủ hàng hóa, xác nhận chất lượng, nghiệm thu và Bên Bán cung cấp hóa đơn tài chính hợp pháp cho Bên Mua.")
    _p(doc, f"Hình thức thanh toán: chuyển khoản vào tài khoản {COMPANY['bank_no']} "
            f"tại {COMPANY['bank_name']} hoặc tiền mặt.")
    _p(doc, "ĐIỀU 4: CHẤT LƯỢNG HÀNG HÓA, DỊCH VỤ", bold=True)
    _p(doc, "Hàng hóa do Bên Bán cung cấp phải đảm bảo đúng các tiêu chuẩn kỹ thuật, quy cách như mô tả trong Điều 1 của hợp đồng. "
            "Bên Mua cam kết thanh toán đúng hạn theo Điều 3.")
    _p(doc, "ĐIỀU 5: TRÁCH NHIỆM CỦA CÁC BÊN", bold=True)
    _p(doc, "1. Trách nhiệm Bên Bán:"
             "  Cung cấp hàng hóa đúng chủng loại, số lượng, chất lượng, tiêu chuẩn kỹ thuật và thời gian theo thỏa thuận.")
    _p(doc, "2. Trách nhiệm Bên Mua:"
	            "- Thanh toán đầy đủ và đúng hạn cho Bên Bán theo thỏa thuận."
	            "- Nhận hàng hóa theo đúng địa điểm và thời gian đã thỏa thuận. Khi nhận hàng, bên mua có trách nhiệm kiểm tra chất lượng, quy cách hàng hóa tại chỗ. Nếu phát hiện hàng thiếu hoặc không đúng tiêu chuẩn chất lượng v.v… thì lập biên bản tại chỗ, yêu cầu bên bán xác nhận."
	            "- Cung cấp đầy đủ thông tin cần thiết cho Bên Bán để thực hiện hợp đồng.")
    _p(doc, "ĐIỀU 6: PHẠT KHI VI PHẠM HỢP ĐỒNG", bold=True)
    _p(doc, "1. Hai bên không được tự ý hủy bỏ hợp đồng khi không có sự bàn bạc, thỏa thuận giữa hai bên."
            "2. Nếu bên A giao hàng chậm trễ tiến độ như đã cam kết thì phải chịu bền bù 1%/tuần trên tổng giá trị hàng giao chậm nhưng không quá 8% tổng giá trị phần nghĩa vụ hợp đồng vi phạm. Không áp dụng phạt chậm hoặc trễ tiến độ trong các trường hợp bất khả kháng như chiến tranh, bạo loạn, dịch bệnh, đình công, thiên tai, lũ lụt gây ảnh hưởng đến tiến độ vận chuyển hàng hóa… "
            "3. Nếu Bên B chậm thanh toán cho Bên A thì phải chịu đền bù 1% / tuần trên tổng giá trị chậm thanh toán nhưng không quá 8% tổng giá trị phần nghĩa vụ hợp đồng bị vi phạm.")
    _p(doc, "ĐIỀU 7: BẤT KHẢ KHÁNG VÀ GIẢI QUYẾT TRANH CHẤP", bold=True)
    _p(doc, "1. Bất khả kháng nghĩa là các sự kiện xảy ra một cách khách quan, không thể lường trước được và không thể khắc phục được mặc dù đã áp dụng mọi biện pháp cần thiết trong khả năng cho phép, một trong các Bên vẫn không có khả năng thực hiện được nghĩa vụ của mình theo Hợp đồng này; gồm nhưng không giới hạn ở: thiên tai, hỏa hoạn, lũ lụt, chiến tranh, can thiệp của chính quyền bằng vũ trang, cản trở giao thông vận tải và các sự kiện khác tương tự."
	        "2. Khi xảy ra sự kiện bất khả kháng, bên gặp phải bất khả kháng phải thông báo cho bên kia tình trạng thực tế, đề xuất phương án xử lý và nỗ lực giảm thiểu tổn thất, thiệt hại đến mức thấp nhất có thể."
	        "3. Trừ trường hợp bất khả kháng, hai bên phải thực hiện đầy đủ và đúng thời hạn các nội dung của hợp đồng này. Trong quá trình thực hiện hợp đồng, nếu có vướng mắc từ bất kỳ bên nào, hai bên sẽ cùng nhau giải quyết trên tinh thần hợp tác. Trong trường hợp không tự giải quyết được, hai bên thống nhất đưa ra giải quyết tại Tòa án Nhân dân có thẩm quyền tại nơi thực hiện hợp đồng.")
     _p(doc, "ĐIỀU 8: ĐIỀU 8. ĐIỀU KHOẢN CHUNG", bold=True)
     _p(doc,"- Hợp đồng này có hiệu lực kể từ ngày ký và chấm dứt khi hai bên hoàn thành nghĩa vụ của mình. "
            "- Mọi sửa đổi, bổ sung hợp đồng phải được lập thành văn bản và có chữ ký của đại diện hai bên "
            "- Hợp đồng được lập thành 04 bản, mỗi bên giữ 02 bản có giá trị pháp lý như nhau.")
    _signature(doc, "ĐẠI DIỆN BÊN A", "ĐẠI DIỆN BÊN B", left_name=str(d.get("nguoi_dd", "")))
    doc.add_page_break()

    # ---------------- 2. BIÊN BẢN GIAO NHẬN ----------------
    _header(doc)
    _p(doc, "BIÊN BẢN GIAO NHẬN HÀNG HÓA", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16)
    _p(doc, f"Số: {d.get('so_bbgn', '')}", align=WD_ALIGN_PARAGRAPH.CENTER)
    _date_line(doc, d)
    _p(doc, f"Căn cứ Hợp đồng mua bán số {d.get('so_hd', '')};")
    _buyer_block(doc, d, label="BÊN NHẬN (BÊN A)")
    _seller_block(doc, label="BÊN GIAO (BÊN B)")
    _p(doc, "Hai bên tiến hành giao nhận các hàng hóa sau:")
    _items_table(doc, items, with_price=False)
    _p(doc, "Bên A đã kiểm tra và xác nhận nhận đủ số lượng, đúng chủng loại như trên. "
            "Biên bản được lập thành 02 bản, mỗi bên giữ 01 bản.")
    _signature(doc, "ĐẠI DIỆN BÊN NHẬN", "ĐẠI DIỆN BÊN GIAO",
               left_name=str(d.get("nguoi_dd", "")))
    doc.add_page_break()

    # ---------------- 3. BIÊN BẢN NGHIỆM THU ----------------
    _header(doc)
    _p(doc, "BIÊN BẢN NGHIỆM THU", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16)
    _p(doc, f"Số: {d.get('so_bbnt', '')}", align=WD_ALIGN_PARAGRAPH.CENTER)
    _date_line(doc, d)
    _p(doc, f"Căn cứ Hợp đồng mua bán số {d.get('so_hd', '')} và Biên bản giao nhận số {d.get('so_bbgn', '')};")
    _buyer_block(doc, d, label="BÊN A")
    _seller_block(doc, label="BÊN B")
    _p(doc, "Sau khi kiểm tra, hai bên thống nhất nghiệm thu các hạng mục sau:")
    _items_table(doc, items, with_price=True)
    _totals(doc, d)
    _p(doc, "Kết luận: Hàng hóa/dịch vụ đạt yêu cầu về số lượng và chất lượng theo hợp đồng. "
            "Bên A đồng ý nghiệm thu và thanh toán theo Điều 3 của hợp đồng.")
    _signature(doc, "ĐẠI DIỆN BÊN A", "ĐẠI DIỆN BÊN B", left_name=str(d.get("nguoi_dd", "")))
    doc.add_page_break()

    # ---------------- 4. ĐỀ NGHỊ THANH TOÁN ----------------
    _header(doc)
    _p(doc, "ĐỀ NGHỊ THANH TOÁN", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16)
    _p(doc, f"Số: {d.get('so_dntt', '')}", align=WD_ALIGN_PARAGRAPH.CENTER)
    _date_line(doc, d)
    _p(doc, f"Kính gửi: {str(d.get('ten_kh', '')).upper()}", bold=True)
    _p(doc, f"Căn cứ Hợp đồng mua bán số {d.get('so_hd', '')} và Biên bản nghiệm thu số {d.get('so_bbnt', '')},")
    _p(doc, f"{COMPANY['name']} đề nghị Quý công ty thanh toán số tiền còn lại của hợp đồng:")
    _p(doc, f"Tổng giá trị hợp đồng: {format_currency(d.get('tong_tien', 0))} VNĐ")
    _p(doc, f"Đã thanh toán đợt 1: {format_currency(d.get('dot1_amt', 0))} VNĐ")
    _p(doc, f"Số tiền đề nghị thanh toán đợt 2: {format_currency(d.get('dot2_amt', 0))} VNĐ", bold=True)
    _p(doc, f"Bằng chữ: {read_money_vietnamese(d.get('dot2_amt', 0))}", italic=True)
    _p(doc, f"Vui lòng chuyển khoản vào tài khoản: {COMPANY['bank_no']} "
            f"tại {COMPANY['bank_name']}.")
    _p(doc, "Trân trọng cảm ơn sự hợp tác của Quý công ty.")
    _signature(doc, "", "ĐẠI DIỆN ĐƠN VỊ ĐỀ NGHỊ")
    doc.add_page_break()

    # ---------------- 5. BIÊN BẢN THANH LÝ ----------------
    _header(doc)
    _p(doc, "BIÊN BẢN THANH LÝ HỢP ĐỒNG", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=16)
    _p(doc, f"Số: {d.get('so_bbtl', '')}", align=WD_ALIGN_PARAGRAPH.CENTER)
    _date_line(doc, d)
    _p(doc, f"Căn cứ Hợp đồng mua bán số {d.get('so_hd', '')};")
    _buyer_block(doc, d)
    _seller_block(doc)
    _p(doc, "Hai bên thống nhất thanh lý hợp đồng với nội dung sau:")
    _p(doc, f"1. Lý do thanh lý: {d.get('thanh_ly_reason', '')}")
    _p(doc, f"2. Tổng giá trị hợp đồng: {format_currency(d.get('tong_tien', 0))} VNĐ. "
            "Hai bên đã hoàn thành đầy đủ nghĩa vụ giao hàng và thanh toán theo hợp đồng.")
    _p(doc, f"3. Ghi chú khác: {d.get('thanh_ly_note', '')}")
    _p(doc, "4. Kể từ ngày ký biên bản này, hợp đồng chấm dứt hiệu lực và hai bên không còn "
            "nghĩa vụ hay khiếu nại nào liên quan. Biên bản được lập thành 02 bản, mỗi bên giữ 01 bản.")
    _signature(doc, "ĐẠI DIỆN BÊN A", "ĐẠI DIỆN BÊN B", left_name=str(d.get("nguoi_dd", "")))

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

    if LOGO_IMAGE.exists():
        table = doc.add_table(rows=1, cols=2)
        table.autofit = False
        table.columns[0].width = Cm(3.2)
        table.columns[1].width = Cm(13.8)
        logo_cell, info_cell = table.rows[0].cells
        logo_cell.width = Cm(3.2)
        info_cell.width = Cm(13.8)
        try:
            run = logo_cell.paragraphs[0].add_run()
            run.add_picture(str(LOGO_IMAGE), width=Cm(2.6))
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
    doc = _setup_doc()
    _company_header_docx(doc, company)
    _p(doc, title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=18, space_after=0)
    meta = "   |   ".join(filter(None, [
        f"Số: {number}" if number else "",
        f"Ngày: {date_str}" if date_str else "",
    ]))
    if meta:
        _p(doc, meta, align=WD_ALIGN_PARAGRAPH.RIGHT, size=11)
    _customer_docx(doc, customer or {})
    if intro:
        _p(doc, intro)
    _items_table(doc, items, with_price=True)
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
