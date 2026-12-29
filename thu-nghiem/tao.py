"""Sinh văn bản giả để thử add-in: python thu-nghiem/tao.py [tên file] (cần python-docx, Pillow).

Tên cơ quan, người và số liệu đều bịa. Mã L.. là ca trong NGHIEN-CUU-VIDEO.md.
"""
import io
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as CAN, WD_BREAK, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from phong_cu import ma_cu  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
G, D, T = CAN.CENTER, CAN.JUSTIFY, CAN.LEFT


def van_ban(kho, le):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = map(Mm, kho)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = map(Mm, le)
    return d


def doan(noi, chu, can=D, co=14, dam=False, ng=False, phong="Times New Roman", thut=0, truoc=0, sau=0, gian=1.0, moi=True):
    p = noi.add_paragraph() if moi else noi.paragraphs[0]
    f = p.paragraph_format
    f.alignment, f.first_line_indent, f.space_before, f.space_after = can, Mm(thut), Pt(truoc), Pt(sau)
    if gian > 5:
        f.line_spacing_rule, f.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(gian)
    else:
        f.line_spacing = gian
    r = p.add_run(chu)
    r.font.name, r.font.size, r.bold, r.italic = phong, Pt(co), dam, ng
    r._r.rPr.rFonts.set(qn("w:cs"), phong)
    return p


def bang(d, trai, phai, cot=(58, 102)):
    """Hai cột, mỗi dòng là (chữ, tùy chọn của doan). cot: bề rộng tính bằng mm, 102 vừa đủ cho Quốc hiệu cỡ 13 một dòng."""
    t = d.add_table(1, 2)
    t.autofit = False
    for c, o, rong in zip(t.columns, t.rows[0].cells, cot):
        c.width = o.width = Mm(rong)
    for o, ds in zip(t.rows[0].cells, (trai, phai)):
        for i, (chu, k) in enumerate(ds):
            doan(o, chu, moi=i > 0, **{"can": G, **k})
    return t


def ke(o, sau, le):
    """Đường kẻ là viền của đoạn trống chèn sau đoạn thứ `sau` trong ô, thụt mỗi bên `le` pt."""
    p = o.add_paragraph()
    o.paragraphs[sau]._p.addnext(p._p)
    f = p.paragraph_format
    f.left_indent = f.right_indent = Pt(le)
    f.space_before = f.space_after = Pt(0)
    p._p.get_or_add_pPr().insert_element_before(parse_xml(
        f'<w:pBdr xmlns:w="{W}"><w:top w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>'),
        "w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr")


def net(p, x, y, dai):
    """Đường kẻ là nét vẽ rời, như người dùng hay vẽ bằng Insert Shapes."""
    p.add_run()._r.append(parse_xml(
        f'<w:pict xmlns:w="{W}" xmlns:v="urn:schemas-microsoft-com:vml"><v:line style="position:absolute;z-index:1" '
        f'from="{x}pt,{y}pt" to="{x + dai}pt,{y}pt" strokeweight=".75pt"/></w:pict>'))


def duong_ke_loi():
    d = van_ban((210, 297), (20, 20, 30, 20))
    t = bang(d, [("UBND TỈNH MẪU", dict(co=13)), ("SỞ THÍ DỤ", dict(co=13, dam=True)), ("Số: 12/TB-STD", dict(co=13))],
             [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=12, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(co=13, dam=True)),
              ("Hà Nội, ngày 15 tháng 01 năm 2026", dict(co=13, ng=True))])
    trai, phai = t.rows[0].cells
    net(trai.paragraphs[1], 9, 17, 140)             # L07: dài gấp đôi tên cơ quan
    ke(phai, 1, 111)                                # tiêu ngữ: kẻ ngắn hơn dòng chữ
    doan(d, "THÔNG BÁO", G, dam=True)
    doan(d, "Về lịch thử nghiệm phần mềm", G, dam=True).runs[0].underline = True
    k = dict(thut=12.7, sau=6)
    doan(d, "Sở Thí dụ thông báo lịch thử nghiệm phần mềm.", **k)
    doan(d, "Các đơn vị cử người tham dự đúng giờ./.", **k)
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Các đơn vị;", dict(can=T, co=11)), ("- Lưu: VT, TH.", dict(can=T, co=11))],
         [("GIÁM ĐỐC", dict(dam=True)), ("", {}), ("Nguyễn Văn Mẫu", dict(dam=True))])
    return d


def ke_go_tay():
    """L04, L06: tiêu ngữ viết hoa hết, đường kẻ thay bằng dãy gạch gõ tay hoặc gạch chân."""
    d = van_ban((210, 297), (20, 20, 30, 20))
    t = bang(d, [("UBND TỈNH MẪU", dict(co=13)), ("SỞ THÍ DỤ", dict(co=13, dam=True)), ("--------", dict(co=13)),        # L06
                 ("Số: 15/TB-STD", dict(co=13))],
             [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=12, dam=True)), ("ĐỘC LẬP - TỰ DO - HẠNH PHÚC", dict(co=13, dam=True)),   # L04
              ("Hà Nội, ngày 20 tháng 01 năm 2026", dict(co=13, ng=True))])
    t.rows[0].cells[1].paragraphs[1].runs[0].underline = True                                                            # L06
    doan(d, "THÔNG BÁO", G, dam=True)
    doan(d, "Về lịch trực thử nghiệm phần mềm", G, dam=True)
    doan(d, "__________", G)                                                                                             # L06
    k = dict(thut=12.7, sau=6)
    doan(d, "Sở Thí dụ thông báo lịch trực thử nghiệm phần mềm.", **k)
    doan(d, "Các đơn vị cử người trực đúng giờ./.", **k)
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Các đơn vị;", dict(can=T, co=11)), ("- Lưu: VT, TH.", dict(can=T, co=11))],
         [("GIÁM ĐỐC", dict(dam=True)), ("", {}), ("Nguyễn Văn Mẫu", dict(dam=True))])
    return d


def so_trang(noi):
    p = noi.paragraphs[0]
    p.alignment = G
    for kieu, chu in (("begin", 0), (None, "PAGE"), ("end", 0)):
        r = p.add_run()._r
        e = OxmlElement("w:fldChar" if kieu else "w:instrText")
        if kieu:
            e.set(qn("w:fldCharType"), kieu)
        else:
            e.text = chu
        r.append(e)


def chinh_ta():
    d = van_ban((210, 297), (20, 20, 30, 15))
    for chu in ("Các nghành, địa phương đựơc giao xử dụng kinh phí phải báo cáo trứơc ngày 15 hàng tháng.",
                "Trưòng hợp chậm chễ , đơn vị phải giãi trình bằng văn bản với với Sở.",
                "Không xử dụng kinh phí sai mục đích,đúng quy định.",
                "Câu này đúng: giám sát nhập khẩu, hồ sơ xuất cảnh, Bắc Kạn, Đắk Lắk, UBND, HĐND, Mát-xcơ-va, thủy lợi, thuỷ lợi."):
        doan(d, chu, thut=10, sau=6)
    return d


def phong_cu():
    """Công văn gõ bằng TCVN3, một đoạn VNI, hai đoạn đánh số tự động."""
    d = van_ban((210, 297), (20, 20, 30, 20))
    tcvn = {"phong": ".VnTime"}
    bang(d, [("Ủy ban nhân dân tỉnh Mẫu", {**tcvn, "phong": ".VnTimeH", "co": 13}), ("Sở Văn thư Mẫu", {"phong": ".VnTimeH", "co": 13, "dam": True}),
             ("Số: 12/SVT-VP", {**tcvn, "co": 13})],
         [("Cộng hòa xã hội chủ nghĩa Việt Nam", {"phong": ".VnTimeH", "co": 13, "dam": True}), ("Độc lập - Tự do - Hạnh phúc", {**tcvn, "dam": True}),
          ("Thành phố Mẫu, ngày 05 tháng 12 năm 2026", {**tcvn, "ng": True})])
    doan(d, "Kính gửi: Các phòng, ban trực thuộc.", G, sau=6, **tcvn)
    doan(d, "Để thống nhất việc quản lý văn bản, Sở đề nghị các đơn vị thực hiện:", thut=10, sau=6, **tcvn)
    for chu in ("Rà soát các mẫu văn bản đang dùng.", "Gửi kết quả về Văn phòng Sở."):
        doan(d, chu, sau=6, **tcvn).style = "List Number"
    doan(d, "Đoạn này được chép từ một văn bản dùng phông VNI, nghĩa là mã chữ khác hẳn./.", thut=10, sau=6, phong="VNI-Times")
    for p in list(d.paragraphs) + [p for t in d.tables for o in t.rows[0].cells for p in o.paragraphs]:
        for r in p.runs:
            r.text = ma_cu(r.text, "vni" if r.font.name.startswith("VNI") else "tcvn")
            r._r.rPr.rFonts.set(qn("w:hAnsi"), r.font.name)
    return d


def cong_van_loi():
    d = van_ban((215.9, 279.4), (25.4, 25.4, 25.4, 25.4))                         # L01, L02
    a = dict(phong="Arial")
    bang(d, [("UBND TỈNH MẪU", dict(co=13)), ("SỞ THÍ DỤ", dict(co=13, dam=True)), ("Số: 5/CV-STD", dict(co=13)),       # L09
             ("V/v báo cáo tình hình thử nghiệm phần mềm", dict(co=13, dam=True, can=T))],                              # L12
         [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=14, dam=True)), ("Độc lập – Tự do – Hạnh Phúc", dict(dam=True)),   # L03, L05
          ("Hà Nội ngày 5 tháng 1 năm 2026", {})], cot=(82, 82))                                                                      # L10
    doan(d, "Kính gửi:", T)
    doan(d, "- Ủy ban nhân dân các huyện;", T, thut=20)                                                                 # L13
    doan(d, "- Các phòng, đơn vị thuộc Sở.", T, thut=5)
    doan(d, "")
    doan(d, "      Thực hiện kế hoạch năm, Sở Thí dụ đề nghị các đơn vị  báo cáo theo khoản 2 điều 5 của Quy chế.", T, **a)    # L14
    doan(d, "")                                                                                                          # L15
    doan(d, "1. Nội dung báo cáo", dam=True, co=12)
    doan(d, "a) Số người dùng thử;", co=12)
    doan(d, "d) Số lỗi đã gặp;", co=12)
    doan(d, "e) Kiến nghị.", co=12)                                                                                     # L16
    doan(d, "Đề nghị các đơn vị gửi báo cáo trước ngày 20 tháng 01 năm 2026.", gian=2.0)
    bang(d, [("Nơi nhận:", dict(can=T)), ("- Như trên;", dict(can=T)), ("- Lưu VT;", dict(can=T))],                       # L21
         [("TL. GIÁM ĐỐC", dict(dam=True)), ("", {}), ("", {}), ("ThS. NGUYỄN VĂN MẪU", dict(dam=True))])                 # L19, L20
    so_trang(d.sections[0].footer)                                                                                       # L18
    return d


def quyet_dinh_loi():
    d = van_ban((210, 297), (20, 20, 30, 20))
    bang(d, [("UBND TỈNH MẪU", dict(co=13, dam=True)), ("SỞ THÍ DỤ", dict(co=13, dam=True)), ("Số: 12/QĐ-STD", dict(co=13))],    # L08
         [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=13, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(dam=True)),
          ("Hà Nội, ngày 15 tháng 04 năm 2026", dict(ng=True))])                                                         # L11
    k = dict(thut=12.7, sau=6)
    doan(d, "QUYẾT ĐỊNH", G, dam=True)
    doan(d, "Về việc thành lập Tổ thử nghiệm", G, dam=True)
    doan(d, "GIÁM ĐỐC SỞ THÍ DỤ", G, dam=True)
    doan(d, "Căn cứ Quy chế làm việc của Sở Thí dụ;", **k)                                                                # L17
    doan(d, "Theo đề nghị của Trưởng phòng Tổng hợp;", ng=True, **k)
    doan(d, "QUYẾT ĐỊNH:", G, dam=True)
    doan(d, "Điều 1. Thành lập Tổ thử nghiệm phần mềm gồm 05 người.", **k)
    doan(d, "Điều 2. Quyết định này có hiệu lực từ ngày ký.", **k)
    doan(d, "Điều 4. Trưởng phòng Tổng hợp chịu trách nhiệm thi hành Quyết định này./.", **k)
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Như trên;", dict(can=T, co=11)),                  # L22
             ("- Lưu: VT, TH.", dict(can=T, co=11))],
         [("KT. GIÁM ĐỐC", dict(dam=True)), ("PHÓ GIÁM ĐỐC", dict(dam=True)), ("", {}), ("Trần Thị Ví Dụ", dict(dam=True))])
    so_trang(d.sections[0].header)
    d.sections[0].different_first_page_header_footer = True
    return d


def cong_van_dung():
    """L24: đúng quy định nhưng khác giá trị mặc định của khung. Không được báo sai."""
    d = van_ban((210, 297), (25, 25, 35, 15))
    t = bang(d, [("UBND TỈNH MẪU", dict(co=12)), ("SỞ THÍ DỤ", dict(co=12, dam=True)), ("Số: 05/STD-TH", dict(co=13)),
             ("V/v mời dự buổi giới thiệu phần mềm", dict(co=12, truoc=6))],
         [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=12, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(co=13, dam=True)),
          ("Hà Nội, ngày 05 tháng 01 năm 2026", dict(co=13, ng=True))])
    ke(t.rows[0].cells[0], 1, 63)
    ke(t.rows[0].cells[1], 1, 57)
    doan(d, "Kính gửi: Trường Trung học Thí dụ", T, 13, truoc=14, sau=8)
    k = dict(co=13, thut=10, sau=6, gian=1.5)
    doan(d, "Sở Thí dụ trân trọng mời Quý trường dự buổi giới thiệu phần mềm.", **k)
    doan(d, "Thời gian: 08 giờ 00, ngày 20 tháng 01 năm 2026./.", **{**k, "sau": 10})
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Như trên;", dict(can=T, co=11)),
             ("- Lưu: VT, TH.", dict(can=T, co=11))],
         [("GIÁM ĐỐC", dict(co=13, dam=True)), ("", {}), ("", {}), ("", {}), ("", {}), ("Nguyễn Văn Mẫu", dict(co=13, dam=True))])
    return d


def dang_loi():
    d = van_ban((210, 297), (20, 20, 30, 20))
    k = dict(gian=18)
    bang(d, [("ĐẢNG BỘ TỈNH MẪU", k), ("CHI BỘ THÍ DỤ", dict(dam=True, **k)), ("*", k), ("Số 05-BC/CB", k)],
         [("ĐẢNG CỘNG SẢN VIỆT NAM", dict(co=15, dam=True, **k)), ("Hà Nội, ngày 05 tháng 01 năm 2026", dict(ng=True, **k))])
    doan(d, "BÁO CÁO", G, 16, True, **k)
    doan(d, "Kết quả thử nghiệm phần mềm", G, 14, True, **k)
    doan(d, "-----", G, **k)
    doan(d, "Chi bộ báo cáo kết quả như sau:", thut=10, sau=6, **k)
    doan(d, "1. Kết quả", dam=True, thut=10, sau=6, **k)
    doan(d, "Đã thử trên 05 máy, không có lỗi nặng./.", thut=10, sau=6, gian=1.0)
    bang(d, [("Nơi nhận:", dict(can=T, **k)), ("- Đảng ủy cấp trên;", dict(can=T, co=12)), ("- Lưu Chi bộ.", dict(can=T, co=12))],
         [("T/M CHI BỘ", dict(dam=True, **k)), ("BÍ THƯ", k), ("", {}), ("Nguyễn Văn Mẫu", dict(dam=True, **k))])
    return d


def dau_cach():
    """L23: hai cột căn bằng dấu cách. Tool không đoán, chỉ báo."""
    d = van_ban((210, 297), (20, 20, 30, 20))
    k = dict(can=T, co=13)
    doan(d, "SỞ THÍ DỤ          CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", **k)
    doan(d, "Số: 05/STD-TH          Hà Nội, ngày 05 tháng 01 năm 2026", **k)
    doan(d, "Kính gửi: Trường Trung học Thí dụ", T)
    doan(d, "Sở Thí dụ mời Quý trường dự họp./.", thut=12.7, sau=6)
    doan(d, "Nơi nhận:                                   GIÁM ĐỐC", T)
    doan(d, "- Như trên;", T)
    doan(d, "                                            Nguyễn Văn Mẫu", T)
    return d


def chi(d, p, chu):
    """Ghi chú bên lề, chỉ người thử bấm công cụ nào ở chỗ đó."""
    d.add_comment(p.runs, text=chu, author="Hướng dẫn thử", initials="HD")


def cong_cu():
    """Mỗi chỗ sai ứng với một công cụ trong Hộp công cụ, trừ nhóm Hoàn tất."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.shared import RGBColor
    from PIL import Image, ImageDraw
    d = van_ban((210, 297), (20, 20, 30, 20))
    v = dict(thut=10, sau=6)
    bang(d, [("UBND TỈNH MẪU", dict(co=13)), ("SỞ THÍ DỤ", dict(co=13, dam=True)), ("Số: 15/QĐ-STD", dict(co=13))],
         [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=13, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(dam=True)),
          ("Hà Nội, ngày 15 tháng 01 năm 2026", dict(ng=True))])
    doan(d, "")
    p = doan(d, "QUYẾT ĐỊNH", G, dam=True)
    chi(d, p, "Trang, Đánh số trang đúng quy định: số trang đang ở cuối trang, phải chuyển lên giữa đầu trang.")
    doan(d, "Về việc quản lý thiết bị văn phòng", G, dam=True, sau=6)

    p = doan(d, "Điều 1. Tên gọi và cách viết", dam=True, **v)
    chi(d, p, "Trang, Chèn mục lục: bấm Nhận diện trước, đặt con trỏ ở đây rồi chạy.")
    chi(d, doan(d, "phòng hành chính tổng hợp", **v), "Chữ, VIẾT HOA TOÀN BỘ: bôi đen dòng này.")
    chi(d, doan(d, "CÁC ĐƠN VỊ NỘP BÁO CÁO ĐÚNG HẠN", **v), "Chữ, viết thường toàn bộ: bôi đen dòng này.")
    chi(d, doan(d, "các phòng nộp báo cáo. văn phòng tổng hợp. giám đốc xem xét.", **v), "Chữ, Viết hoa đầu câu: bôi đen dòng này.")
    chi(d, doan(d, "NGUYỄN VĂN MẪU", **v), "Chữ, Viết Hoa Đầu Mỗi Chữ: bôi đen dòng này.")
    chi(d, doan(d, 'Thiết bị "dùng chung" và thiết bị "cấp riêng" được ghi vào hai sổ khác nhau, trừ màn hình 24" đã cũ.', **v),
        "Chữ, Ngoặc kép thẳng thành cong: hai cặp ngoặc đổi, dấu inch ở 24\" giữ nguyên.")
    chi(d, doan(d, "Việc mua sắm theo khoản 2 Điều 5 của Quy chế này phải xong trước ngày 30 tháng 6 năm 2026, tổng số tiền không quá "
                "500 triệu đồng, mỗi lần mua không quá 50 triệu đồng.", **v),
        "Chữ, Giữ số không rớt xuống dòng: \"khoản 2\", \"ngày 30\", \"500 triệu\" dính liền nhau. Bấm Ctrl+Shift+8 để thấy dấu cách cứng.")
    p = doan(d, "Kinh phí mua sắm là ", **v)
    r = p.add_run("1.250.000 đồng")
    r.font.name, r.font.size = "Times New Roman", Pt(14)
    p.add_run(".").font.size = Pt(14)
    d.add_comment(r, text="Chữ, Đọc số ra chữ: chỉ bôi đen 1.250.000 đồng.", author="Hướng dẫn thử", initials="HD")

    doan(d, "Điều 2. Nội dung chép từ nơi khác", dam=True, **v)
    p = doan(d, "Đoạn này dán từ một trang web nên có chữ xanh, nền vàng và ", **v)
    p.runs[0].font.color.rgb = RGBColor(0x1F, 0x4E, 0xC8)
    p.runs[0]._r.rPr.append(parse_xml(f'<w:shd xmlns:w="{W}" w:val="clear" w:color="auto" w:fill="FFF2A8"/>'))
    lk = d.part.relate_to("https://example.com/", RT.HYPERLINK, is_external=True)
    p._p.append(parse_xml(f'<w:hyperlink xmlns:w="{W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{lk}">'
                          '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
                          '<w:color w:val="0563C1"/><w:sz w:val="28"/><w:u w:val="single"/></w:rPr><w:t>một liên kết</w:t></w:r></w:hyperlink>'))
    chi(d, p, "File cũ, Bỏ màu và liên kết dán từ web.")
    for i, chu in enumerate(("Đoạn này chép từ file PDF nên mỗi dòng", "bị ngắt thành một đoạn riêng, phải ghép", "lại thì chữ mới chạy đều hai bên lề.")):
        p = doan(d, chu, T, sau=0 if i < 2 else 6)
        if i == 0:
            chi(d, p, "File cũ, Nối dòng bị ngắt: bôi đen cả ba dòng.")
    p = doan(d, ma_cu("Đoạn này gõ bằng phông cũ nên mở ra bị vỡ chữ.", "tcvn"), phong=".VnTime", **v)
    p.runs[0]._r.rPr.rFonts.set(qn("w:hAnsi"), ".VnTime")
    chi(d, p, "File cũ, Chuyển phông cũ sang Unicode.")
    for i, chu in enumerate(("Kiểm kê thiết bị đang dùng.", "Lập danh sách thiết bị hỏng.")):
        p = doan(d, chu, sau=6)
        p.style = "List Number"
        if i == 0:
            chi(d, p, "File cũ, Đổi số tự động thành chữ: số 1. và 2. thành số gõ tay.")
    p = doan(d, "     Các phòng  gửi danh sách  về Văn phòng   Sở để tổng hợp.", sau=6)
    chi(d, p, "File cũ, Dọn khoảng trắng: bấm Nhận diện trước.")

    doan(d, "Điều 3. Bảng và hình", dam=True, **v)
    cot = ("STT", "Tên thiết bị", "Phòng sử dụng", "Số lượng", "Thành tiền")
    ten = ("Máy in", "Máy quét", "Tủ hồ sơ", "Bàn làm việc", "Ghế xoay", "Điện thoại bàn")
    noi = ("Văn phòng Sở", "Phòng Kế hoạch", "Phòng Tổ chức")
    t = d.add_table(1, 5)
    t.style = "Table Grid"
    t.autofit = False
    hang = [cot] + [(str(i + 1), ten[i % 6], noi[i % 3], str(i % 4 + 1), f"{(i % 4 + 1) * 1250:,}.000".replace(",", ".")) for i in range(34)]
    for i, h in enumerate(hang):
        for o, chu, rong in zip((t.rows[0] if i == 0 else t.add_row()).cells, h, (20, 55, 55, 35, 45)):
            o.width = Mm(rong)
            doan(o, chu, T, co=13, thut=5 if i else 0, moi=False)
    chi(d, t.rows[0].cells[1].paragraphs[0], "Bảng, ảnh: bấm vào bảng rồi chạy lần lượt Bảng vừa khổ giấy, Lặp dòng tiêu đề khi sang trang, Căn chỉnh chữ trong bảng. "
        "Sau đó bôi đen cả bảng và thử Trang, Quay ngang phần đang chọn.")
    doan(d, "")
    h = Image.new("RGB", (1200, 420), (222, 233, 248))
    v2 = ImageDraw.Draw(h)
    for i, cao in enumerate((120, 210, 160, 300, 250, 340)):
        v2.rectangle((90 + i * 180, 390 - cao, 200 + i * 180, 390), fill=(29, 75, 143))
    f = io.BytesIO()
    h.save(f, "PNG")
    f.seek(0)
    p = doan(d, "", T, thut=10, gian=18)
    p.runs[0].add_picture(f, width=Mm(230))
    p = doan(d, "Hình trên rộng quá lề và bị che mất phần trên.", **v)
    chi(d, p, "Bảng, ảnh, Ảnh vừa lề, căn giữa.")

    doan(d, "Điều 4. Hiệu lực", dam=True, **v)
    chi(d, doan(d, "Quyết định này có hiệu lực kể từ ngày ký./.", **v),
        "Trang, Giữ khối chữ ký liền một trang: bấm Nhận diện trước. Đoạn này và khối ký bên dưới sẽ luôn đi cùng nhau.")
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Như Điều 4;", dict(can=T, co=11)), ("- Lưu: VT.", dict(can=T, co=11))],
         [("GIÁM ĐỐC", dict(dam=True))] + [("", {})] * 4 + [("Nguyễn Văn Mẫu", dict(dam=True))])
    p = doan(d, "")
    chi(d, p, "Trang, Xóa trang trắng ở cuối: sau khối ký còn một trang trắng.")
    p.add_run().add_break(WD_BREAK.PAGE)
    for _ in range(3):
        doan(d, "")
    p = d.sections[0].footer.paragraphs[0]
    p.alignment = CAN.RIGHT
    p.add_run("Trang ")
    p._p.append(parse_xml(f'<w:fldSimple xmlns:w="{W}" w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
    return d


def truoc_khi_gui():
    """Nhóm Hoàn tất: sửa đổi đang theo dõi, ghi chú, chữ ẩn, chỗ tô sáng."""
    d = van_ban((210, 297), (20, 20, 30, 20))
    v = dict(thut=10, sau=6)
    doan(d, "THÔNG BÁO", G, dam=True, sau=6)
    p = doan(d, "Sở Thí dụ mời các phòng dự họp vào ", **v)
    sz = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/></w:rPr>'
    ai = 'w:author="Người sửa thử" w:date="2026-01-15T08:00:00Z"'
    for x in (f'<w:del xmlns:w="{W}" w:id="901" {ai}><w:r>{sz}<w:delText>chiều thứ Hai</w:delText></w:r></w:del>',
              f'<w:ins xmlns:w="{W}" w:id="902" {ai}><w:r>{sz}<w:t>sáng thứ Ba</w:t></w:r></w:ins>',
              f'<w:r xmlns:w="{W}">{sz}<w:t>.</w:t></w:r>'):
        p._p.append(parse_xml(x))
    chi(d, p, "Hoàn tất, Kiểm trước khi gửi rồi Chấp nhận sửa đổi, xóa ghi chú. Kết quả đúng: mời họp vào sáng thứ Ba, ghi chú này biến mất.")
    doan(d, "Địa điểm: phòng họp tầng 2, chờ xác nhận lại.", **v).runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW
    doan(d, "Dòng này là chữ ẩn, bấm Ctrl+Shift+8 mới thấy.", **v).runs[0].font.hidden = True
    chi(d, doan(d, "Đề nghị các phòng dự họp đúng giờ./.", **v), "Hoàn tất, Xuất PDF: file PDF nằm cạnh file Word. Bấm lần nữa thì ra file có số (2).")
    return d


def tua_lua():
    """Dồn mọi loại lỗi vào một công văn, để thử add-in ở mức nặng nhất."""
    from docx.shared import RGBColor
    from PIL import Image
    d = van_ban((215.9, 279.4), (10, 35, 15, 30))                                            # khổ Letter, lề sai cả bốn phía
    ten = lambda chu, **k: doan(d, chu, T, **k)
    # Khối đầu: không có bảng, căn bằng tab lẫn dấu cách, mỗi dòng một phông
    ten("   UBND TỈNH MẪU\t\t   CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM", co=12, phong="Arial")
    ten("      SỞ THÍ DỤ\t\t\t        ĐỘC LẬP – TỰ DO – HẠNH PHÚC", co=15, dam=True)
    ten("   -------------\t\t\t        -----------------------", co=12)
    ten("Số:  7 / CV-STD\t\t\t     hà nội ngày 6 tháng 1 năm 2026", co=11, phong="Calibri")
    ten("V/v tăng cường quản lý hồ sơ , tài liệu", co=14, dam=True)
    for _ in range(3):
        doan(d, "")
    ten("KÍNH GỬI:  Các phòng , đơn vị thuộc sở", co=16, dam=True, ng=True)
    doan(d, "")
    # Lời văn: chính tả, dấu câu, khoảng trắng, giãn dòng, phông và màu lẫn lộn
    ten("       Thời gian qua ,công tác quản lý hồ sơ của các nghành còn chậm chễ,một số đơn vị xử dụng biễu mẫu củ .", co=12, phong="Arial", gian=1.0)
    ten("\tCăn cứ khoản 2 điều 5 của Quy chế , Sở đề nghị  các đơn vị  thực hiện nghiêm túc các nội dung sau đây :", co=14, gian=2.0)
    p = doan(d, "Đoạn này dán từ trang web nên có màu xanh và nền vàng.", CAN.RIGHT, 11, phong="Verdana", sau=20)
    p.runs[0].font.color.rgb = RGBColor(0x1F, 0x4E, 0xC8)
    p.runs[0]._r.rPr.append(parse_xml(f'<w:shd xmlns:w="{W}" w:val="clear" w:color="auto" w:fill="FFF2A8"/>'))
    ten("1.Rà soát hồ sơ", co=13, ng=True, truoc=18)
    ten("a) Kiểm tra toàn bộ hồ sơ đang lưu giữ;", co=13)
    ten("b) Bổ xung tài liệu còn thiếu;", co=14, thut=25)
    ten("d) Sắp sếp hồ sơ theo từng năm;", co=12)
    ten("e) Lập danh mục và và gửi về Văn phòng Sở.", co=14, gian=1.7)
    ten("3. Báo cáo kết quả", co=14, dam=True)
    for i, chu in enumerate(("Đoạn này chép từ file PDF nên mỗi dòng", "bị ngắt thành một đoạn riêng, phải ghép", "lại thì chữ mới chạy đều hai bên lề.")):
        ten(chu, co=13)
    for phong, bang_ma, chu in ((".VnTime", "tcvn", "Đoạn này gõ bằng phông TCVN3 nên mở ra bị vỡ chữ."),
                                ("VNI-Times", "vni", "Đoạn này gõ bằng phông VNI, mã chữ khác hẳn.")):
        p = ten(ma_cu(chu, bang_ma), phong=phong)
        p.runs[0]._r.rPr.rFonts.set(qn("w:hAnsi"), phong)
    for chu in ("Cử một người làm đầu mối.", "Nộp báo cáo đúng hẹn.", "Lưu hồ sơ tại đơn vị."):
        p = ten(chu, co=12)
        p.style = "List Number"
    ten("Các đơn vị gửi báo cáo về Văn phòng Sở trứơc ngày 25/1/2026, kinh phí không quá 1.250.000 đồng.", co=14)
    # Bảng tràn lề, sang trang không lặp tiêu đề
    t = d.add_table(1, 5)
    t.style = "Table Grid"
    t.autofit = False
    for i in range(32):
        hang = ("STT", "Tên đơn vị", "Người phụ trách", "Số hồ sơ", "Ghi chú") if i == 0 else (str(i), f"Phòng thí dụ số {i}", "Nguyễn Văn Mẫu", str(i * 37), "")
        for o, chu, rong in zip((t.rows[0] if i == 0 else t.add_row()).cells, hang, (20, 60, 60, 40, 50)):
            o.width = Mm(rong)
            doan(o, chu, CAN.RIGHT if i % 2 else G, 11 + i % 4, thut=8, phong=("Arial", "Times New Roman")[i % 2], moi=False)
    f = io.BytesIO()
    Image.new("RGB", (1200, 300), (29, 75, 143)).save(f, "PNG")
    f.seek(0)
    ten("", gian=18).runs[0].add_picture(f, width=Mm(240))                                    # ảnh quá lề, bị cắt vì giãn dòng cố định
    # Sửa đổi đang theo dõi, ghi chú, chữ ẩn, chỗ tô sáng
    p = ten("Các đơn vị dự họp vào ", co=14)
    rpr = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/></w:rPr>'
    ai = 'w:author="Người sửa thử" w:date="2026-01-05T08:00:00Z"'
    for x in (f'<w:del xmlns:w="{W}" w:id="901" {ai}><w:r>{rpr}<w:delText>chiều thứ Hai</w:delText></w:r></w:del>',
              f'<w:ins xmlns:w="{W}" w:id="902" {ai}><w:r>{rpr}<w:t>sáng thứ Ba</w:t></w:r></w:ins>', f'<w:r xmlns:w="{W}">{rpr}<w:t>.</w:t></w:r>'):
        p._p.append(parse_xml(x))
    chi(d, p, "Chỗ này còn chờ sếp duyệt, đừng gửi đi.")
    ten("Địa điểm: phòng họp tầng 2, chờ xác nhận lại.", co=14).runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW
    ten("Dòng này là chữ ẩn, bấm Ctrl+Shift+8 mới thấy.", co=14).runs[0].font.hidden = True
    ten("Trong quá trình thực hiện nếu có vướng mắc đề nghị phản ánh về Văn phòng Sở để được hướng dẩn", co=14, gian=1.0)
    for _ in range(2):
        doan(d, "")
    # Khối ký: gõ bằng tab
    ten("Nơi nhận :\t\t\t\t\t\tTL GIÁM ĐỐC", co=14, dam=True)
    ten("- Như trên\t\t\t\t\t      CHÁNH VĂN PHÒNG", co=13)
    ten("- Lưu VT", co=13)
    for _ in range(4):
        doan(d, "")
    ten("\t\t\t\t\t\t\tThS. NGUYỄN VĂN MẪU", co=14, dam=True)
    doan(d, "").add_run().add_break(WD_BREAK.PAGE)                                            # trang trắng ở cuối
    for _ in range(3):
        doan(d, "")
    so_trang(d.sections[0].footer)
    return d


VAN_BAN = {"cong-van-loi": cong_van_loi, "quyet-dinh-loi": quyet_dinh_loi, "cong-van-dung-L24": cong_van_dung, "bao-cao-dang-loi": dang_loi,
           "dau-cach-L23": dau_cach, "duong-ke-loi": duong_ke_loi, "ke-go-tay": ke_go_tay, "chinh-ta-loi": chinh_ta, "phong-cu": phong_cu,
           "hop-cong-cu": cong_cu, "truoc-khi-gui": truoc_khi_gui, "tua-lua": tua_lua}

if __name__ == "__main__":
    for ten, ham in VAN_BAN.items():
        if sys.argv[1:] and ten not in sys.argv[1:]:
            continue
        d = ham()
        d.core_properties.author, d.core_properties.comments = "", ""
        d.save(Path(__file__).parent / f"{ten}.docx")
    print("Đã tạo", len(sys.argv[1:] or VAN_BAN), "văn bản giả")
