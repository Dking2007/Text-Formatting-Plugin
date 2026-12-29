"""Sinh văn bản giả để thử add-in: python thu-nghiem/tao.py (cần python-docx).

Tên cơ quan, người và số liệu đều bịa. Mã L.. là ca trong NGHIEN-CUU-VIDEO.md.
"""
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as CAN, WD_LINE_SPACING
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


def doan(noi, chu, can=D, co=14, dam=False, ng=False, phong="Times New Roman", thut=0, sau=0, gian=1.0, moi=True):
    p = noi.add_paragraph() if moi else noi.paragraphs[0]
    f = p.paragraph_format
    f.alignment, f.first_line_indent, f.space_before, f.space_after = can, Mm(thut), Pt(0), Pt(sau)
    if gian > 5:
        f.line_spacing_rule, f.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(gian)
    else:
        f.line_spacing = gian
    r = p.add_run(chu)
    r.font.name, r.font.size, r.bold, r.italic = phong, Pt(co), dam, ng
    r._r.rPr.rFonts.set(qn("w:cs"), phong)
    return p


def bang(d, trai, phai):
    """Hai cột, mỗi dòng là (chữ, tùy chọn của doan)."""
    t = d.add_table(1, 2)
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
    net(trai.paragraphs[1], 40, 17, 140)            # L07: dài gấp đôi tên cơ quan
    ke(phai, 1, 80)                                 # tiêu ngữ: kẻ ngắn hơn dòng chữ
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
          ("Hà Nội ngày 5 tháng 1 năm 2026", {})])                                                                      # L10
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
             ("V/v mời dự buổi giới thiệu phần mềm", dict(co=12))],
         [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=12, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(co=13, dam=True)),
          ("Hà Nội, ngày 05 tháng 01 năm 2026", dict(co=13, ng=True))])
    ke(t.rows[0].cells[0], 1, 94)
    ke(t.rows[0].cells[1], 1, 26)
    doan(d, "Kính gửi: Trường Trung học Thí dụ", T, 13)
    k = dict(co=13, thut=10, sau=6, gian=1.5)
    doan(d, "Sở Thí dụ trân trọng mời Quý trường dự buổi giới thiệu phần mềm.", **k)
    doan(d, "Thời gian: 08 giờ 00, ngày 20 tháng 01 năm 2026./.", **k)
    bang(d, [("Nơi nhận:", dict(can=T, co=12, dam=True, ng=True)), ("- Như trên;", dict(can=T, co=11)),
             ("- Lưu: VT, TH.", dict(can=T, co=11))],
         [("GIÁM ĐỐC", dict(co=13, dam=True)), ("", {}), ("Nguyễn Văn Mẫu", dict(co=13, dam=True))])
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


VAN_BAN = {"cong-van-loi": cong_van_loi, "quyet-dinh-loi": quyet_dinh_loi, "cong-van-dung-L24": cong_van_dung, "bao-cao-dang-loi": dang_loi,
           "dau-cach-L23": dau_cach, "duong-ke-loi": duong_ke_loi, "ke-go-tay": ke_go_tay, "chinh-ta-loi": chinh_ta, "phong-cu": phong_cu}

if __name__ == "__main__":
    for ten, ham in VAN_BAN.items():
        d = ham()
        d.core_properties.author, d.core_properties.comments = "", ""
        d.save(Path(__file__).parent / f"{ten}.docx")
    print("Đã tạo", len(VAN_BAN), "văn bản giả")
