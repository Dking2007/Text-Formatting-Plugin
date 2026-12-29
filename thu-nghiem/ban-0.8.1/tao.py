"""Sinh hai file để thử bản 0.8.1. Mọi tên, số đều là giả. Chạy: python thu-nghiem/ban-0.8.1/tao.py"""
import io
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as A, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

NOI = Path(__file__).resolve().parent
sys.path.insert(0, str(NOI.parents[1] / "src"))
from phong_cu import ma_cu  # noqa: E402


def moi(trai=30, phai=20, tren=20):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(trai), Mm(phai), Mm(tren), Mm(20)
    return d


def viet(p, chu, co=14, phong="Times New Roman", dam=False, nghieng=False, mau=None, nen=None):
    r = p.add_run(chu)
    r.font.size, r.font.bold, r.font.italic, r.font.name = Pt(co), dam, nghieng, phong
    for a in ("w:hAnsi", "w:cs", "w:eastAsia"):
        r._r.rPr.rFonts.set(qn(a), phong)
    if mau:
        r.font.color.rgb = RGBColor(*mau)
    if nen:
        r.font.highlight_color = nen
    return r


def doan(d, chu="", can=A.LEFT, thut=0, sau=0, **k):
    p = d.add_paragraph()
    f = p.paragraph_format
    p.alignment, f.space_before, f.space_after, f.first_line_indent, f.line_spacing = can, Pt(0), Pt(sau), Mm(thut), 1.0
    if chu:
        viet(p, chu, **k)
    return p


def dau(d, trai, phai):
    t = d.add_table(1, 2)
    for o, ds in zip(t.rows[0].cells, (trai, phai)):
        for i, (chu, k) in enumerate(ds):
            p = o.paragraphs[0] if i == 0 else o.add_paragraph()
            p.alignment = A.CENTER
            p.paragraph_format.space_after = Pt(0)
            viet(p, chu, **k)


def anh():
    a = Image.new("RGB", (1500, 420), (232, 238, 246))
    v = ImageDraw.Draw(a)
    try:
        f = ImageFont.truetype("arial.ttf", 60)
    except OSError:
        f = ImageFont.load_default()
    v.rectangle((4, 4, 1495, 415), outline=(90, 110, 140), width=6)
    v.text((750, 210), "ẢNH THỬ: rộng quá lề, tool phải thu lại", fill=(40, 60, 90), font=f, anchor="mm")
    b = io.BytesIO()
    a.save(b, "PNG")
    b.seek(0)
    return b


def nhieu_loi():
    d = moi(20, 10, 15)
    dau(d, [("UBND TỈNH MẪU", dict(co=12)), ("SỞ THÍ DỤ", dict(co=14, dam=True)), ("Số: 8 /CV-STD", dict(co=12)),
            ("V/v chuẩn bị hội nghị tổng kết công tác lưu trữ", dict(co=14, dam=True))],
        [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=12, dam=True)), ("ĐỘC LẬP - TỰ DO - HẠNH PHÚC", dict(co=13, dam=True)),
         ("hà nội ngày 5 tháng 2 năm 2026", dict(co=13))])
    doan(d)
    doan(d, "KÍNH GỬI: Các phòng, đơn vị thuộc Sở", dam=True)
    doan(d)
    doan(d, "Thực hiện kế hoạch công tác năm 2026 , Sở Thí dụ tổ chức hội nghị tổng kết công tác lưu trữ. "
            "Để hội nghị đạt kết quả, đề nghị các đơn vị chuẩn bị những nội dung sau:", phong="Arial", co=12)
    doan(d, "1. Chuẩn bị báo cáo", nghieng=True)
    doan(d, "a) Tổng hợp số liệu hồ sơ đã nộp lưu;", co=13)
    doan(d, "b) Nêu rõ khó khăn , vướng mắc;", co=13)
    doan(d, "d) Bổ xung kiến nghị, đề xuất;", co=13)
    doan(d, "g) Gửi báo cáo về Văn phòng Sở trước ngày 20/02/2026.", co=13)
    doan(d, "3. Phân công thực hiện", dam=True)
    # chữ vỡ: file đã bị ai đó đổi phông sang Arial nên tên phông không còn cho biết bảng mã
    for kieu, chu in (("tcvn", "Phòng Hành chính chuẩn bị hội trường, âm thanh và tài liệu phát cho đại biểu."),
                      ("vni", "Phòng Tổ chức lập danh sách đại biểu và sắp xếp chỗ ngồi theo từng đơn vị."),
                      ("vps", "Phòng Tài chính bảo đảm kinh phí theo đúng quy định hiện hành của cơ quan."),
                      ("viscii", "Phòng Lưu trữ trưng bày tài liệu tiêu biểu tại sảnh chính của hội trường."),
                      ("tohop", "Đoạn này chép từ điện thoại nên dấu tách rời khỏi chữ, nhìn thì đúng mà tìm không ra.")):
        doan(d, ma_cu(chu, kieu), phong="Arial", co=12)
    doan(d, "Đoạn này dán từ trang web nên chữ có màu và khác phông.", phong="Calibri", co=11, mau=(0, 90, 200))
    p = doan(d)
    p.paragraph_format.line_spacing_rule, p.paragraph_format.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(18)
    r = p.add_run()
    r.font.size = Pt(11)
    r.add_picture(anh(), width=Mm(230))
    doan(d)
    q = doan(d)
    d.add_comment(q.add_run(), text="Ghi chú gắn vào dòng trống: tool phải giữ lại.", author="Người thử", initials="NT")
    doan(d)
    p = doan(d, "Hội nghị dự kiến tổ chức vào sáng ngày 27/02/2026 tại ")
    viet(p, "hội trường tầng 3 (chờ xác nhận)", nen=WD_COLOR_INDEX.YELLOW)
    viet(p, ".")
    doan(d, "Đề nghị các đơn vị nghiêm túc xử dụng đúng biểu mẫu và thực hiện đúng thời hạn.", co=13)
    doan(d)
    t = d.add_table(1, 2)
    for o, ds in zip(t.rows[0].cells, ([("Nơi nhận :", {}), ("- Như trên", {}), ("- Lưu VT, VP", {})],
                                       [("KT GIÁM ĐỐC", dict(dam=True)), ("PHÓ GIÁM ĐỐC", {}), ("", {}), ("", {}), ("PGS.TS. TRẦN THỊ VÍ DỤ", dict(dam=True))])):
        for i, (chu, k) in enumerate(ds):
            p = o.paragraphs[0] if i == 0 else o.add_paragraph()
            p.alignment = A.LEFT if ds[0][0].startswith("Nơi") else A.CENTER
            p.paragraph_format.space_after = Pt(0)
            viet(p, chu, **k)
    for _ in range(3):
        doan(d)
    d.save(NOI / "1-cong-van-nhieu-loi.docx")


def cong_van_den():
    d = moi()
    dau(d, [("UBND TỈNH MẪU", dict(co=13)), ("SỞ VÍ DỤ", dict(co=13, dam=True)), ("Số: 125/SVD-VP", dict(co=13)),
            ("V/v phối hợp kiểm kê tài liệu lưu trữ", dict(co=13))],
        [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", dict(co=13, dam=True)), ("Độc lập - Tự do - Hạnh phúc", dict(co=14, dam=True)),
         ("Hà Nội, ngày 10 tháng 02 năm 2026", dict(co=14, nghieng=True))])
    doan(d)
    doan(d, "Kính gửi: Sở Thí dụ", can=A.CENTER, sau=12)
    for x in ("Sở Ví dụ đề nghị quý Sở phối hợp kiểm kê tài liệu lưu trữ trong quý I năm 2026.",
              "Kết quả kiểm kê đề nghị gửi về Sở Ví dụ trước ngày 25 tháng 3 năm 2026./."):
        doan(d, x, can=A.JUSTIFY, thut=12.7, sau=6)
    t = d.add_table(1, 2)
    for o, ds in zip(t.rows[0].cells, ([("Nơi nhận:", dict(co=12, dam=True, nghieng=True)), ("- Như trên;", dict(co=11)), ("- Lưu: VT, VP.", dict(co=11))],
                                       [("GIÁM ĐỐC", dict(dam=True)), ("", {}), ("", {}), ("", {}), ("Lê Văn Mẫu", dict(dam=True))])):
        for i, (chu, k) in enumerate(ds):
            p = o.paragraphs[0] if i == 0 else o.add_paragraph()
            p.alignment = A.LEFT if ds[0][0].startswith("Nơi") else A.CENTER
            p.paragraph_format.space_after = Pt(0)
            viet(p, chu, **k)
    d.save(NOI / "2-cong-van-den.docx")


nhieu_loi()
cong_van_den()
print("Đã tạo 2 file trong", NOI.name)
