"""Sinh bộ file thử Bộ chuẩn. Mọi tên, số đều là giả. Chạy: python thu-nghiem/bo_chuan.py"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

NOI = Path(__file__).resolve().parent / "bo-chuan"


def viet(p, chu, co, dam=False, nghieng=False, phong="Times New Roman"):
    r = p.add_run(chu)
    r.font.size, r.font.bold, r.font.italic, r.font.name = Pt(co), dam, nghieng, phong
    for a in ("w:hAnsi", "w:cs", "w:eastAsia"):
        r._r.rPr.rFonts.set(qn(a), phong)


def o_bang(d, trai, phai):
    t = d.add_table(1, 2)
    for o, ds in zip(t.rows[0].cells, (trai, phai)):
        for i, (chu, can, k) in enumerate(ds):
            p = o.paragraphs[0] if i == 0 else o.add_paragraph()
            p.alignment, p.paragraph_format.space_after = can, Pt(0)
            viet(p, chu, **k)


def cong_van(ten, so, trich, gui, than, co=13, thut=10, dong=1.25, truoc=3, sau=6, le=33, tren=20, phong="Times New Roman"):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(le), Mm(15), Mm(tren), Mm(20)
    g = A.CENTER
    o_bang(d, [("UBND TỈNH MẪU", g, dict(co=12)), ("SỞ THÍ DỤ", g, dict(co=12, dam=True)), (f"Số: {so}/STD-VP", g, dict(co=13)), (f"V/v {trich}", g, dict(co=12))],
           [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", g, dict(co=12, dam=True)), ("Độc lập - Tự do - Hạnh phúc", g, dict(co=13, dam=True)),
            ("Hà Nội, ngày 12 tháng 01 năm 2026", g, dict(co=13, nghieng=True))])
    d.add_paragraph()
    p = d.add_paragraph()
    p.alignment, p.paragraph_format.space_after = g, Pt(12)
    viet(p, f"Kính gửi: {gui}", co)
    for x in than:
        p = d.add_paragraph()
        f = p.paragraph_format
        p.alignment, f.first_line_indent, f.line_spacing, f.space_before, f.space_after = A.JUSTIFY, Mm(thut), dong, Pt(truoc), Pt(sau)
        viet(p, x, co, phong=phong)
    l = A.LEFT
    o_bang(d, [("Nơi nhận:", l, dict(co=12, dam=True, nghieng=True)), ("- Như trên;", l, dict(co=11)), ("- Phòng Tổng hợp;", l, dict(co=11)), ("- Lưu: VT, VP.", l, dict(co=11))],
           [("GIÁM ĐỐC", g, dict(co=13, dam=True)), ("", g, dict(co=13)), ("", g, dict(co=13)), ("", g, dict(co=13)), ("Nguyễn Văn Mẫu", g, dict(co=13, dam=True))])
    d.save(NOI / ten)


NOI.mkdir(exist_ok=True)
CAU = ["Thực hiện kế hoạch công tác năm 2026, Sở Thí dụ đề nghị các đơn vị phối hợp triển khai những nội dung dưới đây.",
       "Các đơn vị rà soát hồ sơ hiện có, lập danh mục và bổ sung tài liệu còn thiếu theo hướng dẫn đã ban hành.",
       "Kết quả thực hiện gửi về Văn phòng Sở để tổng hợp, báo cáo lãnh đạo Sở theo quy định.",
       "Trong quá trình thực hiện nếu có vướng mắc, đề nghị phản ánh kịp thời về Văn phòng Sở để được hướng dẫn./."]
cong_van("chuan-1.docx", 11, "rà soát hồ sơ lưu trữ", "Các phòng, đơn vị thuộc Sở", CAU)
cong_van("chuan-2.docx", 12, "phối hợp kiểm kê tài liệu", "Các phòng, đơn vị thuộc Sở", [CAU[0], CAU[2], CAU[1], CAU[3]], tren=28)
cong_van("chuan-3.docx", 13, "báo cáo công tác văn thư", "Các phòng, đơn vị thuộc Sở", CAU, tren=28)
cong_van("chuan-4.docx", 14, "tập huấn nghiệp vụ lưu trữ", "Các phòng, đơn vị thuộc Sở", CAU, tren=28, le=30)
cong_van("5-can-xu-ly.docx", 20, "chuẩn bị hội nghị tổng kết", "Các phòng, đơn vị thuộc Sở", CAU, co=14, thut=12.7, dong=1.0, truoc=0, sau=6, le=30, phong="Arial")
print("Đã tạo 5 file trong", NOI.name)
