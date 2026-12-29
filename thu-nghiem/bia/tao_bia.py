"""Sinh 6 trang bìa giả để thử Bộ chuẩn với giấy tờ ngoài Nghị định 30. Tên trường, tên người đều bịa.

bia-1 đến bia-5 trình bày đúng ý, khác nhau ở độ dài tên đề tài, số sinh viên, có khoa hay không.
bia-6 bị sai lề, cỡ chữ, chữ đậm và có phần bài ở trang sau.
"""
import io
import struct
import zlib
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH as CAN
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

NOI = Path(__file__).parent


def o_vuong():
    """Một ô xám thay cho logo."""
    def khoi(ten, x):
        return struct.pack(">I", len(x)) + ten + x + struct.pack(">I", zlib.crc32(ten + x))
    n = 40
    return io.BytesIO(b"\x89PNG\r\n\x1a\n" + khoi(b"IHDR", struct.pack(">IIBBBBB", n, n, 8, 0, 0, 0, 0))
                      + khoi(b"IDAT", zlib.compress((b"\0" + b"\xb4" * n) * n)) + khoi(b"IEND", b""))


def dong(cho, cum, co, dam=False, can=CAN.CENTER, mau=None):
    """cum: chữ, hoặc danh sách (chữ, đậm) khi một dòng có nhiều kiểu."""
    p = cho.add_paragraph()
    p.alignment = can
    p.paragraph_format.space_after = Pt(0)
    for chu, d in [(cum, dam)] if isinstance(cum, str) else cum:
        r = p.add_run(chu)
        r.font.name, r.font.size, r.font.bold = "Times New Roman", Pt(co), d
        if mau:
            r.font.color.rgb = RGBColor(*mau)
    return p


def trong(cho, n):
    for _ in range(n):
        dong(cho, "", 14)


def vien(sec):
    b = OxmlElement("w:pgBorders")
    for canh in ("top", "left", "bottom", "right"):
        x = OxmlElement(f"w:{canh}")
        for k, v in (("val", "double"), ("sz", "12"), ("space", "4"), ("color", "auto")):
            x.set(qn(f"w:{k}"), v)
        b.append(x)
    sec._sectPr.insert_element_before(b, "w:lnNumType", "w:pgNumType", "w:cols", "w:docGrid")


def bia(ten, khoa, de_tai, co, gv, sv, thang, sai=False):
    d = Document()
    d.core_properties.author = ""
    s = d.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Mm(20 if sai else 30), Mm(30), Mm(25 if sai else 35), Mm(20)
    vien(s)
    dong(d, "BỘ THÍ DỤ", 14)
    dong(d, "TRƯỜNG ĐẠI HỌC MẪU", 12 if sai else 14, not sai)
    if khoa:
        dong(d, khoa, 14, True)
    trong(d, 1)
    p = dong(d, "", 14)
    p.add_run().add_picture(o_vuong(), width=Mm(25))
    trong(d, 1 if sai else 2)
    dong(d, "BÁO CÁO TỐT NGHIỆP", 18, True, CAN.LEFT if sai else CAN.CENTER)
    trong(d, 1)
    for x in de_tai:
        dong(d, x, 16 if sai else co, not sai, mau=(0x1F, 0x3A, 0x6E))
    trong(d, 3)
    b = d.add_table(1, 2)
    for o, nhan, nguoi in ((b.cell(0, 0), "GIẢNG VIÊN HƯỚNG DẪN", gv), (b.cell(0, 1), "SINH VIÊN THỰC HIỆN", sv)):
        dong(o, nhan, 12, True, CAN.LEFT)
        o._tc.remove(o.paragraphs[0]._p)
        for n, ma in nguoi:
            dong(o, [(n, True), (ma, False)] if ma else n, 13 if sai and not ma else 14, True, CAN.LEFT)
    trong(d, 3)
    dong(d, f"Thành phố Mẫu, tháng {thang} năm 2026", 14, True)
    if sai:
        s2 = d.add_section(WD_SECTION.NEW_PAGE)
        s2.left_margin, s2.top_margin = Mm(30), Mm(20)
        for x in s2._sectPr.findall(qn("w:pgBorders")):
            s2._sectPr.remove(x)
        for i in range(3):
            dong(d, f"Chương {i + 1}. Phần bài của sinh viên, tool không được đụng tới.", 11, False, CAN.LEFT)
    d.save(NOI / f"{ten}.docx")


if __name__ == "__main__":
    K, L = "KHOA CÔNG NGHỆ", "KHOA KINH TẾ"
    bia("bia-1", K, ["HỆ THỐNG QUẢN LÝ THƯ VIỆN"], 24, [("ThS. Trần Văn Mẫu", "")], [("Nguyễn Thị Ví Dụ", " (MSSV: B001)")], 5)
    bia("bia-2", L, ["ỨNG DỤNG THEO DÕI", "TỒN KHO CHO CỬA HÀNG NHỎ"], 24, [("TS. Lê Thị Thí Dụ", "")],
        [("Phạm Văn Thử", " (MSSV: B002)"), ("Đỗ Thị Nghiệm", " (MSSV: B003)")], 5)
    bia("bia-3", K, ["PHÂN TÍCH CHI PHÍ VẬN CHUYỂN TRONG CHUỖI CUNG ỨNG HÀNG TIÊU DÙNG"], 20, [("ThS. Trần Văn Mẫu", "")],
        [("Vũ Văn Giả", " (MSSV: B004)")], 12)
    bia("bia-4", "", ["TRANG THÔNG TIN DU LỊCH"], 24, [("TS. Lê Thị Thí Dụ", "")], [("Bùi Thị Định", " (MSSV: B005)")], 12)
    bia("bia-5", K, ["NHẬN DẠNG BIỂN SỐ XE"], 24, [("ThS. Hồ Văn Tưởng", "")], [("Ngô Văn Tượng", " (MSSV: B006)")], 5)
    bia("bia-6", "KHOA NGOẠI NGỮ", ["XÂY DỰNG TỪ ĐIỂN", "THUẬT NGỮ KẾ TOÁN"], 24, [("PGS.TS. Đinh Thị Tượng Trưng", "")],
        [("Lý Văn Hình", " (MSSV: B007)"), ("Mai Thị Dung", " (MSSV: B008)")], 11, sai=True)
    print("6 trang bìa")
