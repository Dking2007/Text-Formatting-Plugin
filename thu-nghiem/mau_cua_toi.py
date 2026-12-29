"""Sinh bộ file thử cho "Mẫu của tôi" vào thu-nghiem/mau-cua-toi: python thu-nghiem/mau_cua_toi.py

Tên công ty, người và số liệu đều bịa. Giấy mời cố ý không theo Nghị định 30, để thấy mẫu giữ nguyên kiểu của đơn vị.
"""
import re
import zipfile
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

from docx.enum.text import WD_ALIGN_PARAGRAPH as CAN
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, RGBColor

from tao import W, doan, van_ban

RA = Path(__file__).parent / "mau-cua-toi"
KHACH = "Ông Trần Văn Thử"
# ô -> chữ đang có trong giấy mời
O = {"Số": "15/GM-TD", "Kính mời": KHACH, "Chức vụ": "Trưởng phòng Kế hoạch", "Đơn vị": "Công ty Mẫu Một",
     "Ngày họp": "14/01/2027", "Hỗ trợ đi lại": "1.500.000"}
NGAY = [date(2027, 1, 14), date(2027, 1, 14), date(2027, 1, 15), date(2027, 1, 15), date(2027, 1, 18)]
HANG = [("16/GM-TD", "Bà Lê Thị Mẫu", "Giám đốc", "Công ty Mẫu Hai", 1500000),
        ("17/GM-TD", "Ông Phạm Văn Ví Dụ", "Phó Giám đốc", "Hợp tác xã Thí Nghiệm", 2000000),
        ("18/GM-TD", "Bà Nguyễn Hoàng Thảo Mẫu", "Kế toán trưởng", "Công ty Cổ phần Thương mại và Dịch vụ Mẫu Ba", 1250000),
        ("19/GM-TD", "Ông Đỗ Thử", "", "Công ty Mẫu Bốn", 800000),
        ("20/GM-TD", "Bà Võ Thị Thí Dụ", "Chuyên viên", "Trung tâm Mẫu Năm", 12500000)]


def giay_moi():
    d = van_ban((210, 297), (20, 20, 25, 20))
    xanh = RGBColor(0x0B, 0x5C, 0x4A)
    p = doan(d.sections[0].header, "Công ty Thí Dụ, số 1 đường Mẫu, Hà Nội", CAN.RIGHT, 10, ng=True, phong="Arial", moi=False)
    p.runs[0].font.color.rgb = xanh
    doan(d.sections[0].footer, "Mọi thắc mắc xin gọi văn phòng công ty", CAN.CENTER, 10, phong="Arial", moi=False)
    k = {"phong": "Arial", "co": 12, "sau": 6}
    doan(d, "CÔNG TY THÍ DỤ", CAN.LEFT, 16, dam=True, phong="Arial").runs[0].font.color.rgb = xanh
    doan(d, f"Số: {O['Số']}", CAN.LEFT, **k)
    doan(d, "GIẤY MỜI", CAN.CENTER, 22, dam=True, phong="Arial", truoc=12).runs[0].font.color.rgb = xanh
    doan(d, "Dự hội nghị khách hàng năm 2027", CAN.CENTER, ng=True, phong="Arial", co=12, sau=14)
    for ten in ("Kính mời", "Chức vụ", "Đơn vị"):
        them(doan(d, f"{ten}: ", CAN.LEFT, **k), O[ten], dam=ten == "Kính mời")
    doan(d, "Công ty Thí Dụ trân trọng kính mời Quý khách tới dự hội nghị khách hàng, theo chương trình dưới đây.", **k)
    them(doan(d, "Ngày họp: ", CAN.LEFT, **k), O["Ngày họp"], dam=True)
    t = d.add_table(4, 2, style="Table Grid")
    for h, (gio, viec) in zip(t.rows, (("Giờ", "Nội dung"), ("8 giờ 00", f"Đón khách, {KHACH} nhận tài liệu"),
                                       ("8 giờ 30", "Giới thiệu sản phẩm mới"), ("11 giờ 00", "Ăn trưa"))):
        for c, chu, rong in zip(h.cells, (gio, viec), (35, 130)):
            c.width = Mm(rong)
            doan(c, chu, CAN.LEFT, 11, dam=gio == "Giờ", phong="Arial", truoc=3, sau=3, moi=False)
    p = them(doan(d, "Hỗ trợ đi lại: ", CAN.LEFT, truoc=12, **k), O["Hỗ trợ đi lại"], dam=True)
    them(p, " đồng.")
    doan(d, f"Sự có mặt của {KHACH} là niềm vinh dự của công ty chúng tôi.", **k)
    doan(d, "GIÁM ĐỐC", CAN.RIGHT, 12, dam=True, phong="Arial", truoc=18, sau=48)
    doan(d, "Hoàng Văn Giả", CAN.RIGHT, 12, dam=True, phong="Arial")
    return d


def them(p, chu, dam=False):
    r = p.add_run(chu)
    r._r.insert(0, parse_xml(re.sub(r"<w:b/>|<w:b .*?/>", "", p.runs[0]._r.rPr.xml)))
    r.bold = dam
    return p


def dat_o(d):
    """Đổi giấy mời thành mẫu có sẵn các ô, giống hệt mẫu do add-in lưu."""
    for p in d.element.body.iter(qn("w:p")):
        for r in list(p.iter(qn("w:r"))):
            chu = "".join(x.text or "" for x in r.iter(qn("w:t")))
            for ten, gt in O.items():
                if gt not in chu:
                    continue
                dau, cuoi = chu.split(gt)
                rpr = r.rPr.xml
                manh = lambda s: f'<w:r xmlns:w="{W}">{rpr}<w:t xml:space="preserve">{escape(s)}</w:t></w:r>'
                ra = [manh(dau)] if dau else []
                ra.append(f'<w:sdt xmlns:w="{W}"><w:sdtPr><w:alias w:val="{ten}"/><w:tag w:val="nd30mau"/><w:text w:multiLine="1"/></w:sdtPr>'
                          f"<w:sdtContent>{manh('[' + ten + ']')}</w:sdtContent></w:sdt>")
                ra += [manh(cuoi)] if cuoi else []
                for x in ra:
                    r.addprevious(parse_xml(x))
                p.remove(r)
                break
    return d


def bang_tinh(duong):
    """File .xlsx nhỏ nhất Excel mở được: cột đổi thứ tự so với văn bản, có hàng trống, ô trống và cột thừa."""
    cot = ["Kính mời", "Số", "Chức vụ", "Đơn vị", "Ngày họp", "Hỗ trợ đi lại", "Ghi chú"]
    chu = lambda o, s, k=0: f'<c r="{o}" s="{k}" t="inlineStr"><is><t>{escape(s)}</t></is></c>' if s else ""
    hang = ['<row r="1">' + "".join(chu("ABCDEFG"[i] + "1", s, 1) for i, s in enumerate(cot)) + "</row>"]
    for i, ((so, ten, cv, dv, tien), ngay) in enumerate(zip(HANG, NGAY)):
        h = i + 2 + (i > 2)          # để trống hàng 5
        hang.append(f'<row r="{h}">' + chu(f"A{h}", ten) + chu(f"B{h}", so) + chu(f"C{h}", cv) + chu(f"D{h}", dv)
                    + f'<c r="E{h}" s="2"><v>{(ngay - date(1899, 12, 30)).days}</v></c><c r="F{h}" s="3"><v>{tien}</v></c>'
                    + chu(f"G{h}", "Cột này không có trong mẫu nên bị bỏ qua" if i == 0 else "") + "</row>")
    m, r = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    goi, ct = "http://schemas.openxmlformats.org/package/2006/relationships", "application/vnd.openxmlformats-officedocument.spreadsheetml"
    rong = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate((28, 12, 18, 44, 13, 15, 42), 1))
    tep = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ct}.worksheet+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{ct}.styles+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{goi}"><Relationship Id="rId1" Type="{r}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{m}" xmlns:r="{r}"><sheets><sheet name="Khách mời" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{goi}"><Relationship Id="rId1" Type="{r}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{r}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'<styleSheet xmlns="{m}"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd\\/mm\\/yyyy"/><numFmt numFmtId="165" formatCode="[&gt;=1000000]0\\.000\\.000;0\\.000"/></numFmts>'
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
            '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/><xf fontId="1" applyFont="1"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/></cellXfs></styleSheet>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{m}"><cols>{rong}</cols><sheetData>{"".join(hang)}</sheetData></worksheet>',
    }
    with zipfile.ZipFile(duong, "w", zipfile.ZIP_DEFLATED) as z:
        for ten, noi in tep.items():
            z.writestr(ten, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + noi)


if __name__ == "__main__":
    RA.mkdir(exist_ok=True)
    for ten, d in (("1-giay-moi", giay_moi()), ("2-mau-co-san-o", dat_o(giay_moi()))):
        d.core_properties.author, d.core_properties.comments = "", ""
        d.save(RA / f"{ten}.docx")
        n = len(d.element.body.findall(".//" + qn("w:sdt")))
        assert n == (8 if ten[0] == "2" else 0), n      # 6 ô, riêng Kính mời có 3 chỗ
    bang_tinh(RA / "3-danh-sach-khach.xlsx")
    print("Đã tạo 3 file trong", RA.name)
