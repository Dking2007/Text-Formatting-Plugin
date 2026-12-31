"""Tự kiểm bộ đóng gói: python src/thu.py"""
import re
import struct
import unicodedata

import chinh_ta as ct
import dong_goi as d
import phong_cu as pc
import ra_vba
import vba_bin as v

# Ví dụ trong đặc tả [MS-OVBA] 3.2.2 và 3.1.6
mau = b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa"
assert v.nen(mau).hex() == ("012fb000236161616263646582660070616768696a013808616b6c00206d6e6f7006710270"
                            "04007273747576107778797a002c")
for b in (b"", b"a" * 9000, bytes(range(256)) * 40):
    assert v.giai_nen(v.nen(b))[:len(b)] == b
goc, v.ID = v.ID, "{917DED54-440B-4FD1-A5C1-74ACF261E600}"
assert v._ma_hoa(bytes(4), 7) == "0705D8E3D8EDDBF1DBF1DBF1DBF1"
assert v._ma_hoa(bytes([255]), 0x15) == "1517CAF1D6F9D7F9D706"
v.ID = goc

# Tham chiếu MSForms: thứ tự và nội dung như Word thật lưu. Ghi ngược 0x2F với 0x30 thì Word không nạp được hộp thoại
b, i, ban_ghi = v._dir("T", [("F", "frm", "")]), 0, []
while i < len(b):
    ma, dai = struct.unpack_from("<HI", b, i)
    dai = 6 if ma == 9 else dai
    ban_ghi.append((ma, b[i + 6:i + 6 + dai]))
    i += 6 + dai
k = ban_ghi.index((0x16, b"MSForms"))
assert [m for m, _ in ban_ghi[k:k + 7]] == [0x16, 0x3E, 0x33, 0x2F, 0x16, 0x3E, 0x30]
assert ban_ghi[k + 3][1][4:] == rb"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##" + bytes(6)
assert v.MSFORMS.encode() in ban_ghi[k + 6][1]
assert ban_ghi[k + 6][1].endswith(bytes(6) + bytes.fromhex("e12e450d8fe01a10852e02608c4d0bb4") + b"\1\0\0\0")
assert b"TypeInfoVer" not in v._hop_trong("F")["\x03VBFrame"]

ds = [x.split("|") for x in d.danh_muc()]
assert len(ds) == 64 and all(len(x) == 8 for x in ds)
file = [x[1] for x in ds]
nut = re.findall(r'tag="(\d[^"]+)"', (d.GOC / "src/ribbon.xml").read_text(encoding="utf-8"))
assert nut and all(file.count(t) == 1 for t in nut), "nút trên tab trỏ tới khung không có"

assert d.ascii_hoa('x = "Sở" \' ghi chú', "t") == 'x = V("S~1EDF") \' ghi chu'
for sai in ('Private Const A = "Sở"', 'x = "Sở ~"'):
    try:
        d.ascii_hoa(sai, "t")
    except ValueError:
        continue
    raise AssertionError(sai)
assert d.dotm()[:2] == b"PK"
# Gán BaseStyle rỗng làm Word sập lúc đóng văn bản cuối cùng, đã tách từng dòng để xác nhận trong Word 16.0.20625
assert not [t for t, _, m in d.ma_nguon() if re.search(r'\.BaseStyle = (""|vbNullString)', m)], "không gán BaseStyle rỗng"

# Bộ rà phải bắt được lỗi cài sẵn, và mã thật không được có lỗi nào
xau = """Private Sub A(a1 As String, b As Long)
End Sub
Private Sub B1()
    Dim x As Variant, y As Long
    A x, y
    A "q"
    s = "%s"
End Sub
""" % ("z" * 1100)
assert len(loi := ra_vba.ra([("X", "bas", xau)])) == 4 and any("s chưa khai báo" in x for x in loi), loi
assert not (hong := ra_vba.ra(list(d.ma_nguon()))), hong
# Hàm nào tách chuỗi rồi lấy ngay phần tử đầu thì phải chịu được chuỗi rỗng: Split("") trong Word không có phần tử nào
assert re.search(r'If s = "" Then Exit Function.*\n    m = Split', (d.GOC / "src/Chung.bas").read_text(encoding="utf-8"))

# Bảng mã phông cũ: mỗi chữ có đúng một mã, và khớp câu mẫu quen thuộc
nguyen_am = "àảãáạăằẳẵắặâầẩẫấậđèẻẽéẹêềểễếệìỉĩíịòỏõóọôồổỗốộơờởỡớợùủũúụưừửữứựỳỷỹýỵ"
assert len(set(pc.TCVN_TU)) == len(pc.TCVN_TU) == len(pc.TCVN_RA) and set(nguyen_am) <= set(pc.TCVN_RA)
assert set(nguyen_am) <= set(pc.VNI_DOI.values()) | set(pc.VNI_RA)
for k in (pc.VPS_RA, pc.VISCII_RA):      # chỉ thiếu các chữ hoa nằm ở mã điều khiển
    assert len(set(k)) == len(k) and set(nguyen_am) <= set(k)
for c in nguyen_am + nguyen_am.upper():
    x = ""
    for h in unicodedata.normalize("NFD", c):
        x = pc.TO_HOP.get(h + x, x + h)
    assert x == c, c
assert pc.ma_cu("Cộng hòa xã hội chủ nghĩa Việt Nam", "tcvn") == "Céng hßa x· héi chñ nghÜa ViÖt Nam"
assert pc.ma_cu("Cộng hòa xã hội chủ nghĩa Việt Nam", "vni") == "Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam"

# Soát chính tả
sai = {"nghành": "ngành", "đựơc": "được", "tòan": "toàn", "qúy": "quý", "trưòng": "trường", "kũng": "cũng", "viêc": "việc", "sát nhập": "sáp nhập",
       "của của": "của", "nay , mai": "nay,", "Nội,ngày": "Nội, ngày", "Hòan Kiếm": "hoàn", "các Nghành": "ngành", "ngày 31/4/2026 , họp": "6,", "(để báo cáo) ;": ");", "ngày 15/3/2026 .": "6.", "nhà nước .Các": "nước. "}
assert not ct.kiem("phần mềm .NET và file .docx")
for a, b in sai.items():
    assert [x[1] for x in ct.kiem(a)] == [b], (a, ct.kiem(a))
for x in ("hòa hoà thủy thuỷ khuỷu giếng gìn quốc uỷ ngoằn ngoèo khuya xoong gì yêu huỳnh", "khả năng xuất khẩu, hồ sơ xuất cảnh, giám sát nhập khẩu",
          "lịch sử lý luận", "Bắc Kạn, Đắk Lắk", "điểm đ) khoản 1; UBND, HĐND", "số 05/BC-SVH, a@b.vn, 1.250,5", "tiếp xúc tích cực", "Mát-xcơ-va", "BCHTƯ"):
    assert not ct.kiem(x), (x, ct.kiem(x))
assert ct.kiem("được hướng dẩn./.") == [("hướng dẩn", "hướng dẫn")] and ct.kiem("biểu mẫu củ .") == [("mẫu củ", "mẫu cũ"), ("củ .", "củ.")]
# Hộp của Word vẽ các mã E766 đến E864 thành dấu chấm
bieu_tuong = [m[1] for m in re.finditer(r'\|([0-9A-F]{4})"\n', (d.GOC / "src/CongCu.bas").read_text(encoding="utf-8"))]
assert len(bieu_tuong) == 24 and not [x for x in bieu_tuong if 0xE766 <= int(x, 16) <= 0xE864], bieu_tuong
# Viết hoa
hoa = {"tại hà nội và tỉnh nghệ an": ["Hà Nội", "Nghệ An"], "theo nghị định số 30/2020/NĐ-CP của chính phủ": ["Chính phủ", "Nghị định số"],
       "Đã nộp báo cáo. văn phòng tổng hợp.": ["cáo. Văn"], "a) rà soát hồ sơ;": ["Rà"], "Ủy Ban Nhân Dân tỉnh": ["Ủy ban nhân dân"]}
for a, b in hoa.items():
    assert [x[1] for x in ct.viet_hoa(a)] == b, (a, ct.viet_hoa(a))
assert ct.viet_hoa("các đơn vị thực hiện", "Yêu cầu:") and not ct.viet_hoa("bị ngắt thành đoạn riêng", "chép từ PDF nên mỗi dòng")
for x in ("công nghệ an toàn, tương lai châu Á, an ninh bình thường, chiều cao bằng 2 m", "tổ chức phi chính phủ", "TP. hồ sơ, v.v. và tr. 5", "UBND TỈNH HÀ NỘI"):
    assert not ct.viet_hoa(x), (x, ct.viet_hoa(x))
for b in ct.NHAM.values():
    assert all(map(ct.hop_le, b.split())), b
for f in (d.GOC / "docs").glob("*.md"):      # văn bản đã soát tay thì không được báo
    for dong in f.read_text(encoding="utf-8").splitlines():
        assert not ct.kiem(dong), (f.name, ct.kiem(dong))
print("Đạt")
