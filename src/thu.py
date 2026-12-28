"""Tự kiểm bộ đóng gói: python src/thu.py"""
import re

import dong_goi as d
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
print("Đạt")
