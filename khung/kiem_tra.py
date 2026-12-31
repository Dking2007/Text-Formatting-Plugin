"""Kiểm tra mọi khung .dotx theo khoảng cho phép trong bộ quy tắc. Chạy: python khung/kiem_tra.py

Số liệu ở đây chép từ QUY-TAC.md và QUY-TAC-DANG.md, cố ý không lấy từ tao_khung.py.
"""
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MM = 1440 / 25.4
LE = {"ND30": dict(top=(20, 25), bottom=(20, 25), left=(30, 35), right=(15, 20)),
      "DANG": dict(top=(20, 20), bottom=(20, 20), left=(30, 30), right=(15, 15))}
# cỡ chữ (từ, đến), đậm, nghiêng, căn lề
CHUAN = {
    "ND30": dict(
        NoiDung=(13, 14, 0, 0, "both"), QuocHieu=(12, 13, 1, 0, "center"), TieuNgu=(13, 14, 1, 0, "center"),
        CoQuanChuQuan=(12, 13, 0, 0, "center"), CoQuanBanHanh=(12, 13, 1, 0, "center"), SoKyHieu=(13, 13, 0, 0, "center"),
        TrichYeuCongVan=(12, 13, 0, 0, "center"), DiaDanh=(13, 14, 0, 1, "center"), TenLoai=(13, 14, 1, 0, "center"),
        TrichYeu=(13, 14, 1, 0, "center"), ThamQuyen=(13, 14, 1, 0, "center"), LenhBanHanh=(13, 14, 1, 0, "center"),
        KhoanTieuDe=(13, 14, 1, 0, "both"), MucLaMa=(13, 14, 1, 0, "both"), KemTheo=(13, 14, 0, 1, "center"), CanCu=(13, 14, 0, 1, "both"),
        KinhGui=(13, 14, 0, 0, "left"), KinhGuiMuc=(13, 14, 0, 0, "left"), Chuong=(13, 14, 1, 0, "center"),
        TenChuong=(13, 14, 1, 0, "center"), Dieu=(13, 14, 1, 0, "both"), ChucVu=(13, 14, 1, 0, "center"),
        HoTen=(13, 14, 1, 0, "center"), NoiNhan=(12, 12, 1, 1, "left"), NoiNhanMuc=(11, 11, 0, 0, "left"),
        SoTrang=(13, 14, 0, 0, "center")),
    "DANG": dict(
        NoiDung=(14, 15, 0, 0, "both"), QuocHieu=(15, 15, 1, 0, "center"), CoQuanChuQuan=(14, 14, 0, 0, "center"),
        CoQuanBanHanh=(14, 14, 1, 0, "center"), SoKyHieu=(14, 14, 0, 0, "center"), TrichYeuCongVan=(12, 12, 0, 1, "center"),
        DiaDanh=(14, 14, 0, 1, "center"), TenLoai=(15, 16, 1, 0, "center"), TrichYeu=(14, 15, 1, 0, "center"), LenhBanHanh=(14, 15, 1, 0, "center"),
        KinhGui=(14, 14, 0, 1, "left"), KinhTrinh=(14, 14, 0, 1, "left"), KinhGuiMuc=(14, 15, 0, 0, "left"),
        Chuong=(14, 15, 1, 0, "center"), TenChuong=(14, 15, 1, 0, "center"), Dieu=(14, 15, 1, 0, "both"),
        QuyenHan=(14, 14, 1, 0, "center"), ChucVu=(14, 14, 0, 0, "center"), HoTen=(14, 14, 1, 0, "center"),
        NoiNhan=(14, 14, 0, 0, "left"), NoiNhanMuc=(12, 12, 0, 0, "left"), SoTrang=(14, 14, 0, 0, "center")),
}
# mã hiệu trong số, ký hiệu theo Phụ lục III Nghị định 30
VIET_TAT = {1: "NQ", 2: "QĐ", 3: "CT", 4: "QC", 5: "QyĐ", 6: "TC", 7: "TB", 8: "HD", 9: "CTr", 10: "KH", 11: "PA",
            12: "ĐA", 13: "DA", 14: "BC", 15: "BB", 16: "TTr", 17: "HĐ", 19: "CĐ", 20: "BGN", 21: "BTT", 22: "GUQ",
            23: "GM", 24: "GGT", 25: "GNP", 26: "PG", 27: "PC", 28: "PB"}


def bat(e, ten):
    x = e.find(f"{W}rPr/{W}{ten}")
    return int(x is not None and x.get(W + "val", "1") not in ("0", "false"))


def kiem(f):
    he, loi = ("DANG" if f.parent.name == "dang" else "ND30"), []
    z = zipfile.ZipFile(f)
    doc, sty, dau = (ET.fromstring(z.read(f"word/{x}.xml")) for x in ("document", "styles", "header1"))
    if b"wordprocessingml.template.main+xml" not in z.read("[Content_Types].xml"):
        loi.append("không phải kiểu .dotx")
    st = z.read("word/settings.xml").decode()
    if st.count("<w:compat>") != 1 or not re.search(r'compatibilityMode"[^>]*w:val="15"', st):
        loi.append("sai chế độ tương thích")

    sec = doc.find(f".//{W}sectPr")
    kho, le = sec.find(W + "pgSz"), sec.find(W + "pgMar")
    if [round(int(kho.get(W + k)) / MM) for k in "wh"] != [210, 297]:
        loi.append("không phải A4 dọc")
    for k, (a, b) in LE[he].items():
        v = int(le.get(W + k)) / MM
        if not a - .1 <= v <= b + .1:
            loi.append(f"lề {k} {v:.1f} mm")
    if sec.find(W + "titlePg") is None or "PAGE" not in "".join(dau.itertext()):
        loi.append("số trang")

    ten_style = {s.get(W + "styleId"): s for s in sty.findall(W + "style")}
    dung = {p.find(f"{W}pPr/{W}pStyle").get(W + "val") if p.find(f"{W}pPr/{W}pStyle") is not None else "Normal"
            for goc in (doc, dau) for p in goc.iter(W + "p")}
    for i in dung:
        if i not in ten_style or not i.startswith(he):
            loi.append(f"đoạn dùng style lạ {i}")
            continue
        s, c = ten_style[i], CHUAN[he].get(i[4:])
        if not c:
            continue
        co = int(s.find(f"{W}rPr/{W}sz").get(W + "val")) / 2
        jc = s.find(f"{W}pPr/{W}jc").get(W + "val")
        if not c[0] <= co <= c[1] or (bat(s, "b"), bat(s, "i"), jc) != c[2:]:
            loi.append(f"{i}: cỡ {co}, đậm {bat(s, 'b')}, nghiêng {bat(s, 'i')}, căn {jc}")
        if i[4:] == "NoiDung":
            pf, thut = s.find(f"{W}pPr/{W}spacing"), int(s.find(f"{W}pPr/{W}ind").get(W + "firstLine")) / MM
            if int(pf.get(W + "after")) < 120 or not 9.9 <= thut <= 12.8:
                loi.append("cách đoạn hoặc thụt đầu dòng")
            dong = int(pf.get(W + "line")), pf.get(W + "lineRule")
            if not (dong[1] == "exact" and 360 <= dong[0] <= 440 if he == "DANG" else dong[1] == "auto" and 240 <= dong[0] <= 360):
                loi.append(f"giãn dòng {dong}")

    chu = "\n".join("".join(t.text or "" for t in p.iter(W + "t")) for p in doc.iter(W + "p"))
    can = (["ĐẢNG CỘNG SẢN VIỆT NAM"] if he == "DANG" else
           ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "./."])
    loi += [f"thiếu {x}" for x in can if x not in chu]
    if he == "DANG" and "./." in chu:
        loi.append("văn bản Đảng không dùng ./.")
    so = int(f.name[:2])
    if he == "ND30" and so in VIET_TAT and f"/{VIET_TAT[so]}-" not in chu:
        loi.append("sai ký hiệu loại văn bản")
    if "Ð" in chu:
        loi.append("chữ Ð sai mã")
    ma = [x.get(W + "val") for x in doc.iterfind(f".//{W}sdtPr/{W}id")]
    if not ma or len(ma) != len(set(ma)):
        loi.append("ô điền trùng mã")
    return loi


def main():
    goc = Path(__file__).parent
    fs = sorted(goc.glob("*/*.dotx"))
    hong = {f"{f.parent.name}/{f.name}": x for f in fs if (x := kiem(f))}
    for f, x in hong.items():
        print(f, *x, sep="\n  - ")
    print(f"{len(fs) - len(hong)}/{len(fs)} khung đạt")
    sys.exit(bool(hong) or not fs)


if __name__ == "__main__":
    main()
