"""Bảng mã TCVN3 (phông .Vn...) và VNI (phông VNI-...). dong_goi.py đưa vào add-in, PhongCu.bas dùng.

ma_cu() làm chiều ngược lại, dùng để thử và để tạo văn bản giả.
"""
import unicodedata

TCVN_TU = "".join(map(chr, [0xB5, 0xB6, 0xB7, 0xB8, 0xB9, 0xA8, 0xBB, 0xBC, 0xBD, 0xBE, 0xC6, 0xA9, 0xC7, 0xC8, 0xC9, 0xCA, 0xCB, 0xAE,
                            0xCC, 0xCE, 0xCF, 0xD0, 0xD1, 0xAA, 0xD2, 0xD3, 0xD4, 0xD5, 0xD6, 0xD7, 0xD8, 0xDC, 0xDD, 0xDE,
                            0xDF, 0xE1, 0xE2, 0xE3, 0xE4, 0xAB, 0xE5, 0xE6, 0xE7, 0xE8, 0xE9, 0xAC, 0xEA, 0xEB, 0xEC, 0xED, 0xEE,
                            0xEF, 0xF1, 0xF2, 0xF3, 0xF4, 0xAD, 0xF5, 0xF6, 0xF7, 0xF8, 0xF9, 0xFA, 0xFB, 0xFC, 0xFD, 0xFE,
                            0xA1, 0xA2, 0xA3, 0xA4, 0xA5, 0xA6, 0xA7]))
TCVN_RA = "àảãáạăằẳẵắặâầẩẫấậđèẻẽéẹêềểễếệìỉĩíịòỏõóọôồổỗốộơờởỡớợùủũúụưừửữứựỳỷỹýỵĂÂÊÔƠƯĐ"

VNI_TU, VNI_RA = "íìæóòôöîñÍÌÆÓÒÔÖÎÑ", "íìỉĩịơưỵđÍÌỈĨỊƠƯỴĐ"
_THANH = dict(zip("ùøûõï", "\u0301\u0300\u0309\u0303\u0323"))
_MU = {m: "\u0302" + t for m, t in zip("âáàåãä", ("", "\u0301", "\u0300", "\u0309", "\u0303", "\u0323"))}
_TRANG = {m: "\u0306" + t for m, t in zip("êéèúüë", ("", "\u0301", "\u0300", "\u0309", "\u0303", "\u0323"))}


def _doi():
    """Chữ gốc + ký tự dấu -> chữ có dấu. ô và ö là ơ và ư của VNI."""
    ra = {}
    for goc, that in zip("aeouyôö", "aeouyơư"):
        bo = dict(_THANH)
        if goc in "aeo":
            bo |= _MU
        if goc == "a":
            bo |= _TRANG
        if goc == "y":
            del bo["ï"]      # ỵ có ký tự riêng
        ra |= {goc + m: unicodedata.normalize("NFC", that + t) for m, t in bo.items()}
    return ra


VNI_DOI = _doi()


def ma_cu(s, kieu):
    """Unicode -> mã cũ."""
    s = unicodedata.normalize("NFC", s)
    if kieu == "tcvn":                      # chữ hoa có dấu phải dùng phông .VnTimeH nên ở đây thành chữ thường
        nguoc = dict(zip(TCVN_RA, TCVN_TU))
        return "".join(nguoc.get(c, nguoc.get(c.lower(), c)) for c in s)
    nguoc = {b: a for a, b in VNI_DOI.items()} | dict(zip(VNI_RA, VNI_TU))
    return "".join(nguoc.get(c) or (nguoc[c.lower()].upper() if c.lower() in nguoc else c) for c in s)
