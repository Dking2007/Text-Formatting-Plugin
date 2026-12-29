"""Bảng mã TCVN3 (phông .Vn...), VNI (phông VNI-...), VPS, VISCII và dấu rời của Unicode. dong_goi.py đưa vào add-in, PhongCu.bas dùng.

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

def _mot_byte(b):
    """Word đọc byte của file cũ theo bảng CP1252; byte bảng đó bỏ trống thì giữ nguyên mã."""
    try:
        return bytes([b]).decode("cp1252")
    except UnicodeDecodeError:
        return chr(b)


def _bang(s):
    """"80À 81Ả" -> hai chuỗi song song. Bỏ các mã dưới 0x20 vì Word dùng chúng làm ký tự điều khiển."""
    cap = [(int(x[:2], 16), x[2:]) for x in s.split()]
    return "".join(_mot_byte(a) for a, _ in cap), "".join(b for _, b in cap)


# Đọc từ bảng trên vietunicode.sourceforge.net/charset/vps.html
VPS_TU, VPS_RA = _bang(
    "80À 81Ả 82Ã 83Ấ 84Ầ 85Ẩ 86ọ 87ỗ 88Ă 89ế 8Aề 8Bể 8Cệ 8DẮ 8EẰ 8FẲ 90Ế 93Ề 94Ể 95Ễ 96Ố 97Ồ 98Ổ 99Ỗ 9Aý 9Bỷ 9Cỵ 9DỚ 9EỜ 9FỞ "
    "A1ắ A2ằ A3ẳ A4ẵ A5ặ A6Ỡ A7ớ A8Ù A9ờ AAở ABỡ ACŨ ADỨ AEợ AFỪ B0ổ B1Ử B2Ỳ B3Ỹ B4Í B5Ì B6ộ B7Ỉ B8Ĩ B9Ó BAử BBữ BCÒ BDỎ BEÕ BFự "
    "C0ầ C1Á C2Â C3ấ C4ẩ C5ẫ C6ậ C7đ C8ẻ C9É CAÊ CBẹ CCỉ CDễ CEị CFỹ D0Ư D1Ủ D2ồ D3ố D4Ô D5ỏ D6ơ D7È D8ừ D9ứ DAÚ DBũ DCư DDÝ DEẺ "
    "E0à E1á E2â E3ã E4ả E5ạ E6ă E8è E9é EAê EBẽ ECì EDí EFĩ F0Ẵ F1Đ F2ò F3ó F4ô F5õ F7Ơ F8ụ F9ù FAú FBủ FDỶ FEẼ FFỳ")
VISCII_TU, VISCII_RA = _bang(
    "80Ạ 81Ắ 82Ằ 83Ặ 84Ấ 85Ầ 86Ẩ 87Ậ 88Ẽ 89Ẹ 8AẾ 8BỀ 8CỂ 8DỄ 8EỆ 8FỐ 90Ồ 91Ổ 92Ỗ 93Ộ 94Ợ 95Ớ 96Ờ 97Ở 98Ị 99Ỏ 9AỌ 9BỈ 9CỦ 9DŨ 9EỤ 9FỲ "
    "A0Õ A1ắ A2ằ A3ặ A4ấ A5ầ A6ẩ A7ậ A8ẽ A9ẹ AAế ABề ACể ADễ AEệ AFố B0ồ B1ổ B2ỗ B3Ỡ B4Ơ B5ộ B6ờ B7ở B8ị B9Ự BAỨ BBỪ BCỬ BDơ BEớ BFƯ "
    "C0À C1Á C2Â C3Ã C4Ả C5Ă C6ẳ C7ẵ C8È C9É CAÊ CBẺ CCÌ CDÍ CEĨ CFỳ D0Đ D1ứ D2Ò D3Ó D4Ô D5ạ D6ỷ D7ừ D8ử D9Ù DAÚ DBỹ DCỵ DDÝ DEỡ DFư "
    "E0à E1á E2â E3ã E4ả E5ă E6ữ E7ẫ E8è E9é EAê EBẻ ECì EDí EEĩ EFỉ F0đ F1ự F2ò F3ó F4ô F5õ F6ỏ F7ọ F8ụ F9ù FAú FBũ FCủ FDý FEợ FFỮ")


def _to_hop():
    """Dấu rời + chữ -> chữ dựng sẵn, theo mọi thứ tự gõ. Dấu đứng trước để NFC không ghép mất khi đóng gói."""
    thanh = "\u0301\u0300\u0309\u0303\u0323"
    chu = [*"aeiouyAEIOUY", *"ăâêôơưĂÂÊÔƠƯ"]
    chu += [unicodedata.normalize("NFC", c + "\u0323") for c in "aeoAEO"]
    ra = {}
    for c in chu:
        for d in thanh + "\u0302\u0306\u031b":
            x = unicodedata.normalize("NFC", c + d)
            if len(x) == 1 and x.lower() in TCVN_RA.lower():
                ra[d + c] = x
    return ra


TO_HOP = _to_hop()


def ma_cu(s, kieu):
    """Unicode -> mã cũ."""
    s = unicodedata.normalize("NFC", s)
    if kieu == "tcvn":                      # chữ hoa có dấu phải dùng phông .VnTimeH nên ở đây thành chữ thường
        nguoc = dict(zip(TCVN_RA, TCVN_TU))
        return "".join(nguoc.get(c, nguoc.get(c.lower(), c)) for c in s)
    if kieu in ("vps", "viscii"):
        nguoc = dict(zip(*((VPS_RA, VPS_TU) if kieu == "vps" else (VISCII_RA, VISCII_TU))))
        return "".join(nguoc.get(c, c) for c in s)
    if kieu == "tohop":
        return unicodedata.normalize("NFD", s)
    nguoc = {b: a for a, b in VNI_DOI.items()} | dict(zip(VNI_RA, VNI_TU))
    return "".join(nguoc.get(c) or (nguoc[c.lower()].upper() if c.lower() in nguoc else c) for c in s)
