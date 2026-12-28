"""Ghi vbaProject.bin mà không cần Word, theo đặc tả công khai [MS-CFB], [MS-OVBA] và [MS-OFORMS].

Chỉ chứa mã nguồn đã nén, không có mã dịch sẵn: Word tự dịch lại khi mở.
"""
import struct
import uuid

P = struct.pack
MSFORMS = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"
FORM = "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}"
# Mã cố định để hai lần đóng gói cùng một mã nguồn cho ra cùng một file
ID = "{6E2B1C54-3A0F-4D1B-9C61-30202020ACB1}"


# ---------- [MS-CFB] file chứa nhiều luồng ----------
def ghi_cfb(cay):
    """cay: dict lồng nhau, tên -> bytes (luồng) hoặc dict (thư mục)."""
    muc = [dict(ten="Root Entry", loai=5, con=cay)]

    def them(d):
        ids = []
        for ten, v in d.items():
            ids.append(len(muc))
            muc.append(dict(ten=ten, loai=1, con=v) if isinstance(v, dict) else dict(ten=ten, loai=2, du_lieu=v))
        for i in ids:
            if muc[i]["loai"] == 1:
                muc[i]["goc"] = them(muc[i]["con"])
        ids.sort(key=lambda i: (len(muc[i]["ten"]), muc[i]["ten"].upper()))

        def can_bang(a):
            if not a:
                return -1
            g = len(a) // 2
            muc[a[g]]["trai"], muc[a[g]]["phai"] = can_bang(a[:g]), can_bang(a[g + 1:])
            return a[g]
        return can_bang(ids)
    muc[0]["goc"] = them(cay)

    fat, mfat, than, mini = [], [], bytearray(), bytearray()

    def noi(bang, n):
        dau = len(bang)
        bang.extend(range(dau + 1, dau + n))
        bang.append(-2)
        return dau

    def dem(b, n):
        return b + b"\0" * (-len(b) % n)

    def ghi(b):
        b = dem(b, 512)
        than.extend(b)
        return noi(fat, len(b) // 512)

    for m in muc:
        b = m.get("du_lieu", b"")
        m["dai"], m["dau"] = len(b), -2 if m["loai"] == 2 else 0
        if len(b) >= 4096:
            m["dau"] = ghi(b)
        elif b:
            mini.extend(dem(b, 64))
            m["dau"] = noi(mfat, len(dem(b, 64)) // 64)
    muc[0]["dai"], muc[0]["dau"] = len(mini), ghi(bytes(mini)) if mini else -2

    thu_muc = b""
    for m in muc:
        ten = m["ten"].encode("utf-16-le") + b"\0\0"
        thu_muc += (ten.ljust(64, b"\0") + P("<HBBiii", len(ten), m["loai"], 1, m.get("trai", -1), m.get("phai", -1),
                    m.get("goc", -1)) + b"\0" * 36 + P("<iQ", m["dau"], m["dai"]))
    while len(thu_muc) % 512:
        thu_muc += b"\0" * 64 + P("<HBBiii", 0, 0, 0, -1, -1, -1) + b"\0" * 48
    dau_tm = ghi(thu_muc)
    n_mfat = -(-len(mfat) // 128)
    dau_mfat = ghi(P(f"<{n_mfat * 128}i", *mfat, *[-1] * (n_mfat * 128 - len(mfat)))) if mfat else -2
    n_fat = 1
    while n_fat * 128 < len(fat) + n_fat:
        n_fat += 1
    if n_fat > 109:
        raise ValueError("vbaProject.bin quá lớn")
    o_fat = [len(fat) + i for i in range(n_fat)]
    fat += [-3] * n_fat
    fat += [-1] * (n_fat * 128 - len(fat))
    dau = (bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 16 + P("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
           + P("<IIiIIiIiI", 0, n_fat, dau_tm, 0, 4096, dau_mfat, n_mfat, -2, 0)
           + P("<109i", *o_fat, *[-1] * (109 - n_fat)))
    return dau + bytes(than) + P(f"<{len(fat)}i", *fat)


# ---------- [MS-OVBA] 2.4.1 nén ----------
def nen(b):
    ra = bytearray(b"\x01")
    for g in range(0, len(b), 4096):
        khoi, i, kq = b[g:g + 4096], 0, bytearray()
        while i < len(khoi):
            co, phan = 0, bytearray()
            for bit in range(8):
                if i >= len(khoi):
                    break
                so_bit = max((i - 1).bit_length(), 4) if i else 4
                dai_nhat, tot, cho = (0xFFFF >> so_bit) + 3, 0, 0
                n = 3
                while i and n <= min(dai_nhat, len(khoi) - i):
                    j = khoi.rfind(khoi[i:i + n], 0, i + n - 1)
                    if j < 0:
                        break
                    tot, cho, n = n, i - j, n + 1
                if tot:
                    co |= 1 << bit
                    phan += P("<H", (cho - 1) << (16 - so_bit) | (tot - 3))
                    i += tot
                else:
                    phan.append(khoi[i])
                    i += 1
            kq.append(co)
            kq += phan
        if len(kq) < 4096:
            ra += P("<H", 0xB000 | (len(kq) - 1)) + kq
        else:
            ra += P("<H", 0x3FFF) + khoi.ljust(4096, b"\0")
    return bytes(ra)


def giai_nen(b):
    ra, i = bytearray(), 1
    while i < len(b):
        h, = struct.unpack_from("<H", b, i)
        het, goc, i = i + (h & 0xFFF) + 3, len(ra), i + 2
        if not h & 0x8000:
            ra += b[i:het]
            i = het
        while i < het:
            co, i = b[i], i + 1
            for bit in range(8):
                if i >= het:
                    break
                if co >> bit & 1:
                    t, = struct.unpack_from("<H", b, i)
                    so_bit = max((len(ra) - goc - 1).bit_length(), 4)
                    cho = (t >> (16 - so_bit)) + 1
                    for _ in range((t & (0xFFFF >> so_bit)) + 3):
                        ra.append(ra[-cho])
                    i += 2
                else:
                    ra.append(b[i])
                    i += 1
    return bytes(ra)


def _ma_hoa(du_lieu, hat=0x0E):
    """[MS-OVBA] 2.4.3.2, dùng cho CMG, DPB, GC (không đặt mật khẩu)."""
    khoa = sum(ID.encode()) & 255
    ra = [hat, hat ^ 2, hat ^ khoa]
    truoc, e1, e2 = khoa, ra[2], ra[1]
    for x in [7] * ((hat & 6) // 2) + list(P("<I", len(du_lieu))) + list(du_lieu):
        y = x ^ ((e2 + truoc) & 255)
        ra.append(y)
        e2, e1, truoc = e1, y, x
    return bytes(ra).hex().upper()


# ---------- [MS-OVBA] 2.3.4.2 luồng dir ----------
def _bg(ma, b):
    return P("<HI", ma, len(b)) + b


def _hai(ma, ma_u, s):
    return _bg(ma, s.encode("ascii")) + _bg(ma_u, s.encode("utf-16-le"))


def _dai(s):
    return P("<I", len(s)) + s.encode("ascii")


def _dir(ten, modules):
    b = (_bg(1, P("<I", 1)) + _bg(2, P("<I", 0x409)) + _bg(0x14, P("<I", 0x409)) + _bg(3, P("<H", 1252))
         + _bg(4, ten.encode()) + _hai(5, 0x40, "") + _bg(6, b"") + _bg(0x3D, b"") + _bg(7, P("<I", 0))
         + _bg(8, P("<I", 0)) + P("<HIIH", 9, 4, 1, 1) + _hai(0x0C, 0x3C, ""))
    for t, libid in (("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"),
                     ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared"
                                r"\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library")):
        b += _hai(0x16, 0x3E, t) + _bg(0x0D, _dai(libid) + b"\0" * 6)
    # [MS-OVBA] 2.3.4.2.2.3: 0x2F là libid rỗng, 0x30 là thư viện mở rộng. Word thật ghi đường dẫn .exd trong
    # thư mục Temp của người lưu; ở đây ghi thẳng thư viện gốc nên không phụ thuộc máy nào.
    goc = rf"*\G{MSFORMS}#2.0#0#C:\Windows\System32\FM20.DLL#Microsoft Forms 2.0 Object Library"
    b += (_hai(0x16, 0x3E, "MSForms") + P("<H", 0x33) + _dai(goc)
          + _bg(0x2F, _dai(r"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##") + b"\0" * 6) + _hai(0x16, 0x3E, "MSForms")
          + _bg(0x30, _dai(goc) + b"\0" * 6 + uuid.UUID(MSFORMS).bytes_le + P("<I", 1)))
    b += _bg(0x0F, P("<H", len(modules))) + _bg(0x13, P("<H", 0xFFFF))
    for t, loai, _ in modules:
        b += (_bg(0x19, t.encode()) + _bg(0x47, t.encode("utf-16-le")) + _hai(0x1A, 0x32, t) + _hai(0x1C, 0x48, "")
              + _bg(0x31, P("<I", 0)) + _bg(0x1E, P("<I", 0)) + _bg(0x2C, P("<H", 0xFFFF))
              + _bg(0x21 if loai == "bas" else 0x22, b"") + _bg(0x2B, b""))
    return b + _bg(0x10, b"")


def _dau_module(ten, loai):
    if loai == "bas":
        return f'Attribute VB_Name = "{ten}"\r\n'
    goc = {"doc": "0{00020906-0000-0000-C000-000000000046}", "cls": "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}",
           "frm": "0{3D1E7B02-6C44-4F6A-A1B9-30202020ACB3}{9F40D2C6-17E5-4B0E-8D3C-30202020ACB4}"}[loai]
    co = {"doc": (False, True, True, False, True), "cls": (False, False, False, False, False),
          "frm": (False, True, False, False, False)}[loai]
    return (f'Attribute VB_Name = "{ten}"\r\nAttribute VB_Base = "{goc}"\r\nAttribute VB_GlobalNameSpace = False\r\n'
            + "".join(f"Attribute VB_{k} = {v}\r\n" for k, v in
                      zip(("Creatable", "PredeclaredId", "Exposed", "TemplateDerived", "Customizable"), co)))


# ---------- [MS-OFORMS] hộp thoại trống, các nút được thêm lúc chạy ----------
def _hop_trong(ten):
    rong, cao = 240, 180  # điểm
    than = P("<I", 0x08000C00) + P("<I", 32000) + P("<iiii", *[round(x * 2540 / 72) for x in (rong, cao)], 0, 0)
    f = b"\x00\x04" + P("<H", len(than)) + than + P("<HII", 0, 0, 0)
    khung = (f"VERSION 5.00\r\nBegin {FORM} {ten} \r\n   Caption         =   \"ND30\"\r\n"
             f"   ClientHeight    =   {cao * 20}\r\n   ClientLeft      =   45\r\n   ClientTop       =   345\r\n"
             f"   ClientWidth     =   {rong * 20}\r\n   StartUpPosition =   1  'CenterOwner\r\n"
             "End\r\n").encode("ascii")      # không ghi TypeInfoVer: form chưa sửa lần nào, mặc định là 0
    comp = (bytes.fromhex("0100FEFF030A0000FFFFFFFF") + b"\0" * 16
            + b"".join(P("<I", len(s) + 1) + s + b"\0" for s in (b"Microsoft Forms 2.0 Form", b"Embedded Object"))
            + P("<I", 0) + bytes.fromhex("F439B271") + b"\0" * 12)
    return {"f": f, "o": b"", "\x01CompObj": comp, "\x03VBFrame": khung}


def tao(ten, modules):
    """modules: danh sách (tên, "doc" | "bas" | "cls" | "frm", mã nguồn ASCII)."""
    vba = {"_VBA_PROJECT": bytes.fromhex("CC61FFFF000000"), "dir": nen(_dir(ten, modules))}
    cay, pr = {}, [f'ID="{ID}"']
    for t, loai, ma in modules:
        ma = _dau_module(t, loai) + "\r\n".join(ma.strip().splitlines()) + "\r\n"
        vba[t] = nen(ma.encode("ascii"))
        pr += {"doc": [f"Document={t}/&H00000000"], "bas": [f"Module={t}"], "cls": [f"Class={t}"],
               "frm": ["Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}", f"BaseClass={t}"]}[loai]
        if loai == "frm":
            cay[t] = _hop_trong(t)
    pr += [f'Name="{ten}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"', f'CMG="{_ma_hoa(bytes(4))}"',
           f'DPB="{_ma_hoa(bytes(1))}"', f'GC="{_ma_hoa(bytes([255]))}"', "", "[Host Extender Info]",
           "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]"]
    pr += [f"{t}=0, 0, 0, 0, C" + (", 0, 0, 0, 0, C" if loai == "frm" else "") for t, loai, _ in modules]
    wm = b"".join(t.encode() + b"\0" + t.encode("utf-16-le") + b"\0\0" for t, *_ in modules) + b"\0\0"
    return ghi_cfb({**cay, "VBA": vba, "PROJECT": "\r\n".join(pr + [""]).encode("ascii"), "PROJECTwm": wm})
