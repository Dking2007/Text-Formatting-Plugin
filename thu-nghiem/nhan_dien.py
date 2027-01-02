"""Thử phần đoán loại của src/NhanDien.bas và phần viết lại chữ của src/SuaChu.bas bằng cscript, không cần Word:
python -X utf8 thu-nghiem/nhan_dien.py [file.docx ...]
Có tên file thì in loại của từng đoạn trong file đó."""
import pathlib, random, re, subprocess, sys, tempfile

GOC = pathlib.Path(__file__).resolve().parent.parent
sys.path[:0] = [str(GOC / "src"), str(GOC / "khung")]
import dong_goi

# (chữ, cột trong bảng, loại). Cột 0 là ngoài bảng.
QD = [("UBND TỈNH MẪU", 1, "CoQuanBanHanh"), ("SỞ VĂN THƯ MẪU", 1, "CoQuanBanHanh"), ("Số: 05/QĐ-SVT", 1, "SoKyHieu"),
      ("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 2, "QuocHieu"), ("Độc lập - Tự do - Hạnh phúc", 2, "TieuNgu"), ("Hà Nội, ngày 05 tháng 02 năm 2026", 2, "DiaDanh"),
      ("", 0, "-"), ("QUYẾT ĐỊNH", 0, "TenLoai"), ("Về việc ban hành kế hoạch mua sắm năm 2026", 0, "TrichYeu"), ("GIÁM ĐỐC SỞ VĂN THƯ MẪU", 0, "ThamQuyen"),
      ("Căn cứ Luật Tổ chức chính quyền địa phương;", 0, "CanCu"), ("Theo đề nghị của Trưởng phòng Hành chính.", 0, "CanCu"), ("QUYẾT ĐỊNH:", 0, "LenhBanHanh"),
      ("Điều 1. Ban hành kèm theo Quyết định này Kế hoạch mua sắm.", 0, "NoiDung"), ("Quyết định có hiệu lực kể từ ngày ký.", 0, "NoiDung"),
      ("Nơi nhận:", 1, "NoiNhan"), ("- Như Điều 3;", 1, "NoiNhanMuc"), ("- Lưu: VT.", 1, "NoiNhanMuc"),
      ("KT. GIÁM ĐỐC", 2, "ChucVu"), ("PHÓ GIÁM ĐỐC", 2, "ChucVu"), ("", 2, "-"), ("Nguyễn Văn Mẫu", 2, "HoTen")]
CV = [("CÔNG TY BÁNH KẸO MẪU", 1, "CoQuanBanHanh"), ("Số: 12/CTM-TCHC", 1, "SoKyHieu"), ("V/v mời họp", 1, "TrichYeuCongVan"), *QD[3:7],
      ("Kính gửi: Các phòng, đơn vị", 0, "KinhGui"), ("Công ty mời các đơn vị dự họp.", 0, "NoiDung"), *QD[15:]]
SAI = [("Ubnd tỉnh mẫu", 1, "CoQuanBanHanh"), ("Sở Văn thư Mẫu", 1, "CoQuanBanHanh"), ("Số : 5 / qđ-svt", 1, "SoKyHieu"), ("Cộng hoà xã hội chủ nghĩa việt nam", 2, "QuocHieu"),
       ("ĐỘC LẬP – TỰ DO – HẠNH PHÚC", 2, "TieuNgu"), ("hà nội, ngày 5 tháng 2 năm 2026", 2, "DiaDanh"), ("Quyết định", 0, "TenLoai"),
       ("V/v ban hành kế hoạch mua sắm trang thiết bị văn phòng năm 2026.", 0, "TrichYeu"), ("giám đốc sở văn thư mẫu", 0, "ThamQuyen"),
       ("Căn cứ Nghị định số 30/2020/NĐ-CP ngày 5 tháng 3 năm 2020 của chính phủ", 0, "CanCu"), ("    Căn cứ  luật Tổ chức chính quyền địa phương.", 0, "CanCu"),
       ("- Theo đề nghị của trưởng phòng Hành chính ,", 0, "CanCu"), ("Quyết định :", 0, "LenhBanHanh"), ("Điều 1 : Ban hành kèm theo Quyết định này Kế hoạch.", 0, "NoiDung"),
       ("NƠI NHẬN", 1, "NoiNhan"), ("Như điều 3", 1, "NoiNhanMuc"), ("+ UBND tỉnh (để báo cáo) ;", 1, "NoiNhanMuc"), ("Tm. Ban giám đốc", 2, "ChucVu"), ("phó giám đốc", 2, "ChucVu"),
       ("", 2, "-"), ("NGUYỄN VĂN MẪU", 2, "HoTen")]
# Trông giống thành phần khác nhưng không phải
BAY = [[*CV[:2], ("V/v triển khai thực hiện Nghị định", 1, "TrichYeuCongVan"), ("số 30/2020/NĐ-CP ngày 05/3/2020", 1, "TrichYeuCongVan"), ("của Chính phủ", 1, "TrichYeuCongVan"), *CV[3:]],
       [*QD[:6], ("Quyết định", 0, "TenLoai"), ("Về việc bổ nhiệm cán bộ", 0, "TrichYeu"), ("Bổ nhiệm ông Nguyễn Văn Mẫu giữ chức vụ", 0, ""), ("Căn cứ Luật Cán bộ;", 0, "CanCu"), *QD[12:]],
       [*QD[:6], ("BÁO CÁO", 0, "TenLoai"), ("Kết quả công tác năm 2026", 0, "TrichYeu"), ("Sở báo cáo kết quả như sau:", 0, "NoiDung"), ("Phòng Hành chính", 1, "-"), ("Báo cáo", 0, "NoiDung"), *QD[15:]],
       [("Phòng Hành chính", 1, ""), ("Trưởng phòng", 2, ""), ("Giám đốc giao Phòng Hành chính thực hiện.", 0, "NoiDung"), ("Quyết định", 0, "NoiDung")],
       [*CV[:9], ("Nơi nhận:", 1, "NoiNhan"), ("- Lưu: VT.", 1, "NoiNhanMuc"), ("trưởng phòng", 2, "ChucVu"), ("", 2, "-"), ("Trương Phong", 2, "HoTen")],
       [("ubnd xã mẫu", 1, "CoQuanBanHanh"), ("Số:     /tb-ubnd", 1, "SoKyHieu"), *QD[3:6], ("Thông báo", 0, "TenLoai"), ("về việc nghỉ lễ", 0, "TrichYeu"), ("Ủy ban nhân dân xã thông báo như sau:", 0, "NoiDung")],
       [*QD[:6], ("KẾ HOẠCH", 0, "TenLoai"), ("Công tác năm 2027", 0, "TrichYeu"), ("Căn cứ Luật Lưu trữ;", 0, "CanCu"), ("Căn cứ Nghị định số 30/2020/NĐ-CP.", 0, "CanCu"), ("Sở xây dựng kế hoạch như sau:", 0, "NoiDung")],
       [*QD[:6], ("KẾ HOẠCH", 0, "TenLoai"), ("Căn cứ tình hình thực tế, Sở xây dựng kế hoạch như sau:", 0, "NoiDung"), ("Phòng Hành chính", 1, "-"), ("Thư ký", 2, "-")]]
# Căn lề lung tung, đề mục gõ mỗi chỗ một kiểu: (chữ, căn giữa, đậm, loại)
LECH = [*((s, c, True, False, l) for s, c, l in QD[:6]), ("Báo cáo", 0, False, False, "TenLoai"), ("KẾT QUẢ HOẠT ĐỘNG VĂN HÓA NĂM 2026.", 0, False, False, "TrichYeu"),
        ("Kính gửi: Ủy ban nhân dân xã Mẫu.", 0, False, False, "KinhGui"), ("Trung tâm báo cáo kết quả như sau:", 0, False, False, "NoiDung"),
        ("I/ kết quả đạt được", 0, True, True, "MucLaMa"), ("2) Hoạt động thể thao", 0, False, True, "KhoanTieuDe"), ("3- Hoạt động khác", 0, True, False, "KhoanTieuDe"),
        ("Thư viện xã phục vụ 3.200 lượt bạn đọc, bổ sung 450 đầu sách mới trong năm.", 0, True, False, "NoiDung"), ("Trung tâm nêu một số việc như sau:", 0, True, False, "NoiDung"), ("* Lớp năng khiếu: 5 lớp", 0, True, False, "NoiDung"), ("• Sân bãi", 0, True, False, "NoiDung"), ("- 2 -", 0, True, False, ""), ("Ảnh 1: Lễ khai mạc", 0, True, False, ""),
        ("12 - 15 người tham gia mỗi buổi", 0, False, True, "NoiDung"), ("III: Phương hướng năm 2027", 0, True, False, "MucLaMa"), ("I. Mục này là một câu dài có dấu chấm.", 0, False, False, "")]
CHU = [("chua_hoa", "Ubnd tỉnh mẫu", "UBND TỈNH MẪU"), ("chua_hoa", "Quyết định :", "QUYẾT ĐỊNH:"), ("chua_hoa", "SỞ NỘI VỤ", ""), ("chua_hoa", "[Tên cơ quan]", ""),
       ("so_hoa", "Số: 05/qđ-svt", "Số: 05/QĐ-SVT"), ("so_hoa", "Số: 05/TTr-SVT", ""), ("so_hoa", "Số: 7/ttr-ubnd", "Số: 7/TTr-UBND"), ("so_hoa", "Số: 30/2020/NĐ-CP", ""), ("so_hoa", "Số: 30/QĐ-TTg", ""), ("so_hoa", "Số 12-nq/tu", "Số 12-NQ/TU"),
       ("trich_yeu", "V/v ban hành kế hoạch.", "Về việc ban hành kế hoạch"), ("trich_yeu", "Về việc ban hành kế hoạch", ""), ("trich_yeu", "[Trích yếu]", ""),
       ("nhan_de", "NƠI NHẬN", "Nơi nhận:"), ("nhan_de", "Nơi nhận:", ""), ("nhan_gach", "Như điều 3", "- Như điều 3"), ("nhan_gach", "+ UBND tỉnh;", "- UBND tỉnh;"), ("nhan_gach", "* Các huyện.", "- Các huyện."),
       ("nhan_gach", "- Lưu: VT.", ""), ("can_cu_gach", "- Theo đề nghị của Trưởng phòng;", "Theo đề nghị của Trưởng phòng;"), ("can_cu_gach", "Căn cứ Luật;", ""),
       ("dieu_cham", "Điều 1 : Phạm vi", "Điều 1. Phạm vi"), ("dieu_cham", "Điều 12: Phạm vi", "Điều 12. Phạm vi"), ("dieu_cham", "Điều 2 . Phạm vi", "Điều 2. Phạm vi"), ("dieu_cham", "Điều 1. Phạm vi: chung", ""),
       ("dieu_cham", "Điều 5 Nghị định này quy định: ba việc", ""), ("dau_khoan", "1) Văn phòng", "1. Văn phòng"), ("dau_khoan", "b, Ngành văn thư", "b) Ngành văn thư"), ("dau_khoan", "a) Ngành", ""), ("dau_khoan", "1, 2 và 3", ""),
       ("can_cu", "Căn cứ Luật Lưu trữ.", "Căn cứ Luật Lưu trữ;"), ("can_cu_luat", "Căn cứ luật Lưu trữ;", "Căn cứ Luật Lưu trữ;"), ("can_cu_luat", "Căn cứ Luật Lưu trữ;", ""), ("can_cu_luat", "Căn cứ nghị định số 30;", "Căn cứ Nghị định số 30;"),
       ("dau_muc", "I/ Kết quả", "I. Kết quả"), ("dau_muc", "2) Thể thao", "2. Thể thao"), ("dau_muc", "1. Văn hóa", ""), ("dau_diem", "a. Tổ chức", "a) Tổ chức"), ("dau_diem", "c/ Mở thêm", "c) Mở thêm"), ("dau_diem", "b) Tiếp tục", ""),
       ("ky_cham", "KT.GIÁM ĐỐC", "KT. GIÁM ĐỐC"), ("ky_cham", "TUQ GIÁM ĐỐC", "TUQ. GIÁM ĐỐC"), ("luu_vt", "- Lưu: vt.", "- Lưu: VT."), ("luu_vt", "- Lưu: Vt, vp.", "- Lưu: VT, vp."), ("luu_vt", "- Lưu: VT, TCHC.", ""),
       ("gach_dau", "* Lớp năng khiếu", "- Lớp năng khiếu"), ("gach_dau", "•\tSân bãi", "- Sân bãi"), ("bang_ten", "BẢNG 1: kết quả", "Bảng 1: Kết quả"), ("o_hoa", "nội dung", "Nội dung"), ("o_hoa", "Stt", "STT"),
       ("o_stt", "2.", "2"), ("o_stt", "04", "4"), ("o_so", "3000", "3.000"), ("o_so", "1250000", "1.250.000")]

PHU = '''
Function IIf(a, b, c)
    If a Then IIf = b Else IIf = c
End Function
Function KhongDau(s)
    Dim i, j, c, kq
    s = LCase(s)
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        j = InStr(1, "CO", c, 0)
        If j > 0 Then c = Mid("GOC", j, 1)
        kq = kq & c
    Next
    KhongDau = kq
End Function
Dim khoMau
Set khoMau = CreateObject("Scripting.Dictionary")
Function Thich(s, m)
    Dim r, i, c, kq, ngoac
    If khoMau.Exists(m) Then
        Thich = khoMau(m).Test(s)
        Exit Function
    End If
    For i = 1 To Len(m)
        c = Mid(m, i, 1)
        If ngoac Then
            If c = "!" And Mid(m, i - 1, 1) = "[" Then c = "^"
            If c = "]" Then ngoac = False
        ElseIf c = "[" Then
            ngoac = True
        ElseIf c = "*" Then
            c = "[\\s\\S]*"
        ElseIf c = "?" Then
            c = "[\\s\\S]"
        ElseIf c = "#" Then
            c = "\\d"
        ElseIf InStr(1, ".()/+|$^{}\\", c, 0) > 0 Then
            c = "\\" & c
        End If
        kq = kq & c
    Next
    Set r = New RegExp
    r.Pattern = "^" & kq & "$"
    khoMau.Add m, r
    Thich = r.Test(s)
End Function
'''
CO = "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
KD = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd"


def ham(ma, *ten):
    return "\n".join(re.search(rf"(?ms)^(Public|Private) Function {t}\(.*?^End Function", ma)[0] for t in ten)


def ma_nguon(nd=None):
    nd = nd or (GOC / "src/NhanDien.bas").read_text("utf-8")
    sc = (GOC / "src/SuaChu.bas").read_text("utf-8")
    dl = dong_goi.du_lieu()
    dl = dl if isinstance(dl, str) else "\n".join(dl)
    ma = nd.split("' ---------- Áp vào văn bản")[0].replace("Option Explicit", "")
    ma += "\n" + "\n".join((ham(sc, "ChuDung", "KyDinh", "GonSo", "DiaDanhHoa", "KinhGuiDung", "BoHocVi", "KyHieuHoa", "BoDuoi", "Them0"), ham(dl, "TenCacLoai")))
    ma = re.sub(r" As (New )?(String|Long|Double|Boolean|Variant)\b", "", ma).replace(" _\n", " ")
    ma = re.sub(r"\b(Mid|Left|Right|LCase|UCase|Trim|RTrim|LTrim|Chr|String)\$", r"\1", ma)
    ma = re.sub(r'([A-Za-z_]\w*(?:\((?:[^()"]|"[^"]*"|\((?:[^()"]|"[^"]*")*\))*\))?) Like ("[^"]*")', r"Thich(\1, \2)", ma)
    assert " Like " not in re.sub(r"(?m)'.*$", "", ma), re.findall(r".* Like .*", ma)[:3]
    return PHU.replace('"CO"', f'"{CO}"').replace('"GOC"', f'"{KD}"') + ma


def chay(bai, chu=(), nd=None):
    """bai: mỗi bài là danh sách (chữ, cột, căn giữa, đậm). Trả về loại từng đoạn và chữ viết lại."""
    q = lambda s: '"' + s.replace('"', '""').replace("\n", " ").replace("\x0b", " ").replace("\t", '" & vbTab & "') + '"'
    khong = lambda s: "".join(KD[CO.index(c)] if c in CO else c for c in s.lower())
    ra = [ma_nguon(nd), "Dim f, kq, l"]
    for b in bai:
        gon = [re.sub(r"\s+", " ", khong(x[0])).strip().replace(" :", ":") for x in b]
        lenh = any(g in ("quyet dinh:", "quyet nghi:") for g in gon)
        he = "DANG" if "dang cong san viet nam" in gon else "ND30"
        if nd is None or "coQH" in nd:
            ra.append(f"coQH = {any('cong hoa xa hoi chu nghia viet nam' in g or g == 'dang cong san viet nam' for g in gon)}")
        ra.append(f'BatDauDoan {lenh}\nkq = kq & "@"')
        for s, cot, giua, dam in b:
            ra.append(f'l = DoanLoai({q(s)}, "{he}", {cot}, {giua}, {dam})\nGhiNhan l, {cot}\nkq = kq & l & "|"')
    ra += ['kq = kq & "@"', *(f'kq = kq & ChuDung("ND30", "{a}", {q(s)}) & "|"' for a, s, _ in chu)]
    ra.append('Set f = CreateObject("Scripting.FileSystemObject").CreateTextFile(WScript.Arguments(0), True, True)\nf.Write kq\nf.Close')
    with tempfile.TemporaryDirectory() as t:
        x, y = pathlib.Path(t, "a.vbs"), pathlib.Path(t, "b.txt")
        x.write_text("\n".join(ra), "utf-16")
        r = subprocess.run(["cscript", "//nologo", str(x), str(y)], capture_output=True, timeout=90)
        if r.returncode or not y.exists():
            sys.exit(r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace"))
        kq = [k.split("|")[:-1] for k in y.read_text("utf-16").split("@")[1:]]
    return kq[:-1], kq[-1]


def doc_file(f):
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    d, ra = docx.Document(f), []
    def them(p, cot):
        ra.append((p.text, cot, p.alignment == 1, bool(p.runs) and all(r.bold for r in p.runs if r.text.strip())))
    for e in d.element.body:
        if e.tag.endswith("}p"):
            them(Paragraph(e, d), 0)
        elif e.tag.endswith("}tbl"):
            for h in Table(e, d).rows:
                for i, c in enumerate(h.cells):
                    for p in c.paragraphs:
                        them(p, i + 1)
    return ra


def doi_kieu(b, r):
    """Cùng văn bản nhưng người gõ viết hoa, căn lề, in đậm lung tung. Họ tên thì giữ, vì chữ thường không phải tên."""
    ra = []
    for s, cot, l in b:
        if l in ("CoQuanBanHanh", "TenLoai", "ThamQuyen", "LenhBanHanh", "ChucVu", "QuocHieu", "NoiNhan"):
            s = r.choice((s, s.lower(), s.capitalize(), s.title()))
        ra.append((s, cot, r.random() < .5, r.random() < .5 and l != "NoiDung"))
    return ra


if __name__ == "__main__":
    if sys.argv[1:]:
        for f in sys.argv[1:]:
            b = doc_file(f)
            for (s, cot, *_), l in zip(b, chay([b])[0][0]):
                if s.strip():
                    print(f"{l or '?':16} {cot} {s[:90]}")
        sys.exit()
    r = random.Random(30)
    mau = [QD, CV, SAI, *BAY] + [r.choice((QD, CV)) for _ in range(120)]
    bai = [[(s, c, l not in ("NoiDung", ""), False) for s, c, l in b] for b in mau[:3 + len(BAY)]] + [doi_kieu(b, r) for b in mau[3 + len(BAY):]]
    loai, chu = chay(bai, CHU)
    sai = 0
    for x, a in zip(LECH, chay([[x[:4] for x in LECH]])[0][0]):
        if a != x[4]:
            sai += 1
            print("SAI", x, "ra", repr(a))
    for b, k, m in zip(bai, loai, mau):
        for x, a, y in zip(b, k, m):
            # đoạn lời văn căn giữa thì tool không đoán, để người dùng gắn
            if a != y[2] and not (y[2] == "NoiDung" and a == "" and x[2]):
                sai += 1
                if sai < 25:
                    print("SAI", x, "ra", repr(a), "phải là", repr(y[2]))
    for (ma, s, d), a in zip(CHU, chu):
        if a != d:
            sai += 1
            print("SAI", ma, repr(s), "ra", repr(a), "phải là", repr(d))
    n = sum(map(len, mau)) + len(CHU) + len(LECH)
    print(f"{n - sai}/{n} ca đạt")
    sys.exit(sai > 0)
