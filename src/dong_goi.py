"""Đóng gói add-in: python src/dong_goi.py (cần python-docx). Không cần Word.

Ra phat-hanh/ND30.zip gồm ND30.dotm, bộ cài và thư mục ND30-khung.
"""
import io
import re
import sys
import unicodedata
import zipfile
from pathlib import Path

from docx import Document

GOC = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(GOC / "khung"))
import chinh_ta  # noqa: E402
import kiem_tra  # noqa: E402
import phong_cu  # noqa: E402
import tao_khung as tk  # noqa: E402
import vba_bin  # noqa: E402

MODULES = [("ThisDocument", "doc"), ("Chung", "bas"), ("DuLieu", "bas"), ("clsLoi", "cls"), ("clsNut", "cls"), ("clsTheoDoi", "cls"),
           ("frmHop", "frm"), ("KiemTra", "bas"), ("DuongKe", "bas"), ("BoCuc", "bas"), ("SuaChu", "bas"), ("ChuanHoa", "bas"), ("NhanDien", "bas"), ("DonDep", "bas"),
           ("CongCu", "bas"),
           ("PhongCu", "bas"), ("ChinhTa", "bas"), ("TaoMoi", "bas"), ("MauRieng", "bas"), ("LienKet", "bas"), ("HocLuat", "bas"), ("Bia", "bas"), ("ChiaSe", "bas"), ("HopBo", "bas"), ("HopBia", "bas"), ("MauThuan", "bas"), ("HaChu", "bas"), ("BangSo", "bas"), ("XuLy", "bas"), ("ThuMuc", "bas"), ("SoSanh", "bas"), ("GoiY", "bas"), ("GiaoDien", "bas"), ("HopMau", "bas"), ("TuKiem", "bas"), ("Ribbon", "bas")]
HAY_DUNG = {"18-cong-van", "02a-quyet-dinh-truc-tiep", "16-to-trinh", "14-bao-cao", "10-ke-hoach", "07-thong-bao", "15-bien-ban"}
CAN = {"both": 3, "center": 1, "left": 0}
# style -> (tên hiện ra, ô trên tờ giấy)
TEN = dict(
    NoiDung=("Nội dung", "than"), QuocHieu=("Quốc hiệu", "qh"), TieuNgu=("Tiêu ngữ", "qh"),
    CoQuanChuQuan=("Cơ quan chủ quản", "cq"), CoQuanBanHanh=("Cơ quan ban hành", "cq"), DauSao=("Dấu sao", "cq"),
    SoKyHieu=("Số, ký hiệu", "so"), TrichYeuCongVan=("Trích yếu", "trich"), DiaDanh=("Địa danh, ngày tháng", "ngay"),
    TenLoai=("Tên loại", "ten"), TrichYeu=("Trích yếu", "trich"), KemTheo=("Dòng kèm theo", "trich"),
    NamGach=("Gạch dưới trích yếu", "trich"), ThamQuyen=("Thẩm quyền ban hành", "can"), LenhBanHanh=("Lệnh ban hành", "can"),
    CanCu=("Căn cứ", "can"), KinhGui=("Kính gửi", "gui"), KinhTrinh=("Kính trình", "gui"), KinhGuiMuc=("Danh sách kính gửi", "gui"),
    Chuong=("Chương", "than"), TenChuong=("Tên chương", "than"), MucLaMa=("Mục La Mã", "than"), Dieu=("Điều", "than"),
    KhoanTieuDe=("Tiêu đề khoản", "than"), QuyenHan=("Quyền hạn ký", "ky"), ChucVu=("Chức vụ", "ky"), ChuKy=("Chỗ ký", "ky"),
    HoTen=("Họ tên người ký", "ky"), NoiNhan=("Nơi nhận", "nhan"), NoiNhanMuc=("Danh sách nơi nhận", "nhan"),
    XacNhan=("Xác nhận", "nhan"))


def hinh(dang, opt, co):
    """Các ô của tờ giấy thu nhỏ: mã, x, y, rộng, cao theo % khổ giấy."""
    o = [("cq", 14, 7, 27, 4), ("qh", 47, 7, 43, 4)]
    if "khong_so" not in opt:
        o.append(("so", 17, 13, 21, 2.5))
    if "khong_ngay" not in opt:
        o.append(("ngay", 52, 13, 33, 2.5))
    y = 20
    if "cong_van" in opt:
        o.append(("trich", 15, 17, 25, 3))
        y = 24
    elif co["ten_loai"]:
        o.append(("ten", 38, y, 24, 3))
        y += 4
        if "khong_trich_yeu" not in opt:
            o.append(("trich", 30, y, 40, 2.5))
            y += 5
    if co["gui"]:
        o.append(("gui", 33, y, 45, 4))
        y += 7
    if co["can"]:
        o.append(("can", 14, y, 76, 6))
        y += 8
    o.append(("than", 14, y, 76, 74 - y))
    if "bien_ban" in opt or "hai_ben" in opt:
        o += [("ky", 58, 78, 28, 9), ("nhan", 14, 89, 24, 4)]
    elif "khong_ky" not in opt:
        o.append(("ky", 52, 78, 34, 11))
        if "khong_noi_nhan" not in opt:
            o.append(("nhan", 14, 78, 26, 9))
    return ";".join(",".join(map(str, x)) for x in o)


def danh_muc():
    """Mỗi khung một dòng: hệ|file|tên|các ô|hình|mẫu số ký hiệu|căn cứ|hay dùng."""
    for he, ds in ((tk.HANH_CHINH, tk.LOAI_HC), (tk.DANG, tk.loai_dang())):
        dang = he is tk.DANG
        for file, ten, tat, than, _, opt in ds:
            opt = set(opt.split())
            xml = zipfile.ZipFile(GOC / "khung" / he["thu_muc"] / f"{file}.dotx").read("word/document.xml").decode()
            o = sorted(set(re.findall(r'<w:tag w:val="([^"]+)"', xml)))
            kieu = {k for k, _ in than}
            co = dict(ten_loai=bool(ten), gui="KinhGuiMuc" in kieu, can=bool(kieu & {"CanCu", "ThamQuyen", "LenhBanHanh"}))
            if "khong_so" in opt:
                so = ""
            elif dang:
                so = f"Số …-{tat}/{{CQ}}"
            else:
                so = "Số: …/{CQ}-{DV}" if "cong_van" in opt else f"Số: …/{tat}-{{CQ}}"
            ten_hien = {"02a-quyet-dinh-truc-tiep": "Quyết định", "02b-quyet-dinh-ban-hanh-van-ban": "Quyết định ban hành văn bản",
                        "30-van-ban-kem-theo-quyet-dinh": "Văn bản kèm theo quyết định"}.get(
                            file, ten or ("Công văn" if "cong_van" in opt else "Thư công"))
            can = ("Bố cục thân tự chọn, nên so với mẫu của đơn vị." if "tu_chon" in opt else
                   "Theo Hướng dẫn 05-HD/VPTW." if dang else "Theo Nghị định 30/2020/NĐ-CP.")
            yield "|".join((he["ten"], file, ten_hien, f",{','.join(o)},", hinh(dang, opt, co), so, can,
                            "1" if file in HAY_DUNG and not dang else "0"))


def ma_chu(s):
    """Viết sẵn bằng V("...") để NFC lúc đóng gói không ghép mất dấu rời."""
    return 'V("' + re.sub(r"[^\x00-\x7f]", lambda m: f"~{ord(m[0]):04X}", s) + '")'


def phien_ban():
    return re.search(r"^## ([\d.]+)", (GOC / "CHANGELOG.md").read_text(encoding="utf-8"), re.M)[1]


def du_lieu():
    ds = list(danh_muc())
    dong = ["Option Explicit", "' Sinh bởi dong_goi.py từ khung/, không sửa tay", "Public Function DanhMuc() As String",
            "    Dim s As String", f'    s = "{ds[0]}"']
    dong += [f'    s = s & vbLf & "{x}"' for x in ds[1:]]
    dong += ["    DanhMuc = s", "End Function", "", "Public Function PhienBan() As String", f'    PhienBan = "{phien_ban()}"', "End Function", "", "Public Function HinhMacDinh() As String",
             f'    HinhMacDinh = "{hinh(False, set(), dict(ten_loai=1, gui=0, can=0))}"', "End Function", "",
             "Public Function LeCuaHe(ByVal he As String, ByVal ma As String) As String", '    Select Case he & "_" & ma']
    for he in (tk.HANH_CHINH, tk.DANG):
        for (ma, k), mac_dinh in zip((("tren", "top"), ("duoi", "bottom"), ("trai", "left"), ("phai", "right")), he["le"]):
            a, b = kiem_tra.LE[he["ten"]][k]
            dong.append(f'        Case "{he["ten"]}_{ma}": LeCuaHe = "{a}|{b}|{mac_dinh}"')
    dong += ["    End Select", "End Function", "", "Public Function QuyTacCua(ByVal tenStyle As String) As String",
             "    Select Case tenStyle"]
    for he in (tk.HANH_CHINH, tk.DANG):
        for k, s in he["style"].items():
            if k == "SoTrang":
                continue
            c = kiem_tra.CHUAN[he["ten"]].get(k)
            # Style không có trong bảng quy tắc thì chỉ xét phông và cỡ chữ của lời văn
            a, b, dam, ng, can = c if c else ((14, 15) if he is tk.DANG else (13, 14)) + (-1, -1, None)
            if k == "NoiDung":
                dam = ng = -1  # lời văn được đậm, nghiêng từng chỗ
            if k == "KhoanTieuDe" and he is not tk.DANG:
                dam, ng = 1, 0  # Phụ lục I: tiêu đề khoản đứng, đậm
            ten, o = TEN[k]
            if he is tk.DANG and k == "QuocHieu":
                ten = "Tiêu đề Đảng"
            dong.append(f'        Case "{he["ten"]} {k}": QuyTacCua = "{a}|{b}|{dam}|{ng}|{CAN.get(can, -1)}|{s["co"]}|{ten}|{o}"')
    dong.append('        Case Else: If Left$(tenStyle, 5) = "KHAC " Then QuyTacCua = QuyTacBia(Mid$(tenStyle, 6))')
    dong += ["    End Select", "End Function", "", "Public Function DinhDangCua(ByVal tenStyle As String) As String",
             "    Select Case tenStyle"]
    for he in (tk.HANH_CHINH, tk.DANG):
        for k, s in he["style"].items():
            exact = 0 if k in ("NoiNhanMuc", "TrichYeuCongVan", "ChuKy") else he["exactly"] or 0
            so = [s["co"], *(int(c in s["kieu"]) for c in "biuc"), int(s["can"]), s["dau"], s["trai"], s["truoc"], s["sau"],
                  exact, int(k in tk.DI_LIEN)]
            dong.append(f'        Case "{he["ten"]} {k}": DinhDangCua = "{"|".join(map(str, so))}"')
    # Tên loại viết không dấu, để nhận ra dòng QUYẾT ĐỊNH, TỜ TRÌNH... trong file cũ
    ten = sorted({khong_dau(x[1]) for x in [*tk.LOAI_HC, *tk.loai_dang()] if x[1] and "{" not in x[1]})
    dong += ["    End Select", "End Function", "", "Public Function TenCacLoai() As String",
             f'    TenCacLoai = ",{",".join(ten)},"', "End Function"]
    dong += ["", "Public Function VanCho(ByVal dau As String) As String", "    Select Case dau"]
    for d, v in chinh_ta.CHO.items():
        if v is not chinh_ta.VAN:
            dong.append(f'        Case "{d or 0}": VanCho = "{" ".join(filter(None, v))}"')
    dong += [f'        Case Else: VanCho = "{" ".join(chinh_ta.VAN)}"', "    End Select", "End Function", "",
             "Public Function CumNham() As String", "    Dim s As String", '    s = "|"']
    nham = [f"{a}>{b}" for a, b in chinh_ta.NHAM.items()]
    dong += [f'    s = s & "{"|".join(nham[i:i + 8])}|"' for i in range(0, len(nham), 8)]
    dong += ["    CumNham = s", "End Function"]
    for ten_ham, s in (("TcvnTu", phong_cu.TCVN_TU), ("TcvnRa", phong_cu.TCVN_RA), ("VniTu", phong_cu.VNI_TU), ("VniRa", phong_cu.VNI_RA),
                       ("VniDoi", "".join(f"|{a}{b}" for a, b in phong_cu.VNI_DOI.items())),
                       ("VpsTu", phong_cu.VPS_TU), ("VpsRa", phong_cu.VPS_RA), ("VisciiTu", phong_cu.VISCII_TU), ("VisciiRa", phong_cu.VISCII_RA),
                       ("ToHop", "".join(f"|{a}{b}" for a, b in phong_cu.TO_HOP.items()))):
        dong += ["", f"Public Function {ten_ham}() As String", "    Dim s As String"]
        dong += [f'    s = s & "{s[i:i + 80]}"' for i in range(0, len(s), 80)] + [f"    {ten_ham} = s", "End Function"]
    dong += ["", "Public Function MaCuCua(ByVal kieu As String) As String", "    Select Case kieu"]
    mau = "Cộng hòa xã hội chủ nghĩa Việt Nam, nghị quyết số 5"
    dong += [f'        Case "{k}": MaCuCua = {ma_chu(phong_cu.ma_cu(mau, k))}' for k in ("tcvn", "vni", "vps", "viscii", "tohop")]
    dong += ["    End Select", "End Function"]
    for ten_ham, ds_tu in (("TuLap", chinh_ta.LAP), ("TenRieng", chinh_ta.TEN_RIENG), ("TiengSau", chinh_ta.SAU_DUNG)):
        dong += ["", f"Public Function {ten_ham}() As String", f'    {ten_ham} = " {" ".join(ds_tu)} "', "End Function"]
    dong += ["", "Public Function TenVietHoa() As String", "    Dim s As String"]
    dong += [f'    s = s & "|{"|".join(chinh_ta.TEN_HOA[i:i + 8])}"' for i in range(0, len(chinh_ta.TEN_HOA), 8)]
    dong += ["    TenVietHoa = Mid$(s, 2)", "End Function", "", "Public Function LoaiCoSo() As String",
             f'    LoaiCoSo = "{"|".join(chinh_ta.LOAI_CO_SO)}"', "End Function"]
    return "\n".join(dong)


def khong_dau(s):
    return "".join(c for c in unicodedata.normalize("NFD", s.lower().replace("đ", "d")) if not unicodedata.combining(c))


def ascii_hoa(ma, ten):
    """Đổi chuỗi có dấu thành V("...~1EA1..."), bỏ dấu trong ghi chú. VBA chỉ còn ASCII."""
    ra = []
    for so, dong in enumerate(unicodedata.normalize("NFC", ma).splitlines(), 1):
        kq = ""
        for chuoi, ghi_chu, khac in re.findall(r'("(?:[^"]|"")*")|(\'.*)|([^"\']+)', dong):
            if chuoi and not chuoi.isascii():
                if "~" in chuoi or dong.lstrip().startswith(("Const", "Private Const", "Public Const")):
                    raise ValueError(f"{ten}:{so}: chuỗi có dấu không dùng được ở đây")
                chuoi = "V(" + re.sub(r"[^\x00-\x7f]", lambda m: f"~{ord(m[0]):04X}", chuoi) + ")"
            elif ghi_chu:
                ghi_chu = unicodedata.normalize("NFD", ghi_chu.replace("đ", "d").replace("Đ", "D")).encode("ascii", "ignore").decode()
            kq += chuoi + ghi_chu + khac
        if not kq.isascii() or len(kq) > 1000:
            raise ValueError(f"{ten}:{so}: dòng có dấu ngoài chuỗi hoặc quá dài")
        ra.append(kq)
    return "\n".join(ra)


def ma_nguon():
    duoi = {"bas": ".bas", "cls": ".cls", "frm": ".frm.bas"}
    for ten, loai in MODULES:
        ma = ("Option Explicit" if loai == "doc" else du_lieu() if ten == "DuLieu"
              else (GOC / "src" / (ten + duoi[loai])).read_text(encoding="utf-8"))
        yield ten, loai, ascii_hoa(ma, ten)


def dotm():
    d = Document()
    d.core_properties.author = d.core_properties.comments = ""
    d.core_properties.title = "ND30 Add-in"
    goc = io.BytesIO()
    d.save(goc)
    ra = io.BytesIO()
    anh = ("tao", "nhan", "kiem", "chuan", "chinhta", "congcu")
    qh = "http://schemas.openxmlformats.org/"
    with zipfile.ZipFile(goc) as z, zipfile.ZipFile(ra, "w", zipfile.ZIP_DEFLATED) as m:
        def ghi(ten, b):
            m.writestr(zipfile.ZipInfo(ten, (2026, 1, 1, 0, 0, 0)), b, zipfile.ZIP_DEFLATED)
        for n in z.namelist():
            b = z.read(n)
            if n == "[Content_Types].xml":
                b = b.replace(b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                              b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml")
                them = b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                if b'Extension="png"' not in b:
                    them += b'<Default Extension="png" ContentType="image/png"/>'
                b = re.sub(rb"(<Types[^>]*>)", lambda k: k[1] + them, b, count=1)
            elif n == "_rels/.rels":
                b = b.replace(b"</Relationships>", b'<Relationship Id="rIdUi" Type="http://schemas.microsoft.com/office/2007/'
                              b'relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')
            elif n == "word/_rels/document.xml.rels":
                b = b.replace(b"</Relationships>", b'<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/'
                              b'relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
            ghi(n, b)
        ghi("word/vbaProject.bin", vba_bin.tao("ND30", list(ma_nguon())))
        ghi("customUI/customUI14.xml", (GOC / "src/ribbon.xml").read_bytes())
        ghi("customUI/_rels/customUI14.xml.rels", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{qh}'
            'package/2006/relationships">' + "".join(f'<Relationship Id="{a}" Type="{qh}officeDocument/2006/relationships/image" '
                                                     f'Target="images/{a}.png"/>' for a in anh) + "</Relationships>")
        for a in anh:
            ghi(f"customUI/images/{a}.png", (GOC / f"src/anh/{a}.png").read_bytes())
    return ra.getvalue()


def main():
    ra = GOC / "phat-hanh"
    ra.mkdir(exist_ok=True)
    with zipfile.ZipFile(ra / "ND30.zip", "w", zipfile.ZIP_DEFLATED) as z:
        def ghi(ten, b):
            z.writestr(zipfile.ZipInfo(ten, (2026, 1, 1, 0, 0, 0)), b, zipfile.ZIP_DEFLATED)
        ghi("ND30.dotm", dotm())
        for f in ("Cai-dat-ND30.cmd", "Go-cai-dat-ND30.cmd"):
            cmd = (GOC / "src" / f).read_text(encoding="ascii").replace('"0.0.0"', f'"{phien_ban()}"')
            ghi(f, cmd.replace("\n", "\r\n").encode("ascii"))      # cmd cần ASCII và xuống dòng CRLF
        ghi("ND30-khung/rieng/DOC-TRUOC.txt", "Chép khung .dotx riêng của đơn vị vào đây, tên file không dấu, "
            "ví dụ giay-moi-hop.dotx. Mở lại cửa sổ Tạo văn bản là thấy.\r\n".encode("utf-8-sig"))
        khung = sorted((GOC / "khung").glob("*/*.dotx"))
        for f in khung:
            ghi(f"ND30-khung/ND30-{f.parent.name}-{f.name}", f.read_bytes())
    print(f"Đã đóng gói {len(khung)} khung vào {ra / 'ND30.zip'}")


if __name__ == "__main__":
    main()
