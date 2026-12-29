"""Sinh toàn bộ khung .dotx. Chạy: python khung/tao_khung.py (cần python-docx).

Trong lời văn: {nhan|chữ gợi ý} là ô điền, **chữ** là đậm, § là dấu kết thúc nội dung.
"""
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as CAN, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

GOC = Path(__file__).parent
FONT = "Times New Roman"
KIEU_DOTX = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
G, D, T = CAN.CENTER, CAN.JUSTIFY, CAN.LEFT
DI_LIEN = ("Chuong", "TenChuong", "MucLaMa", "Dieu", "KhoanTieuDe", "KinhGui", "KinhTrinh", "TenLoai", "LenhBanHanh")


def st(can, co, kieu="", dau=0, trai=0, truoc=0, sau=0):
    """kieu: b đậm, i nghiêng, u gạch chân, c in hoa. dau, trai tính bằng mm; truoc, sau bằng pt."""
    return dict(can=can, co=co, kieu=kieu, dau=dau, trai=trai, truoc=truoc, sau=sau)


HANH_CHINH = dict(
    ten="ND30", thu_muc="hanh-chinh", le=(20, 20, 30, 20), cot=(62, 98), het="./.", exactly=None, so_trang=14,
    style=dict(
        NoiDung=st(D, 14, dau=12.7, sau=6),
        QuocHieu=st(G, 13, "b"), TieuNgu=st(G, 14, "b"),
        CoQuanChuQuan=st(G, 13, "c"), CoQuanBanHanh=st(G, 13, "bc"),
        SoKyHieu=st(G, 13, truoc=6), TrichYeuCongVan=st(G, 13, truoc=6), DiaDanh=st(G, 14, "i", truoc=6),
        TenLoai=st(G, 14, "bc", truoc=24), TrichYeu=st(G, 14, "b"), KemTheo=st(G, 14, "i"),
        ThamQuyen=st(G, 14, "bc", truoc=18, sau=6), LenhBanHanh=st(G, 14, "b", truoc=12, sau=6),
        CanCu=st(D, 14, "i", dau=12.7, sau=6),
        KinhGui=st(T, 14, trai=40, truoc=24, sau=6), KinhGuiMuc=st(T, 14, trai=60.6, dau=-3, sau=6),
        Chuong=st(G, 14, "b", truoc=6), TenChuong=st(G, 14, "bc", sau=6),
        MucLaMa=st(D, 14, "bc", dau=12.7, sau=6), Dieu=st(D, 14, "b", dau=12.7, sau=6),
        KhoanTieuDe=st(D, 14, "b", dau=12.7, sau=6),
        QuyenHan=st(G, 14, "bc"), ChucVu=st(G, 14, "bc"), ChuKy=st(G, 14, truoc=24, sau=24), HoTen=st(G, 14, "b"),
        NoiNhan=st(T, 12, "bi"), NoiNhanMuc=st(T, 11), XacNhan=st(G, 13, "i", truoc=12),
        SoTrang=st(G, 14),
    ),
)
DANG = dict(
    ten="DANG", thu_muc="dang", le=(20, 20, 30, 15), cot=(80, 85), het=".", exactly=18, so_trang=14,
    style=dict(
        NoiDung=st(D, 14, dau=10, sau=6),
        QuocHieu=st(G, 15, "bc"),
        CoQuanChuQuan=st(G, 14, "c"), CoQuanBanHanh=st(G, 14, "bc"), DauSao=st(G, 14),
        SoKyHieu=st(G, 14), TrichYeuCongVan=st(G, 12, "i"), DiaDanh=st(G, 14, "i"),
        TenLoai=st(G, 16, "bc", truoc=18), TrichYeu=st(G, 14, "b"), NamGach=st(G, 14, sau=12),
        CanCu=st(D, 14, dau=10, sau=6), LenhBanHanh=st(G, 14, "b", truoc=12, sau=6),
        KinhGui=st(T, 14, "i", trai=40, truoc=18, sau=6), KinhTrinh=st(T, 14, "i", trai=37, truoc=18, sau=6), KinhGuiMuc=st(T, 14, trai=60.4, dau=-3, sau=6),
        Chuong=st(G, 14, "b", truoc=6), TenChuong=st(G, 14, "bc", sau=6),
        MucLaMa=st(D, 14, "bc", dau=10, sau=6), Dieu=st(D, 14, "b", dau=10, sau=6),
        KhoanTieuDe=st(D, 14, "b", dau=10, sau=6),
        QuyenHan=st(G, 14, "bc"), ChucVu=st(G, 14, "c"), ChuKy=st(G, 14, truoc=24, sau=24), HoTen=st(G, 14, "b"),
        NoiNhan=st(T, 14, "u"), NoiNhanMuc=st(T, 12), XacNhan=st(G, 14, "i", truoc=12),
        SoTrang=st(G, 14),
    ),
)

# ---------- Lời văn phần thân ----------
KET = ("NoiDung", "{doan_cuoi|[Đoạn kết thúc]}§")
DOAN = [("NoiDung", "{noi_dung|[Nội dung. Bấm Enter để thêm đoạn]}"), KET]
MUC = [
    ("NoiDung", "{mo_dau|[Đoạn mở đầu, căn cứ, lý do]}"),
    ("MucLaMa", "I. {ten_muc_1|[TIÊU ĐỀ MỤC]}"),
    ("KhoanTieuDe", "1. {ten_khoan_1|[Tiêu đề khoản]}"),
    ("NoiDung", "{noi_dung|[Nội dung]}"),
    ("NoiDung", "a) {diem_a|[Nội dung điểm]}"),
    ("NoiDung", "b) {diem_b|[Nội dung điểm]}"),
    ("MucLaMa", "II. {ten_muc_2|[TIÊU ĐỀ MỤC]}"),
    KET,
]
CHUONG = [
    ("Chuong", "Chương I"), ("TenChuong", "QUY ĐỊNH CHUNG"),
    ("Dieu", "Điều 1. {ten_dieu_1|[Tên điều]}"),
    ("NoiDung", "1. {khoan_1|[Nội dung khoản]}"),
    ("NoiDung", "a) {diem_a|[Nội dung điểm]}"),
    ("Dieu", "Điều 2. {ten_dieu_2|[Tên điều]}"),
    ("NoiDung", "{noi_dung|[Nội dung]}"),
    ("Chuong", "Chương II"), ("TenChuong", "{ten_chuong_2|[TÊN CHƯƠNG]}"),
    ("Dieu", "Điều 3. {ten_dieu_3|[Tên điều]}"),
    KET,
]
KINH_GUI = [("KinhGui", "Kính gửi:"), ("KinhGuiMuc", "- {kinh_gui_1|[Nơi nhận 1]};"),
            ("KinhGuiMuc", "- {kinh_gui_2|[Nơi nhận 2]}.")]
KINH_TRINH = [("KinhTrinh", "Kính trình:"), ("KinhGuiMuc", "- {kinh_trinh_1|[Nơi nhận 1]};"),
              ("KinhGuiMuc", "- {kinh_trinh_2|[Nơi nhận 2]}.")]
CAN_CU = [("CanCu", "Căn cứ {can_cu_1|[Tên văn bản, số, ngày, cơ quan ban hành, trích yếu]};"),
          ("CanCu", "Căn cứ {can_cu_2|[Văn bản tiếp theo]};")]
DE_NGHI = [("CanCu", "Theo đề nghị của {de_nghi_cua|[chức vụ người đứng đầu đơn vị trình]}.")]
THAM_QUYEN = [("ThamQuyen", "{tham_quyen|[THẨM QUYỀN BAN HÀNH]}")]


def dieu(dau):
    return [("NoiDung", f"**Điều 1.** {dau}{{dieu_1|[Nội dung]}}"),
            ("NoiDung", "**Điều 2.** {dieu_2|[Hiệu lực, trách nhiệm thi hành]}"),
            ("NoiDung", "**Điều 3.** {dieu_3|[Các cơ quan, cá nhân chịu trách nhiệm thi hành Quyết định này]}§")]


QD_TRUC_TIEP = THAM_QUYEN + CAN_CU + DE_NGHI + [("LenhBanHanh", "QUYẾT ĐỊNH:")] + dieu("")
QD_GIAN_TIEP = THAM_QUYEN + CAN_CU + DE_NGHI + [("LenhBanHanh", "QUYẾT ĐỊNH:")] + dieu(
    "Ban hành kèm theo Quyết định này ")
NGHI_QUYET = THAM_QUYEN + [
    CAN_CU[0], ("CanCu", "Căn cứ {can_cu_2|[Văn bản tiếp theo]}."),
    ("LenhBanHanh", "QUYẾT NGHỊ:")] + DOAN
CONG_DIEN = [("KinhGui", "{co_quan_dien|[Cơ quan hoặc chức danh người đứng đầu]} điện:"),
             ("KinhGuiMuc", "- {noi_nhan_dien_1|[Nơi nhận điện 1]};"),
             ("KinhGuiMuc", "- {noi_nhan_dien_2|[Nơi nhận điện 2]}.")] + DOAN
GIAY_MOI = [
    ("NoiDung", "{co_quan_moi|[Cơ quan, tổ chức]} trân trọng kính mời: {nguoi_duoc_moi|[Tên cơ quan hoặc họ tên, chức vụ, đơn vị]}"),
    ("NoiDung", "Tới dự {ten_cuoc_hop|[tên cuộc họp, hội nghị, hội thảo]}"),
    ("NoiDung", "Chủ trì: {chu_tri|[Họ tên, chức vụ]}"),
    ("NoiDung", "Thời gian: {thoi_gian|[Giờ, ngày, tháng, năm]}"),
    ("NoiDung", "Địa điểm: {dia_diem|[Địa điểm]}"),
    ("NoiDung", "{luu_y|[Các vấn đề cần lưu ý]}§")]
GIAY_GIOI_THIEU = [
    ("NoiDung", "{co_quan_gioi_thieu|[Cơ quan, tổ chức]} trân trọng giới thiệu:"),
    ("NoiDung", "Ông (bà) {ho_ten|[Họ và tên]}"),
    ("NoiDung", "Chức vụ: {chuc_vu|[Chức vụ, đơn vị công tác]}"),
    ("NoiDung", "Được cử đến: {noi_den|[Tên cơ quan, tổ chức]}"),
    ("NoiDung", "Về việc: {ve_viec|[Nội dung công việc]}"),
    ("NoiDung", "Đề nghị Quý cơ quan tạo điều kiện để ông (bà) có tên ở trên hoàn thành nhiệm vụ."),
    ("NoiDung", "Giấy này có giá trị đến hết ngày {het_han|[ngày, tháng, năm]}§")]
GIAY_NGHI_PHEP = [
    ("NoiDung", "Xét Đơn đề nghị nghỉ phép ngày {ngay_don|[ngày, tháng, năm]} của ông (bà) {nguoi_xin|[Họ và tên]}, {co_quan_cap|[cơ quan, tổ chức]} cấp cho:"),
    ("NoiDung", "Ông (bà): {ho_ten|[Họ và tên]}"),
    ("NoiDung", "Chức vụ: {chuc_vu|[Chức vụ, đơn vị công tác]}"),
    ("NoiDung", "Được nghỉ phép trong thời gian {so_ngay|[số ngày]} kể từ ngày {tu_ngay|[ngày bắt đầu]} đến hết ngày {den_ngay|[ngày kết thúc]} tại {noi_nghi|[nơi nghỉ phép]}."),
    ("NoiDung", "Số ngày nghỉ phép nêu trên được tính vào thời gian {cach_tinh|[nghỉ hằng năm, nghỉ không hưởng lương...]}§")]
BIEN_BAN = [
    ("NoiDung", "Thời gian bắt đầu: {bat_dau|[Giờ, ngày, tháng, năm]}"),
    ("NoiDung", "Địa điểm: {dia_diem|[Địa điểm]}"),
    ("NoiDung", "Thành phần tham dự: {thanh_phan|[Họ tên, chức vụ]}"),
    ("NoiDung", "Chủ trì (chủ tọa): {chu_tri|[Họ tên, chức vụ]}"),
    ("NoiDung", "Thư ký (người ghi biên bản): {thu_ky|[Họ tên, chức vụ]}"),
    ("NoiDung", "Nội dung (theo diễn biến cuộc họp/hội nghị/hội thảo):"),
    ("NoiDung", "{noi_dung|[Diễn biến, ý kiến, kết luận]}"),
    ("NoiDung", "Cuộc họp (hội nghị, hội thảo) kết thúc vào {ket_thuc|[giờ, ngày, tháng, năm]}§")]


def hai_ben(viec):
    ben = lambda k: [("KhoanTieuDe", f"BÊN {k}: {{ben_{k.lower()}|[Tên cơ quan, tổ chức, cá nhân]}}"),
                     ("NoiDung", f"Địa chỉ: {{dia_chi_{k.lower()}|[Địa chỉ]}}"),
                     ("NoiDung", f"Đại diện: {{dai_dien_{k.lower()}|[Họ tên, chức vụ]}}")]
    return CAN_CU[:1] + [("CanCu", "Căn cứ {can_cu_2|[Nhu cầu và khả năng của hai bên]}."),
        ("NoiDung", "Hôm nay, {ngay_ky|[ngày, tháng, năm]}, tại {noi_ky|[địa điểm]}, chúng tôi gồm:"),
        *ben("A"), *ben("B"), ("NoiDung", f"Hai bên thống nhất {viec} với các nội dung sau:"),
        ("Dieu", "Điều 1. {ten_dieu_1|[Tên điều]}"), ("NoiDung", "{noi_dung|[Nội dung]}"),
        ("Dieu", "Điều 2. {ten_dieu_2|[Hiệu lực]}"), KET]


# ---------- Danh mục ----------
# (tên file, tên loại, viết tắt, phần thân, dòng đầu Nơi nhận, tùy chọn)
# Tùy chọn: khong_so, khong_ngay, khong_trich_yeu, khong_ky, bien_ban, hai_ben, nghi_phep, tu_chon
LOAI_HC = [
    ("01-nghi-quyet", "Nghị quyết", "NQ", NGHI_QUYET, "Như Điều {dieu_nhan|[...]}", ""),
    ("02a-quyet-dinh-truc-tiep", "Quyết định", "QĐ", QD_TRUC_TIEP, "Như Điều 3", "ve_viec"),
    ("02b-quyet-dinh-ban-hanh-van-ban", "Quyết định", "QĐ", QD_GIAN_TIEP, "Như Điều 3", "ban_hanh"),
    ("03-chi-thi", "Chỉ thị", "CT", DOAN, None, ""),
    ("04-quy-che", "Quy chế", "QC", CHUONG, None, ""),
    ("05-quy-dinh", "Quy định", "QyĐ", CHUONG, None, ""),
    ("06-thong-cao", "Thông cáo", "TC", DOAN, None, ""),
    ("07-thong-bao", "Thông báo", "TB", DOAN, None, ""),
    ("08-huong-dan", "Hướng dẫn", "HD", MUC, None, ""),
    ("09-chuong-trinh", "Chương trình", "CTr", MUC, None, ""),
    ("10-ke-hoach", "Kế hoạch", "KH", MUC, None, ""),
    ("11-phuong-an", "Phương án", "PA", MUC, None, ""),
    ("12-de-an", "Đề án", "ĐA", MUC, None, ""),
    ("13-du-an", "Dự án", "DA", MUC, None, ""),
    ("14-bao-cao", "Báo cáo", "BC", MUC, None, ""),
    ("15-bien-ban", "Biên bản", "BB", BIEN_BAN, None, "khong_ngay bien_ban"),
    ("16-to-trinh", "Tờ trình", "TTr", KINH_GUI + DOAN, "Như trên", ""),
    ("17-hop-dong", "Hợp đồng", "HĐ", hai_ben("ký kết hợp đồng"), None, "hai_ben tu_chon"),
    ("18-cong-van", "", "", KINH_GUI + DOAN, "Như trên", "cong_van"),
    ("19-cong-dien", "Công điện", "CĐ", CONG_DIEN, None, ""),
    ("20-ban-ghi-nho", "Bản ghi nhớ", "BGN", hai_ben("ghi nhớ"), None, "hai_ben tu_chon"),
    ("21-ban-thoa-thuan", "Bản thỏa thuận", "BTT", hai_ben("thỏa thuận"), None, "hai_ben tu_chon"),
    ("22-giay-uy-quyen", "Giấy ủy quyền", "GUQ", DOAN, None, ""),
    ("23-giay-moi", "Giấy mời", "GM", GIAY_MOI, None, ""),
    ("24-giay-gioi-thieu", "Giấy giới thiệu", "GGT", [("KinhGui", GIAY_GIOI_THIEU[0][1])] + GIAY_GIOI_THIEU[1:], "Như trên", "khong_trich_yeu luu_vt"),
    ("25-giay-nghi-phep", "Giấy nghỉ phép", "GNP", GIAY_NGHI_PHEP, "{nguoi_duoc_cap|[Người được cấp giấy]}", "khong_trich_yeu nghi_phep"),
    ("26-phieu-gui", "Phiếu gửi", "PG", DOAN, None, ""),
    ("27-phieu-chuyen", "Phiếu chuyển", "PC", DOAN, None, ""),
    ("28-phieu-bao", "Phiếu báo", "PB", DOAN, None, ""),
    ("29-thu-cong", "", "", KINH_GUI[:1] + [("KinhGuiMuc", "{kinh_gui_1|[Người nhận thư]}")] + DOAN, None,
     "khong_so khong_noi_nhan tu_chon"),
    ("30-van-ban-kem-theo-quyet-dinh", "{ten_loai|[TÊN LOẠI VĂN BẢN]}", "", CHUONG, None,
     "khong_so khong_ngay kem_theo khong_ky"),
]
_dang = [
    ("Cương lĩnh chính trị", "CLCT", MUC), ("Điều lệ Đảng", "ĐLĐ", CHUONG), ("Chiến lược", "CL", MUC),
    ("Nghị quyết", "NQ", MUC), ("Quyết định", "QĐ", None), ("Chỉ thị", "CT", DOAN), ("Kết luận", "KL", DOAN),
    ("Quy chế", "QC", CHUONG), ("Quy định", "QĐ", CHUONG), ("Thông tri", "TT", DOAN), ("Hướng dẫn", "HD", MUC),
    ("Thông báo", "TB", DOAN), ("Thông cáo", "TC", DOAN), ("Tuyên bố", "TB", DOAN), ("Lời kêu gọi", "LKG", DOAN),
    ("Báo cáo", "BC", MUC), ("Kế hoạch", "KH", MUC), ("Quy hoạch", "QH", MUC), ("Chương trình", "CTr", MUC),
    ("Đề án", "ĐA", MUC), ("Phương án", "PA", MUC), ("Dự án", "DA", MUC), ("Tờ trình", "TTr", KINH_TRINH + DOAN),
    ("Công văn", "CV", KINH_GUI + DOAN), ("Biên bản", "BB", BIEN_BAN),
    # Điều 6 Quy định 399-QĐ/TW: Hướng dẫn 05 không có mẫu phần thân
    ("Giấy giới thiệu", "GGT", GIAY_GIOI_THIEU), ("Giấy chứng nhận", "GCN", DOAN), ("Giấy đi đường", "GĐĐ", DOAN),
    ("Giấy nghỉ phép", "GNP", GIAY_NGHI_PHEP), ("Giấy mời", "GM", GIAY_MOI), ("Phiếu chuyển", "PC", DOAN),
    ("Phiếu gửi", "PG", DOAN), ("Thư công", "", KINH_GUI[:1] + [("KinhGuiMuc", "{kinh_gui_1|[Người nhận thư]}")] + DOAN),
]
QD_DANG = [("CanCu", "- " + CAN_CU[0][1]), ("CanCu", "- Căn cứ {can_cu_2|[Văn bản tiếp theo]};"),
           ("CanCu", "- " + DE_NGHI[0][1]),
           ("LenhBanHanh", "{tham_quyen|[CƠ QUAN BAN HÀNH]} QUYẾT ĐỊNH")] + dieu("")


def khong_dau(s):
    import unicodedata
    s = unicodedata.normalize("NFD", s.lower().replace("đ", "d"))
    return "".join(c for c in s if not unicodedata.combining(c)).replace(" ", "-")


def loai_dang():
    for i, (ten, tat, than) in enumerate(_dang, 1):
        opt = {"Công văn": "cong_van", "Biên bản": "bien_ban", "Giấy giới thiệu": "khong_trich_yeu",
               "Giấy nghỉ phép": "khong_trich_yeu", "Thư công": "khong_so khong_noi_nhan"}.get(ten, "")
        if i > 25:
            opt += " tu_chon"
        dau = {"Công văn": "Như trên", "Tờ trình": "Như trên", "Giấy giới thiệu": "Như trên",
               "Quyết định": "Như Điều 3"}.get(ten)
        yield (f"{i:02d}-{khong_dau(ten)}", "" if ten in ("Công văn", "Thư công") else ten, tat, than or QD_DANG, dau, opt)


# ---------- Dựng file ----------
class Khung:
    def __init__(self, he):
        self.he, self.id = he, 0
        self.doc = Document()
        self._nen()
        self._styles()

    def _nen(self):
        s = self.doc.sections[0]
        s.orientation = WD_ORIENT.PORTRAIT
        s.page_width, s.page_height = Mm(210), Mm(297)
        s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = (Mm(x) for x in self.he["le"])
        s.header_distance = s.footer_distance = Mm(10)
        s.different_first_page_header_footer = True
        # Thư viện để mức 14 (Word 2010), Word sẽ mở ở chế độ tương thích
        for c in self.doc.settings.element.iter(qn("w:compatSetting")):
            if c.get(qn("w:name")) == "compatibilityMode":
                c.set(qn("w:val"), "15")
        # Bỏ ảnh xem trước của file mẫu gốc trong thư viện
        goi = self.doc.part.package
        for k in [k for k, r in goi.rels.items() if r.reltype.endswith("/thumbnail")]:
            del goi.rels[k]

    def _font(self, rpr):
        for x in rpr.findall(qn("w:rFonts")) + rpr.findall(qn("w:lang")):
            rpr.remove(x)
        rpr.insert(0, parse_xml(f'<w:rFonts {nsdecls("w")} ' + " ".join(
            f'w:{k}="{FONT}"' for k in ("ascii", "hAnsi", "eastAsia", "cs")) + "/>"))

    def _styles(self):
        ss = self.doc.styles
        mac_dinh = ss.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
        self._font(mac_dinh)
        mac_dinh.append(parse_xml(f'<w:lang {nsdecls("w")} w:val="vi-VN" w:eastAsia="vi-VN"/>'))
        # Bỏ các style thừa của thư viện, trừ những cái Word cần
        giu = {"Normal", "Default Paragraph Font", "Normal Table", "No List", "Header", "Header Char"}
        for s in list(ss):
            if s.name not in giu:
                s.element.getparent().remove(s.element)
        n = ss["Normal"]
        self._font(n.element.get_or_add_rPr())
        n.font.size = Pt(14)
        n.paragraph_format.space_after = Pt(0)
        p = ss.add_style("Placeholder Text", WD_STYLE_TYPE.CHARACTER)
        p.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
        for ten, k in self.he["style"].items():
            s = ss.add_style(f'{self.he["ten"]} {ten}', WD_STYLE_TYPE.PARAGRAPH)
            s.base_style, s.quick_style = n, True
            f, pf = s.font, s.paragraph_format
            f.size, f.bold, f.italic = Pt(k["co"]), "b" in k["kieu"], "i" in k["kieu"]
            f.underline, f.all_caps = "u" in k["kieu"], "c" in k["kieu"]
            pf.alignment, pf.first_line_indent, pf.left_indent = k["can"], Mm(k["dau"]), Mm(k["trai"])
            pf.space_before, pf.space_after = Pt(k["truoc"]), Pt(k["sau"])
            pf.widow_control = True
            if self.he["exactly"] and ten not in ("NoiNhanMuc", "TrichYeuCongVan", "ChuKy"):
                pf.line_spacing_rule, pf.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(self.he["exactly"])
            else:
                pf.line_spacing = 1.0
            if ten in DI_LIEN:
                pf.keep_with_next = True
        s = ss.add_style(f'{self.he["ten"]} Ke', WD_STYLE_TYPE.PARAGRAPH)
        s.base_style, s.font.size = n, Pt(1)
        s.paragraph_format.space_before = Pt(2)
        s.paragraph_format.line_spacing_rule, s.paragraph_format.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(3)

    def doan(self, noi, kieu, chu, moi=True):
        """Thêm một đoạn. moi=False: dùng đoạn trống sẵn có của ô bảng."""
        p = noi.add_paragraph() if moi else noi.paragraphs[0]
        p.style = f'{self.he["ten"]} {kieu}'
        for manh in re.split(r"(\{[^}]+\}|\*\*[^*]+\*\*)", chu.replace("§", self.he["het"])):
            if manh.startswith("{"):
                p._p.append(self._o_dien(*manh[1:-1].split("|")))
            elif manh.startswith("**"):
                p.add_run(manh[2:-2]).bold = True
            elif manh:
                p.add_run(manh)
        if kieu == "NoiDung" and re.fullmatch(r"\{[^}]+\}", chu):
            self._o_nhieu_doan(p._p)
        return p

    def _o_nhieu_doan(self, p):
        """Ô chiếm trọn đoạn: đưa ô ra ngoài đoạn để người dùng bấm Enter thêm đoạn được."""
        o = p.find(qn("w:sdt"))
        trong = o.find(qn("w:sdtContent"))
        p.addprevious(o)
        for r in list(trong):
            p.append(r)
        trong.append(p)

    def _o_dien(self, nhan, goi_y):
        self.id += 1
        e = parse_xml(
            f'<w:sdt {nsdecls("w")}><w:sdtPr><w:alias/><w:tag/><w:id w:val="{1000 + self.id}"/>'
            "<w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:rPr>"
            '<w:rStyle w:val="PlaceholderText"/></w:rPr><w:t/></w:r></w:sdtContent></w:sdt>')
        pr = e.find(qn("w:sdtPr"))
        pr.find(qn("w:alias")).set(qn("w:val"), goi_y.strip("[]")[:60])
        pr.find(qn("w:tag")).set(qn("w:val"), nhan)
        e.find(".//" + qn("w:t")).text = goi_y
        return e

    def ke(self, noi, rong, dai):
        """Đường kẻ giữa ô, dài `dai` mm trong ô rộng `rong` mm."""
        p = noi.add_paragraph(style=f'{self.he["ten"]} Ke')
        p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm((rong - dai) / 2)
        p._p.get_or_add_pPr().insert_element_before(parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>'),
            "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:spacing", "w:ind", "w:jc", "w:rPr")

    def bang(self, hang, cot):
        t = self.doc.add_table(rows=hang, cols=2)
        t.autofit = False
        pr = t._tbl.tblPr
        pr.find(qn("w:tblLook")).addprevious(parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:left w:w="0" w:type="dxa"/>'
                            '<w:right w:w="0" w:type="dxa"/></w:tblCellMar>'))
        for r in t.rows:
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            for c, w in zip(r.cells, cot):
                c.width = Mm(w)
                c.paragraphs[0].style = f'{self.he["ten"]} Ke'  # ô để trống không chiếm chỗ
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), cot):
            g.set(qn("w:w"), str(int(Mm(w).twips)))
        return t

    def dau_trang(self, tat, opt):
        dang, (a, b) = self.he is DANG, self.he["cot"]
        co_so, co_ngay = "khong_so" not in opt, "khong_ngay" not in opt
        t = self.bang(1 + (co_so or co_ngay), (a, b))
        trai, phai = t.rows[0].cells
        self.doan(trai, "CoQuanChuQuan", "{co_quan_chu_quan|" + ("[CẤP ỦY CẤP TRÊN]" if dang else "[CƠ QUAN CHỦ QUẢN]") + "}", False)
        self.doan(trai, "CoQuanBanHanh", "{co_quan_ban_hanh|" + ("[CƠ QUAN BAN HÀNH]" if dang else "[TÊN CƠ QUAN, TỔ CHỨC]") + "}")
        if dang:
            self.doan(trai, "DauSao", "*")
            self.doan(phai, "QuocHieu", "ĐẢNG CỘNG SẢN VIỆT NAM", False)
            self.ke(phai, b, 72.9)
        else:
            # shortcut: đường kẻ dài cố định theo tên cơ quan thường gặp, add-in sẽ đo lại theo tên thật
            self.ke(trai, a, 22)
            self.doan(phai, "QuocHieu", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", False)
            self.doan(phai, "TieuNgu", "Độc lập - Tự do - Hạnh phúc")
            self.ke(phai, b, 60.5)
        if len(t.rows) == 1:
            return
        trai, phai = t.rows[1].cells
        if co_so:
            if dang:
                so = f"Số {{so|[...]}}-{tat}/{{ky_hieu_co_quan|[CQ]}}"
            elif "cong_van" in opt:
                so = "Số: {so|[...]}/{ky_hieu_co_quan|[CQ]}-{ky_hieu_don_vi|[ĐV]}"
            else:
                so = f"Số: {{so|[...]}}/{tat}-{{ky_hieu_co_quan|[CQ]}}"
            self.doan(trai, "SoKyHieu", so, False)
            if "cong_van" in opt:
                self.doan(trai, "TrichYeuCongVan", ("về việc " if dang else "V/v ") + "{trich_yeu|[trích yếu nội dung]}")
        if co_ngay:
            self.doan(phai, "DiaDanh", "{dia_danh|[Địa danh]}, ngày {ngay|[...]} tháng {thang|[...]} năm {nam|[...]}", False)

    def ten_loai(self, ten, opt):
        rong = sum(self.he["cot"])
        self.doan(self.doc, "TenLoai", ten if ten.startswith("{") else ten.upper())
        if "khong_trich_yeu" not in opt:
            dau = "Về việc " if "ve_viec" in opt else "Ban hành " if "ban_hanh" in opt else ""
            goi = "[tên cuộc họp, hội nghị, hội thảo]" if "bien_ban" in opt else "[trích yếu nội dung]"
            if not dau and self.he is HANH_CHINH:
                goi = goi[0] + goi[1].upper() + goi[2:]
            self.doan(self.doc, "TrichYeu", dau + "{trich_yeu|" + goi + "}")
        if "kem_theo" in opt:
            self.doan(self.doc, "KemTheo", "(Kèm theo Quyết định số {so_qd|[...]}/QĐ-{ky_hieu_co_quan|[CQ]} ngày {ngay|[...]} "
                      "tháng {thang|[...]} năm {nam|[...]} của {co_quan_qd|[cơ quan ban hành]})")
        if self.he is DANG:
            self.doan(self.doc, "NamGach", "-----")
        else:
            self.ke(self.doc, rong, 20 if "khong_trich_yeu" in opt else 40)
            self.doc.paragraphs[-1].paragraph_format.space_after = Pt(12)

    def noi_nhan(self, o, dau, opt, moi=True):
        dang = self.he is DANG
        p = self.doan(o, "NoiNhan", "Nơi nhận:", moi)
        if moi:
            p.paragraph_format.space_before = Pt(12)  # nằm dưới khối ký hai bên
        if dau:
            self.doan(o, "NoiNhanMuc", f"- {dau};")
        if "luu_vt" not in opt:
            self.doan(o, "NoiNhanMuc", "- {noi_nhan_1|[Nơi nhận]};")
        self.doan(o, "NoiNhanMuc", "- Lưu {noi_luu|[Văn phòng cấp ủy]}." if dang
                  else "- Lưu: VT." if "luu_vt" in opt
                  else "- Lưu: VT, Hồ sơ." if "bien_ban" in opt
                  else "- Lưu: VT, {don_vi_soan_thao|[ĐV soạn thảo]}.")

    def ky(self, o, chuc_vu, nhan="", quyen_han=None):
        if quyen_han:
            self.doan(o, "QuyenHan", quyen_han, False)
        self.doan(o, "ChucVu", chuc_vu, bool(quyen_han))
        self.doan(o, "ChuKy", "")
        self.doan(o, "HoTen", f"{{ho_ten_ky{nhan}|[Họ và tên]}}")

    def cuoi_trang(self, dau, opt):
        rong, dang = sum(self.he["cot"]), self.he is DANG
        cot = (rong / 2, rong / 2) if "hai_ben" in opt or "bien_ban" in opt else (rong * .45, rong * .55)
        # Đoạn cuối đi liền khối ký để chữ ký không nằm một mình ở trang sau
        cuoi = self.doc.paragraphs[-1].paragraph_format
        cuoi.keep_with_next, cuoi.space_after = True, Pt(12)
        t = self.bang(1, cot)
        trai, phai = t.rows[0].cells
        if "hai_ben" in opt:
            self.ky(trai, "ĐẠI DIỆN BÊN A", "_a")
            self.ky(phai, "ĐẠI DIỆN BÊN B", "_b")
        elif "bien_ban" in opt:
            self.ky(trai, "NGƯỜI GHI BIÊN BẢN" if dang else "THƯ KÝ", "_thu_ky")
            self.ky(phai, "CHỦ TRÌ HỘI NGHỊ" if dang else "CHỦ TỌA", "_chu_toa")
        else:
            if "khong_noi_nhan" not in opt:
                self.noi_nhan(trai, dau, opt, False)
            self.ky(phai, "{chuc_vu_ky|[CHỨC VỤ NGƯỜI KÝ]}" if dang else "{chuc_vu_ky|[QUYỀN HẠN, CHỨC VỤ NGƯỜI KÝ]}",
                    quyen_han="{quyen_han|[T/M, K/T HOẶC T/L ...]}" if dang else None)
        for c in t.rows[0].cells:
            for p in c.paragraphs[:-1]:
                p.paragraph_format.keep_with_next = True
        if "bien_ban" in opt or "hai_ben" in opt:
            self.noi_nhan(self.doc, dau, opt)
        elif "nghi_phep" in opt:
            o = self.bang(1, cot).rows[0].cells[0]
            self.doan(o, "XacNhan", "Xác nhận của cơ quan (tổ chức) hoặc chính quyền địa phương nơi nghỉ phép (nếu cần)", False)
            self.doan(o, "ChuKy", "")
            self.doan(o, "HoTen", "{ho_ten_xac_nhan|[Họ và tên]}")

    def so_trang(self):
        p = self.doc.sections[0].header.paragraphs[0]
        p.style = f'{self.he["ten"]} SoTrang'
        for loai, chu in (("begin", None), (None, "PAGE"), ("end", None)):
            r = p.add_run()
            e = OxmlElement("w:fldChar" if loai else "w:instrText")
            if loai:
                e.set(qn("w:fldCharType"), loai)
            else:
                e.text = chu
            r._r.append(e)

    def luu(self, duong_dan, ten):
        cp = self.doc.core_properties
        cp.author, cp.comments, cp.title, cp.language = "", "", ten, "vi-VN"
        # Word bắt buộc có một đoạn sau bảng cuối; thu nhỏ để không đẩy sang trang mới
        if self.doc._body._element[-2].tag == qn("w:tbl"):
            pf = self.doc.add_paragraph(style=f'{self.he["ten"]} Ke').paragraph_format
            pf.space_before, pf.line_spacing = Pt(0), Pt(1)
        self.doc.part._content_type = KIEU_DOTX
        duong_dan.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(duong_dan)


def dung(he, file, ten, tat, than, dau, opt):
    opt = set(opt.split())
    k = Khung(he)
    k.dau_trang(tat, opt)
    if ten:
        k.ten_loai(ten, opt)
    for i, (kieu, chu) in enumerate(than):
        p = k.doan(k.doc, kieu, chu)
        if kieu == "KinhGuiMuc" and than[i + 1][0] != kieu:
            p.paragraph_format.space_after = Pt(12)  # tách phần nơi gửi với nội dung, như Mẫu 1.5
    if "khong_ky" not in opt:
        k.cuoi_trang(dau, opt)
    k.so_trang()
    ra = GOC / he["thu_muc"] / f"{file}.dotx"
    k.luu(ra, ten if ten and "{" not in ten else file)
    return ra


def main():
    ds = [dung(HANH_CHINH, *x) for x in LOAI_HC] + [dung(DANG, *x) for x in loai_dang()]
    print(f"Đã tạo {len(ds)} khung")


if __name__ == "__main__":
    main()
