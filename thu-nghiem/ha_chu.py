"""Thử src/HaChu.bas (trích yếu viết hoa hết đưa về chữ thường) bằng cscript, không cần Word: python -X utf8 thu-nghiem/ha_chu.py"""
import pathlib, re, subprocess, sys, tempfile

import nhan_dien

GOC = pathlib.Path(__file__).resolve().parent.parent
THAN = """Thực hiện Kế hoạch số 15/KH-UBND của Ủy ban nhân dân xã An Mẫu về hoạt động văn hóa, thể thao; Trung tâm Văn hóa Mẫu báo cáo như sau:
1. Hoạt động văn hóa
Việc này do Công ty Thí Dụ tài trợ. Giải do ông Lê Văn Mẫu trao. Tuyến đường Hoa Mẫu đã sửa xong. Hoạt động của HĐND xã An Mẫu."""
# (trích yếu, kết quả). "" là không chắc nên để người dùng tự sửa
CA = [
    ("KẾT QUẢ HOẠT ĐỘNG VĂN HÓA, THỂ THAO NĂM 2026 VÀ PHƯƠNG HƯỚNG NĂM 2027", "Kết quả hoạt động văn hóa, thể thao năm 2026 và phương hướng năm 2027"),
    ("VỀ VIỆC TỔ CHỨC LỄ HỘI TẠI XÃ AN MẪU", "Về việc tổ chức lễ hội tại xã An Mẫu"),
    ("VỀ VIỆC TỔ CHỨC LỄ HỘI TẠI XÃ THÍ NGHIỆM", ""),
    ("VỀ VIỆC KHEN THƯỞNG ÔNG LÊ VĂN MẪU", "Về việc khen thưởng ông Lê Văn Mẫu"),
    ("VỀ VIỆC KHEN THƯỞNG ÔNG TRẦN VĂN THỬ", ""), ("VỀ VIỆC BỔ NHIỆM NGUYỄN VĂN THỬ", ""),
    ("VỀ VIỆC HỖ TRỢ CỦA CÔNG TY THÍ DỤ", "Về việc hỗ trợ của Công ty Thí Dụ"), ("VỀ VIỆC HỖ TRỢ CỦA CÔNG TY BÁNH KẸO", ""),
    ("TRIỂN KHAI NGHỊ ĐỊNH SỐ 30/2020/NĐ-CP CỦA CHÍNH PHỦ", "Triển khai Nghị định số 30/2020/NĐ-CP của Chính phủ"),
    ("KẾ HOẠCH KIỂM TRA QUÝ II NĂM 2026 CỦA UBND XÃ AN MẪU", "Kế hoạch kiểm tra quý II năm 2026 của UBND xã An Mẫu"),
    ("TĂNG CƯỜNG PHÒNG, CHỐNG VI PHẠM PHÁP LUẬT TRÊN ĐỊA BÀN XÃ", "Tăng cường phòng, chống vi phạm pháp luật trên địa bàn xã"),
    ("TÌNH HÌNH KINH TẾ - XÃ HỘI TỈNH QUẢNG NINH", "Tình hình kinh tế - xã hội tỉnh Quảng Ninh"), ("HỘI NGHỊ TẠI NAM ĐỊNH NĂM 2026", ""),
    ("PHÁT TRIỂN GIÁO DỤC VÀ ĐÀO TẠO Ở VIỆT NAM", "Phát triển giáo dục và đào tạo ở Việt Nam"), ("CÔNG TÁC QUẢN LÝ ĐẤT ĐAI", "Công tác quản lý đất đai"),
    ("THI HÀNH LUẬT ĐẤT ĐAI", ""), ("VẬN ĐỘNG NGƯỜI DÂN CÀI ĐẶT VNEID", "Vận động người dân cài đặt VNEID"),
    ("SỬA CHỮA ĐƯỜNG HOA MẪU", "Sửa chữa đường Hoa Mẫu"), ("TỔ CHỨC LỄ KỶ NIỆM NGÀY QUỐC KHÁNH", "Tổ chức lễ kỷ niệm ngày Quốc khánh"),
    ("KINH PHÍ PHỤC VỤ\x0bCÔNG TÁC CHUYỂN ĐỔI SỐ", "Kinh phí phục vụ\x0bcông tác chuyển đổi số"),
    ("NÂNG CAO CHẤT LƯỢNG ĐỘI NGŨ CÁN BỘ, CÔNG CHỨC", "Nâng cao chất lượng đội ngũ cán bộ, công chức"), ("BẢO VỆ MÔI TRƯỜNG TẠI CÁC CƠ SỞ SẢN XUẤT", "Bảo vệ môi trường tại các cơ sở sản xuất"),
]


def chay(ca):
    q = lambda s: '"' + s.replace('"', '""').replace("\n", '" & vbCr & "').replace("\x0b", '" & Chr(11) & "') + '"'
    ma = (GOC / "src/HaChu.bas").read_text("utf-8").replace("Option Explicit", "")
    dl = nhan_dien.dong_goi.du_lieu()
    dl = dl if isinstance(dl, str) else "\n".join(dl)
    ma += "\n" + nhan_dien.ham(dl, "TenVietHoa")
    ma = re.sub(r" As (New )?(String|Long|Double|Boolean|Variant)\b", "", ma)
    ma = re.sub(r"\b(Mid|Left|Right|LCase|UCase|Chr)\$", r"\1", ma)
    phu = nhan_dien.PHU.replace('"CO"', f'"{nhan_dien.CO}"').replace('"GOC"', f'"{nhan_dien.KD}"')
    ra = [phu, ma, "Dim f, kq", *(f'kq = kq & HaTrich({q(s)}, {q(THAN)}) & "|"' for s in ca)]
    ra.append('Set f = CreateObject("Scripting.FileSystemObject").CreateTextFile(WScript.Arguments(0), True, True)\nf.Write kq\nf.Close')
    with tempfile.TemporaryDirectory() as t:
        x, y = pathlib.Path(t, "a.vbs"), pathlib.Path(t, "b.txt")
        x.write_text("\n".join(ra), "utf-16")
        r = subprocess.run(["cscript", "//nologo", str(x), str(y)], capture_output=True, timeout=60)
        if r.returncode or not y.exists():
            sys.exit(r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace"))
        return y.read_bytes().decode("utf-16").split("|")[:-1]


if __name__ == "__main__":
    sai = 0
    for (s, can), ra in zip(CA, chay([c[0] for c in CA])):
        if ra != can:
            sai += 1
            print("SAI", s, "\n  cần", can or "không đổi", "\n  ra ", ra or "không đổi")
    print(f"{len(CA) - sai}/{len(CA)} ca đạt")
    sys.exit(sai > 0)
