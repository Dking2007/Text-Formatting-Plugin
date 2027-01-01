"""Trang giả để thử đọc ảnh: danh sách có bảng, đơn điền tay; và các kiểu chụp xấu: cong, méo, trên mặt bàn, bóng tối."""
import math
import os
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

D = 300
pt, mm = (lambda x: int(x * D / 72)), (lambda x: int(x * D / 25.4))
F = r"C:\Windows\Fonts" + "\\"
XANH, DEN, DO = (35, 60, 165), (35, 35, 40), (205, 40, 45)


def phong(co, kieu="times"):
    return ImageFont.truetype(F + kieu + ".ttf", pt(co))


def giua(d, x, y, s, f):
    d.text((x - d.textlength(s, font=f) / 2, y), s, font=f, fill=(20, 20, 20))


DS_DAU = (["BỘ THÍ DỤ", "HỌC VIỆN KỸ THUẬT MẪU"], ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Tỉnh Mẫu, ngày 12 tháng 9 năm 2026"])
DS_GIUA = ["DANH SÁCH ĐOÀN HỌC VIÊN", "Tham gia cuộc thi Olympic Tin học sinh viên toàn quốc lần thứ 35"]
DS_THAN = ["1. Danh sách ban huấn luyện"]
DS_BANG = [["TT", "Họ và tên", "Chức vụ/Đơn vị", "Thành phần"],
           ["1", "Trần Đình Thử", "Trưởng khoa CNTT", "Trưởng đoàn"],
           ["2", "Phạm Văn Mẫu", "Giảng viên, Khoa CNTT", "Phó đoàn"],
           ["3", "Lê Tuấn Ví", "Giảng viên, Khoa CNTT", "Huấn luyện viên"],
           ["4", "Ngô Thị Dụ", "Khoa Toán", "Huấn luyện viên"],
           ["5", "Kiều Văn Nam", "Khoa Ngoại ngữ", "Huấn luyện viên"],
           ["6", "Đỗ Hoàng Yến", "Phòng Đào tạo", "Cán bộ phụ trách"]]


def danh_sach():
    im = Image.new("RGB", (mm(210), mm(297)), "white"); d = ImageDraw.Draw(im)
    y = mm(18)
    giua(d, mm(58), y, DS_DAU[0][0], phong(12)); giua(d, mm(58), y + pt(16), DS_DAU[0][1], phong(12, "timesbd"))
    giua(d, mm(145), y, DS_DAU[1][0], phong(12, "timesbd")); giua(d, mm(145), y + pt(16), DS_DAU[1][1], phong(13, "timesbd"))
    d.line((mm(48), y + pt(33), mm(68), y + pt(33)), fill=0, width=3); d.line((mm(118), y + pt(34), mm(172), y + pt(34)), fill=0, width=3)
    giua(d, mm(145), y + pt(42), DS_DAU[1][2], phong(13, "timesi"))
    y += pt(85)
    giua(d, mm(111), y, DS_GIUA[0], phong(14, "timesbd")); giua(d, mm(111), y + pt(20), DS_GIUA[1], phong(14, "timesbd"))
    y += pt(54); d.text((mm(30), y), DS_THAN[0], font=phong(14, "timesbd"), fill=0); y += pt(26)
    x = [mm(v) for v in (27, 39, 90, 145, 193)]; cao = pt(26)
    for h, hang in enumerate(DS_BANG):
        for c, s in enumerate(hang):
            f = phong(13, "timesbd" if h == 0 else "times")
            if h == 0 or c == 0: giua(d, (x[c] + x[c + 1]) / 2, y + h * cao + pt(5), s, f)
            else: d.text((x[c] + pt(5), y + h * cao + pt(5)), s, font=f, fill=(20, 20, 20))
    for h in range(len(DS_BANG) + 1): d.line((x[0], y + h * cao, x[-1], y + h * cao), fill=0, width=3)
    for v in x: d.line((v, y, v, y + len(DS_BANG) * cao), fill=0, width=3)
    y += len(DS_BANG) * cao + pt(30)
    giua(d, mm(150), y, "TRƯỞNG KHOA", phong(14, "timesbd")); giua(d, mm(150), y + pt(75), "Trần Đình Thử", phong(14, "timesbd"))
    # Dấu đỏ và chữ ký xanh đè lên nhau
    dau = Image.new("RGB", im.size, "white"); d = ImageDraw.Draw(dau)
    d.ellipse((mm(122), y + pt(8), mm(158), y + pt(8) + mm(36)), outline=DO, width=9); d.ellipse((mm(126), y + pt(8) + mm(4), mm(154), y + pt(8) + mm(32)), outline=DO, width=4)
    p = [(mm(140) + i * 11, y + pt(48) + int(70 * math.sin(i * 1.1) * math.cos(i / 9))) for i in range(40)]; d.line(p, fill=XANH, width=6)
    return ImageChops.multiply(im, dau)


# (chữ in, chữ điền tay hoặc None là hết dòng)
DON_DAU = (["HỌC VIỆN KỸ THUẬT", "VÀ CÔNG NGHỆ MẪU", "PHÒNG QUẢN LÝ HỌC VIÊN"], ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc"])
DON = [[("Kính gửi:", None)], [("- Lãnh đạo Phòng Quản lý học viên;", None)], [("- Chủ nhiệm trung đội", "B22")], [("Tên em là:", "Nguyen Van An")],
       [("Là học viên trung đội:", "B22"), ("Khóa:", "12"), ("Ngành:", "CNTT")], [("Em xin đề xuất một việc như sau:", "Ra ngoài")], [("", "mua tai lieu hoc tap")],
       [("Địa chỉ nơi đến:", "15 pho Hue")], [("Số điện thoại liên hệ:", "0900 000 000")],
       [("Thời gian: Từ", "7"), ("giờ", "30"), ("phút, ngày", "12"), ("tháng", "9"), ("năm 2026", None)],
       [("Kính mong các thầy, cô quan tâm giải quyết!", None)], [("Em xin chân thành cảm ơn.", None)]]
DON_CUOI = ["TRƯỞNG PHÒNG", "CHỦ NHIỆM TRUNG ĐỘI", "HỌC VIÊN ĐỀ XUẤT"]


def don(muc=XANH):
    im = Image.new("RGB", (mm(210), mm(297)), "white"); d = ImageDraw.Draw(im); y = mm(18)
    for i, s in enumerate(DON_DAU[0]): giua(d, mm(60), y + pt(15 * i), s, phong(12, "timesbd" if i == 2 else "times"))
    for i, s in enumerate(DON_DAU[1]): giua(d, mm(146), y + pt(16 * i), s, phong(12 + i, "timesbd"))
    y += pt(70); giua(d, mm(111), y, "ĐƠN ĐỀ XUẤT", phong(15, "timesbd")); y += pt(34)
    f, tay = phong(14), ImageFont.truetype(F + next(t for t in ("segoesc.ttf", "Inkfree.ttf", "comic.ttf", "timesi.ttf") if os.path.exists(F + t)), pt(15))
    for dong in DON:
        x = mm(38)
        for k, (s, t) in enumerate(dong):
            d.text((x, y), s, font=f, fill=(20, 20, 20)); x += d.textlength(s + " ", font=f)
            if t is None: continue
            het = mm(190) if k == len(dong) - 1 else x + max(d.textlength(t, font=tay) + pt(8), pt(40))
            n = int((het - x) / d.textlength(".", font=f)); d.text((x, y), "." * n, font=f, fill=(60, 60, 60))
            d.text((x + pt(5), y - pt(6)), t, font=tay, fill=muc); x = het + pt(4)
        y += pt(26)
    y += pt(12)
    for x, s in zip((55, 112, 168), DON_CUOI): giua(d, mm(x), y, s, phong(12, "timesbd"))
    giua(d, mm(55), y + pt(80), "Đại tá Trần Văn Mẫu", phong(13, "timesbd"))
    d.line([(mm(150) + i * 9, y + pt(45) + int(55 * math.sin(i * 1.3))) for i in range(30)], fill=muc, width=5)
    return im


# Trang giữa của một bản hướng dẫn: dòng "Ví dụ" sát lề xen với tên cơ quan ở giữa, không được tưởng là hai cột
# (chữ, kiểu chữ, ở giữa)
ROI = [("7", "times", 1), ("Ví dụ 1:", "times", 0), ("ĐẢNG BỘ TỈNH MẪU", "times", 1), ("ĐẢNG ỦY PHƯỜNG THÍ DỤ", "timesbd", 1), ("*", "times", 1), ("Ví dụ 2:", "times", 0), ("ĐẢNG BỘ THÀNH PHỐ MẪU", "times", 1), ("CHI BỘ PHÒNG TỔ CHỨC", "timesbd", 1), ("*", "times", 1),
       ("b) Văn bản của chi bộ cơ sở phải ghi rõ tên đảng bộ cấp trên trực tiếp", "times", 0), ("và tên chi bộ ban hành văn bản.", "times", 2), ("Điều 7. Cách ghi tên cơ quan", "timesbd", 0), ("Tên cơ quan ban hành văn bản phải ghi đầy đủ, đúng như trong quyết định", "times", 0),
       ("thành lập, không tự ý viết tắt, trừ những tên đã được quy định cho viết", "times", 2), ("tắt để dòng tên không quá dài.", "times", 2), ("(Phần này áp dụng cho cả văn bản điện tử)", "timesi", 1), ("BAN CHẤP HÀNH TRUNG ƯƠNG", "times", 1), ("BAN NỘI CHÍNH", "timesbd", 1), ("*", "times", 1)]


def roi():
    im = Image.new("RGB", (mm(210), mm(297)), "white"); d = ImageDraw.Draw(im); y = mm(15)
    for s, kieu, g in ROI:
        f = phong(14, kieu)
        if g == 1: giua(d, mm(111), y, s, f)
        else: d.text((mm(30) if g == 2 else mm(42), y), s, font=f, fill=(20, 20, 20))
        y += pt(21)
    return im


def cong(im, do=0.016, vuong=(0.02, 0.035)):
    """Tờ giấy cong đặt trên bàn, chụp hơi chéo. Vẽ bằng lưới ô nhỏ nên không cần thư viện khác."""
    im = im.convert("RGB"); w, h = im.size; W, H = int(w * 1.16), int(h * 1.12)
    ban = Image.effect_noise((W // 8, H // 8), 30).resize((W, H)).point(lambda v: 50 + v // 5)
    nen = Image.merge("RGB", [ban.point(lambda v, k=k: int(v * k)) for k in (1.25, 1.0, 0.75)])
    mat = Image.new("L", (w, h), 255)

    def nguon(X, Y):                                         # từ ảnh chụp về tờ giấy phẳng
        u = (X - W * .07) / (W * .86); v = (Y - H * .05) / (H * .9)
        u = u + (u - .5) * vuong[0] * (1 - 2 * v) - vuong[1] * (v - .5)
        v = v + (v - .5) * vuong[1] * (1 - 2 * u) + do * math.sin(math.pi * min(1.2, max(-.2, u)) * 1.3 + .4) * (1.2 - .5 * v) + .012 * (u - .5)
        return u * w, v * h

    o = 40; luoi = []
    for Y in range(0, H, o):
        for X in range(0, W, o):
            b = (X, Y, min(W, X + o), min(H, Y + o))
            q = [nguon(*p) for p in ((b[0], b[1]), (b[0], b[3]), (b[2], b[3]), (b[2], b[1]))]
            luoi.append((b, [c for p in q for c in p]))
    x = im.transform((W, H), Image.MESH, luoi, Image.BICUBIC, fillcolor=(255, 255, 255))
    m = mat.transform((W, H), Image.MESH, luoi, Image.BILINEAR, fillcolor=0)
    x = Image.composite(x, nen, m)
    bong = Image.linear_gradient("L").rotate(90).resize(x.size).point(lambda v: 150 + v * 105 // 255)
    x = ImageChops.multiply(x, Image.merge("RGB", (bong, bong.point(lambda v: v * 97 // 100), bong.point(lambda v: v * 88 // 100))))
    x = x.resize((W * 6 // 10, H * 6 // 10), Image.LANCZOS).filter(ImageFilter.GaussianBlur(0.8))
    n = Image.effect_noise(x.size, 10)
    return ImageChops.add(x, Image.merge("RGB", (n, n, n)), 1, -128)
