"""Đọc thử trang giả bằng bộ đọc trong thư mục đã đóng gói: python -X utf8 doc-anh/thu.py <thư mục ND30-docanh> [x86]"""
import os, pathlib, shutil, re, subprocess, sys, tempfile, time, unicodedata, zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

import goi
import trang_gia as tg

D = 300
pt, mm = (lambda x: int(x * D / 72)), (lambda x: int(x * D / 25.4))
TRANG = [
    dict(dau=(["UBND TỈNH MẪU", "SỞ NỘI VỤ", "Số: 125/SNV-VP", "V/v rà soát, chuẩn hóa thể thức", "văn bản hành chính năm 2026"],
              ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Tỉnh Mẫu, ngày 05 tháng 3 năm 2026"]), giua=[],
         than=["Kính gửi: Các phòng, đơn vị trực thuộc Sở.",
               "Thực hiện Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư, Sở Nội vụ đề nghị các phòng, đơn vị trực thuộc triển khai một số nội dung như sau:",
               "1. Tổ chức rà soát toàn bộ văn bản đã ban hành từ ngày 01/01/2025 đến ngày 31/12/2025, lập danh mục văn bản có sai sót về thể thức và kỹ thuật trình bày.",
               "2. Phân công cán bộ phụ trách kiểm tra lỗi chính tả, viết hoa, số trang và nơi nhận trước khi trình ký. Trưởng phòng chịu trách nhiệm về chất lượng văn bản của đơn vị mình.",
               "3. Gửi báo cáo kết quả về Văn phòng Sở trước 16 giờ 30 phút ngày 20/3/2026 để tổng hợp, báo cáo Ủy ban nhân dân tỉnh.",
               "Trong quá trình thực hiện, nếu có khó khăn, vướng mắc, đề nghị liên hệ Văn phòng Sở để được hướng dẫn giải quyết kịp thời./."],
         cuoi=(["Nơi nhận:", "- Như trên;", "- Lưu: VT, HC."], ["GIÁM ĐỐC", "Nguyễn Văn Mẫu"])),
    dict(dau=(["UBND HUYỆN THỬ", "PHÒNG GIÁO DỤC", "Số: 48/QĐ-PGD"],
              ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Huyện Thử, ngày 17 tháng 9 năm 2026"]),
         giua=["QUYẾT ĐỊNH", "Về việc thành lập Tổ kiểm tra công tác lưu trữ hồ sơ"],
         than=["Căn cứ Luật Lưu trữ ngày 21 tháng 6 năm 2024;", "Xét đề nghị của Tổ trưởng Tổ Hành chính - Tổng hợp.",
               "Điều 1. Thành lập Tổ kiểm tra công tác lưu trữ hồ sơ gồm 07 thành viên, do ông Trần Quốc Thử, Phó Trưởng phòng, làm Tổ trưởng.",
               "Điều 2. Tổ kiểm tra có nhiệm vụ xây dựng kế hoạch, hướng dẫn nghiệp vụ, đối chiếu hồ sơ gốc với bản sao và kiến nghị xử lý những trường hợp lưu giữ không đúng quy định.",
               "Điều 3. Kinh phí hoạt động là 12.500.000 đồng, trích từ nguồn chi thường xuyên năm 2026. Tổ tự giải thể sau khi hoàn thành nhiệm vụ.",
               "Điều 4. Quyết định này có hiệu lực kể từ ngày ký. Các bộ phận chuyên môn và những người có tên tại Điều 1 chịu trách nhiệm thi hành Quyết định này./."],
         cuoi=(["Nơi nhận:", "- Như Điều 4;", "- Lưu: VT, HC."], ["TRƯỞNG PHÒNG", "Lê Thị Ví Dụ"])),
]


DUNG = ["Số: 12/QĐ-UBND", "lúc 10:05 ngày 05/3/2020", "số 15/2021/NQ-HĐND", "phòng 12 /A", "văn bản hành chính", "Nhà trường ban hành quy chế", "nhà trường phòng chống dịch", "trường khoa học", "đăng ký lưu trú", "vấn đề được nêu", "chủ đề các bài viết", "đổi chiều gió", "cần bỏ quy định cũ",
        "đề nghị các đơn vị", "trình bày thể thức văn bản", "TRƯỜNG PHÒNG CHÁY", "Bản hành khúc", "chi, bộ phận", "số đề để thực hiện"]
SAI = [('"gác …… /SYT-VP', "Số: ……/SYT-VP"), ("số 30/2020/N0-('P ngày 05:3:2020", "số 30/2020/NĐ-CP ngày 05/3/2020"), ("số 30/2020/NĐ-(P kèm theo", "số 30/2020/NĐ-CP kèm theo"), ("TRƯỚNG PHÒNG", "TRƯỞNG PHÒNG"), ("ĐƠN ĐÈ XUẤT", "ĐƠN ĐỀ XUẤT"), ("GIÁM ĐÓC", "GIÁM ĐỐC"), ("trước ngày 20 đề tổng hợp, báo cáo", "trước ngày 20 để tổng hợp, báo cáo"), ("Huân luyện viên", "Huấn luyện viên")]


NGAN = ["31/11/2026./.", "20/3/2026.", "05/12/2026./.", "2026./.", "4.500.000./.", "30/2020/NĐ-CP./.", "15/01/2027 và 20/01/2027."]


def phong(co, dam=False):
    return ImageFont.truetype(r"C:\Windows\Fonts" + ("\\timesbd.ttf" if dam else "\\times.ttf"), pt(co))


def ve(t):
    im = Image.new("L", (mm(210), mm(297)), 255)
    d = ImageDraw.Draw(im)

    def giua(x, y, s, f):
        d.text((x - d.textlength(s, font=f) / 2, y), s, font=f, fill=20)

    y = mm(20)
    for x, cot in ((mm(62), t["dau"][0]), (mm(142), t["dau"][1])):
        for i, s in enumerate(cot):
            giua(x, y + pt((0, 16, 42, 62, 77)[i]), s, phong(12 if i < 1 or i > 2 else 13, i < 2))
    y += pt(108)
    for s in t["giua"]:
        giua(mm(111), y, s, phong(14, True)); y += pt(20)
    y += pt(8)
    f = phong(14)
    for s in t["than"]:
        x, dong = mm(40), ""
        for w in s.split():
            if dong and x + d.textlength(dong + " " + w, font=f) > mm(192):
                d.text((x, y), dong, font=f, fill=20); y += pt(20); x, dong = mm(30), w
            else:
                dong = (dong + " " + w).strip()
        d.text((x, y), dong, font=f, fill=20); y += pt(26)
    y += pt(8)
    for i, s in enumerate(t["cuoi"][1]):
        giua(mm(150), y + pt(75 * i), s, phong(14, True))
    for i, s in enumerate(t["cuoi"][0]):
        d.text((mm(30), y + pt(15 * i)), s, font=phong(11 if i else 12, not i), fill=20)
    return im


def nhieu(im, s):
    return ImageChops.add(im, Image.effect_noise(im.size, s), 1, -128)


def scan(im):
    x = im.resize((im.width * 2 // 3, im.height * 2 // 3), Image.LANCZOS)
    return nhieu(x.rotate(0.5, fillcolor=250, resample=Image.BICUBIC), 12)


def chup(im, goc=3):
    w, h = im.width * 62 // 100, im.height * 62 // 100
    x = im.resize((w, h), Image.LANCZOS).transform((w, h), Image.PERSPECTIVE, (1.02, .03, -w * .02, .01, 1.02, -h * .01, 2e-5, 1e-5), Image.BICUBIC, fillcolor=235)
    x = x.rotate(goc, fillcolor=225, resample=Image.BICUBIC, expand=True)
    bong = Image.linear_gradient("L").rotate(90).resize(x.size).point(lambda v: 150 + v * 105 // 255)
    return nhieu(ImageChops.multiply(x, bong).filter(ImageFilter.GaussianBlur(1)), 16)


def scan_mau(im):
    return im.resize((im.width * 2 // 3, im.height * 2 // 3), Image.LANCZOS).rotate(0.6, fillcolor="white", resample=Image.BICUBIC)


def than(tep):
    return zipfile.ZipFile(tep).read("word/document.xml").decode()


def doc(tep):
    """[(chữ, ô thứ mấy trong bảng hoặc None)] theo thứ tự trong file."""
    x = zipfile.ZipFile(tep).read("word/document.xml").decode()
    kq, o = [], None
    for m in re.finditer(r"<w:tbl>|</w:tbl>|<w:tc>|<w:p>.*?</w:p>", x):
        s = m[0]
        if s == "<w:tbl>": o = -1
        elif s == "</w:tbl>": o = None
        elif s == "<w:tc>": o += 1
        else:
            chu = re.sub("<[^>]+>", "", s).replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'")
            if chu: kq.append((chu, o))
    return kq


def sai(dung, ra):
    """Số từ sai hoặc thiếu, bỏ qua khác biệt chỉ do dính dấu cách sau dấu câu."""
    tach = lambda ds: Counter(re.findall(r"[\w/]+(?:[.,]\d+)*", unicodedata.normalize("NFC", " ".join(ds))))
    a, b = tach(dung), tach(ra)
    return sum((a - b).values()), sum(a.values()), list((a - b).elements())


def chay(exe, ra, *anh):
    t = time.time()
    p = subprocess.run([str(exe), str(ra), *map(str, anh)], timeout=100)
    return p.returncode, time.time() - t


def main():
    hong = []
    with tempfile.TemporaryDirectory() as tam:
        # Tên người dùng Windows có dấu thì mọi đường dẫn đều có dấu
        tam = pathlib.Path(tam) / "Nguyễn Thị Thử"
        shutil.copytree(sys.argv[1], tam / "bộ đọc")
        exe, RA = tam / "bộ đọc" / "Chay.exe", tam
        goi.bien_dich(exe, ["Chay.cs"], "exe", sys.argv[2] if len(sys.argv) > 2 else "x64")      # x86: đường chạy của Word 32 bit
        # Phần mềm diệt virus có thể giữ file vừa biên dịch để quét: chờ nó quét xong. Quá một phút vẫn không cho chạy thì để lỗi hiện ra.
        for lan in range(13):
            try: subprocess.run([str(exe)], capture_output=True, timeout=60); break
            except PermissionError:
                if lan == 12: raise
                time.sleep(5)
        # Phần sửa dấu: câu đúng phải giữ nguyên từng chữ, câu sai một dấu thì sửa
        for moi, cu in ((DUNG, DUNG), ([b for _, b in SAI], [a for a, _ in SAI])):
            (tam / "dau.txt").write_text("\n".join(cu), "utf8")
            subprocess.run([str(exe), "--dau", str(tam / "dau.txt"), str(tam / "dau-ra.txt")], timeout=30, check=True)
            for a, b in zip(moi, (tam / "dau-ra.txt").read_text("utf-8-sig").splitlines(), strict=True):
                if a != b: hong.append(f"sửa dấu: cần “{a}”, ra “{b}”")
        # Không tải được gì từ mạng: đưa địa chỉ web thì hỏng ngay, và không còn thư viện nào của libcurl
        tess = tam / "bộ đọc" / "tesseract"
        if (tess / "libcurl-4.dll").stat().st_size > 10000 or (tess / "libssh2-1.dll").exists(): hong.append("gói còn libcurl thật")
        r = subprocess.run([str(tess / "tesseract.exe"), "http://127.0.0.1:9/a.png", "stdout", "-l", "vie", "--tessdata-dir", str(tam / "bộ đọc" / "tessdata")], capture_output=True, timeout=30)
        if r.returncode == 0 or b"curl_easy_init" not in r.stderr: hong.append(f"địa chỉ web: cần hỏng vì không có mạng, ra {r.returncode} {r.stderr[-300:]}")
        MUC = {"ro": (lambda x: x, 3), "scan": (scan, 3), "nhat": (lambda x: scan(x).point(lambda v: 135 + v * 110 // 255), 3), "chup": (chup, 8), "chup-nghieng-trai": (lambda x: chup(x, -6), 8), "cong": (tg.cong, 8), "cong-manh": (lambda x: tg.cong(x, .03, (.06, .05)), 9)}

        def mot(v):
            ten, i = v
            t, (bien, toi_da), loi = TRANG[i], MUC[ten], []
            anh, kq = tam / f"ảnh {ten} {i}.jpg", RA / f"{ten}-{i}.docx"
            bien(ve(t)).convert("RGB").save(anh, quality=80)
            ma, giay = chay(exe, kq, anh)
            if ma:
                return "", [f"{ten} {i}: " + pathlib.Path(f"{kq}.loi.txt").read_text("utf-8-sig")]
            ra = doc(kq)
            n, tong, ds = sai([*t["dau"][0], *t["dau"][1], *t["giua"], *t["than"], *t["cuoi"][0], *t["cuoi"][1]], [s for s, _ in ra])
            bo_cuc = [sum(o == k for _, o in ra) for k in (0, 1, None)]
            can = [len(t["dau"][0]) + len(t["cuoi"][0]), len(t["dau"][1]) + len(t["cuoi"][1]), len(t["giua"]) + len(t["than"])]
            if n / tong * 100 > toi_da: loi.append(f"{ten} {i}: sai quá {toi_da}%")
            if bo_cuc != can: loi.append(f"{ten} {i}: bố cục {bo_cuc}, cần {can}: {[(s[:30], o) for s, o in ra]}")
            dam = [bool(re.search("<w:b/>", p)) for p in re.findall(r"<w:p>.*?</w:p>", than(kq)) if len(re.sub("<[^>]+>", "", p)) > 90]
            to = len(re.findall("w:highlight", than(kq)))
            if to > 15: loi.append(f"{ten} {i}: tô vàng {to} chỗ, quá nhiều")
            if any(dam): loi.append(f"{ten} {i}: lời văn thành đậm {dam}")
            if not pathlib.Path(f"{kq}.do.txt").read_text("utf-8-sig").startswith("văn bản"): loi.append(f"{ten} {i}: không nhận ra là văn bản")
            return f"{ten:18} trang {i}: sai {n}/{tong} = {n / tong * 100:.1f}%, {giay:.1f} giây {ds[:10]}", loi

        # Danh sách có bảng: chữ phải vào đúng ô. Đơn điền tay: chữ in đủ, chỗ điền là "……", không lẫn chữ đoán bừa
        BIEN = {"scan": scan_mau, "cong": tg.cong, "cong-manh": lambda x: tg.cong(x, .03, (.06, .05))}

        def bang(ten):
            anh, kq, loi = tam / f"bảng {ten}.jpg", RA / f"bang-{ten}.docx", []
            BIEN[ten](tg.danh_sach()).save(anh, quality=82)
            ma, giay = chay(exe, kq, anh)
            if ma: return "", [f"bảng {ten}: " + pathlib.Path(f"{kq}.loi.txt").read_text("utf-8-sig")]
            o = [[" ".join(" ".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)", c)).split()) for c in re.findall(r"<w:tc>.*?</w:tc>", h)] for h in re.findall(r"<w:tr>.*?</w:tr>", [b for b in re.findall(r"<w:tbl>.*?</w:tbl>", than(kq)) if "tblBorders" in b][0])]
            if [len(h) for h in o] != [4] * 7: return f"bảng {ten}: {o}", [f"bảng {ten}: sai số hàng cột"]
            lech = [(a, b) for x, y in zip(tg.DS_BANG, o) for a, b in zip(x, y) if a != b]
            n, tong, ds = sai([*tg.DS_DAU[0], *tg.DS_DAU[1], *tg.DS_GIUA, *tg.DS_THAN, *sum(tg.DS_BANG, [])], [s for s, _ in doc(kq)])
            if len(lech) > 3 or n / tong > .08: loi.append(f"bảng {ten}: sai {len(lech)} ô, {n}/{tong} từ")
            return f"bảng {ten:13}: lệch {len(lech)}/28 ô, sai {n}/{tong} từ, {giay:.1f} giây {lech} {ds}", loi

        def dien(v):
            ten, muc = v
            anh, kq, loi = tam / f"đơn {ten} {muc[2]}.jpg", RA / f"don-{ten}-{muc[2]}.docx", []
            BIEN[ten](tg.don(muc)).save(anh, quality=82)
            ma, giay = chay(exe, kq, anh)
            if ma: return "", [f"đơn {ten}: " + pathlib.Path(f"{kq}.loi.txt").read_text("utf-8-sig")]
            ra = [s for s, _ in doc(kq)]
            in_ra = [*tg.DON_DAU[0], *tg.DON_DAU[1], "ĐƠN ĐỀ XUẤT", *(s for d in tg.DON for s, _ in d), *tg.DON_CUOI, "Đại tá Trần Văn Mẫu"]
            n, tong, ds = sai(in_ra, ra); thua, _, dt = sai(ra, in_ra)
            xanh = muc == tg.XANH; cho = " ".join(ra).count("……")
            if n / tong > (.06 if xanh else .12) or thua > (6 if xanh else 12) or cho < 8: loi.append(f"đơn {ten}: sai {n}/{tong}, thừa {thua}, {cho} chỗ điền")
            return f"đơn {ten:10} mực {'xanh' if xanh else 'đen '}: sai {n}/{tong} từ in, thừa {thua}, {cho} chỗ điền, {giay:.1f} giây {ds} {dt}", loi

        # Dòng chỉ có ngày tháng hoặc số là chữ in, không được thành “……”. Các dòng liền nhau có thể ghép thành một đoạn.
        def ngan(v):
            ten, bien = v
            anh, kq = tam / f"ngắn {ten}.jpg", RA / f"ngan-{ten}.docx"
            bien(ve(dict(TRANG[0], than=NGAN))).convert("RGB").save(anh, quality=80)
            ma, giay = chay(exe, kq, anh)
            chu = " ".join(s for s, _ in doc(kq)) if not ma else ""
            thieu = [s for s in NGAN if s not in chu]
            return f"dòng ngắn {ten}: thiếu {thieu}, {giay:.1f} giây", [f"dòng ngắn {ten}: {chu}"] if thieu or "……" in chu else []

        # Trang rời: thứ tự, căn giữa, đậm, nghiêng, dấu sao giữ như bản giấy
        def roi(ten):
            anh, kq = tam / f"rời {ten}.jpg", RA / f"roi-{ten}.docx"
            BIEN[ten](tg.roi()).save(anh, quality=82)
            ma, giay = chay(exe, kq, anh)
            if ma: return "", [f"trang rời {ten}: " + pathlib.Path(f"{kq}.loi.txt").read_text("utf-8-sig")]
            x, loi, can = than(kq), [], []
            for s, kieu, g in tg.ROI:
                if g == 2: can[-1] = (can[-1][0] + " " + s, *can[-1][1:])
                else: can.append((s, kieu == "timesbd", kieu == "timesi", g == 1))
            ra = [("".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)", p)), "<w:b/>" in p, "<w:i/>" in p, '"center"' in p) for p in re.findall(r"<w:p>.*?</w:p>", x)]
            n, tong, ds = sai([c[0] for c in can], [r[0] for r in ra])
            if n > (5 if ten == "cong-manh" else 3): loi.append(f"trang rời {ten}: sai {n}/{tong} từ {ds}")
            if "<w:tbl>" in x or [r[1:] for r in ra] != [c[1:] for c in can] or sum(r[0] == "*" for r in ra) != 3: loi.append(f"trang rời {ten}: lệch kiểu {ra}")
            if not pathlib.Path(f"{kq}.do.txt").read_text("utf-8-sig").startswith("trang rời"): loi.append(f"trang rời {ten}: bị coi là văn bản trọn vẹn")
            return f"trang rời {ten}: sai {n}/{tong} từ {ds}, {giay:.1f} giây", loi

        viec = [*((mot, (k, i)) for k in MUC for i in (0, 1)), *((bang, k) for k in BIEN), *((dien, (k, m)) for k in BIEN for m in (tg.XANH, tg.DEN)),
                *((ngan, v) for v in [("scan", scan), ("chup", chup), ("cong", tg.cong)]), *((roi, k) for k in BIEN)]
        with ThreadPoolExecutor(max(2, min(5, (os.cpu_count() or 4) // 4))) as p:
            for dong, loi in p.map(lambda v: v[0](v[1]), viec):
                print(dong); hong += loi
        # Hai trang vào một file, đúng thứ tự
        ma, giay = chay(exe, RA / "hai-trang.docx", tam / "ảnh ro 0.jpg", tam / "ảnh ro 1.jpg")
        chu = " ".join(s for s, _ in doc(RA / "hai-trang.docx")) if not ma else ""
        if not 0 <= chu.find("125/SNV") < chu.find("48/QĐ"): hong.append("hai trang: sai thứ tự")
        print(f"hai trang: {giay:.1f} giây")
        # Ảnh chụp dọc bằng điện thoại: điểm ảnh nằm ngang, hướng ghi trong EXIF
        ex = Image.Exif(); ex[0x112] = 6
        ve(TRANG[0]).rotate(90, expand=True).convert("RGB").save(tam / "exif.jpg", exif=ex)
        ma, _ = chay(exe, RA / "exif.docx", tam / "exif.jpg")
        if ma or "Nghị định số 30/2020" not in " ".join(s for s, _ in doc(RA / "exif.docx")): hong.append("không xoay theo EXIF")
        # PDF scan hai trang, TIFF nhiều trang, trang nằm ngang không có EXIF
        a, b = (scan(ve(x)).convert("RGB") for x in TRANG)
        a.save(tam / "hai trang.pdf", save_all=True, append_images=[b], resolution=200)
        a, b = a.copy(), b.copy()                             # lưu PDF để lại thông số nén trong ảnh, TIFF không nhận
        a.save(tam / "hai trang.tif", save_all=True, append_images=[b])
        a.rotate(90, expand=True).save(tam / "ngang.png")
        for ten, can in (("hai trang.pdf", ["125/SNV", "48/QĐ"]), ("hai trang.tif", ["125/SNV", "48/QĐ"]), ("ngang.png", ["125/SNV", "Nghị định số 30/2020"])):
            ma, giay = chay(exe, RA / (ten + ".docx"), tam / ten)
            chu = " ".join(s for s, _ in doc(RA / (ten + ".docx"))) if not ma else ""
            print(f"{ten}: {giay:.1f} giây")
            if not 0 <= chu.find(can[0]) < chu.find(can[1]): hong.append(f"{ten}: đọc sai")
        # File xấu phải báo lỗi, không ra file Word
        (tam / "gia.jpg").write_text("không phải ảnh", "utf8")
        (tam / "gia.pdf").write_text("không phải pdf", "utf8")
        Image.new("RGB", (1700, 2300), "white").save(tam / "trang.png")
        Image.new("RGB", (300, 300), "white").save(tam / "nho.png")
        for ten in ("gia.jpg", "gia.pdf", "trang.png", "nho.png", "khong-co.png"):
            kq = tam / (ten + ".docx")
            ma, _ = chay(exe, kq, tam / ten)
            loi = pathlib.Path(str(kq) + ".loi.txt")
            print(f"{ten}: {loi.read_text('utf-8-sig') if loi.exists() else 'KHÔNG BÁO'}")
            if ma != 1 or kq.exists() or not loi.exists(): hong.append(f"{ten}: không chặn")
    print("Đạt" if not hong else "HỎNG:\n" + "\n".join(hong))
    sys.exit(bool(hong))


if __name__ == "__main__":
    main()
