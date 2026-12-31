"""Thử phần chữ của src/SoSanh.bas bằng cscript của Windows, không cần Word: python -X utf8 thu-nghiem/so_sanh.py [hạt giống]
Ngoài các ca viết tay còn sửa ngẫu nhiên văn bản rồi đòi: không báo thừa, không bỏ sót từ nào, số nào đổi cũng phải được gọi là đổi số."""
import collections, pathlib, random, re, subprocess, sys, tempfile

GOC = pathlib.Path(__file__).resolve().parent.parent
MO, DONG = "\ue000", "\ue001"
D = ["Căn cứ Luật Lưu trữ ngày 21 tháng 6 năm 2024;", "Điều 1. Phê duyệt kinh phí 125.000.000 đồng cho Văn phòng.",
     "Điều 2. Các đơn vị nộp báo cáo trước ngày 15/3/2027.", "Điều 3. Quyết định có hiệu lực từ ngày ký."]
# (bản trước, bản sau, các loại phải báo theo thứ tự)
CA = [
    (D, D, ""), ([], D[:1], "them"), (D[:1], [], "bot"), ([], [], ""),
    (D, D[:1] + ["Điều 1. Phê duyệt kinh phí 152.000.000 đồng cho Văn phòng."] + D[2:], "so"),
    (D, D[:2] + ["Điều 2. Các đơn vị nộp báo cáo trước ngày 25/3/2027."] + D[3:], "so"),
    (["Kinh phí 5 triệu đồng cho cả năm."], ["Kinh phí 5 tỷ đồng cho cả năm."], "so"),
    (["Tăng 5 % so với năm trước."], ["Tăng 5 so với năm trước."], "so"),
    (D, D[:3] + ["Điều 3. Quyết định không có hiệu lực từ ngày ký."], "chu"),
    (["Giao Văn phòng, thực hiện."], ["Giao văn phòng thực hiện."], "nho"),
    (["Kinh phí 5.000, giao Văn phòng."], ["Kinh phí 5.000 giao Văn phòng."], "nho"),
    (["Kinh phí 5.000 giao Văn phòng."], ["Kinh phí 50.00 giao Văn phòng."], "so"),
    (["“Độc lập” –  Tự do\u00a0- Hạnh phúc"], ['"Độc lập" - Tự do — Hạnh phúc'], ""),
    (D, D[:2] + ["Điều 2a. Giao Phòng Kế toán theo dõi."] + D[2:], "them"), (D, D[:2] + D[3:], "bot"),
    (D, [D[0], D[2], D[1], D[3]], "chuyen"),
    (["Số lượng", "5", "7", "9"], ["Số lượng", "5", "8", "9"], "so"), (["1.200", "300", "Tổng"], ["1.250", "310", "Tổng"], "so,so"),
    (["Nơi nhận:", "Trần Văn A"], ["Nơi nhận:", "Lê Thị B"], "chu"),
    (["Lưu văn thư./."], ["Lưu văn thư."], "nho"),
    (["Hoàn thành trong 05 ngày."], ["Hoàn thành trong 5 ngày."], "so"),
    (["Đoạn này nói về việc họp giao ban đầu tuần của cơ quan."], ["Kinh phí lấy từ nguồn ngân sách nhà nước cấp năm nay cho đơn vị."], "bot,them"),
]


def vbs(cap):
    """Bỏ kiểu dữ liệu để VBScript đọc được, giữ nguyên luật."""
    ma = (GOC / "src/SoSanh.bas").read_text("utf-8").split("' ---------- Phần dùng Word")[0]
    ma = re.sub(r" As (New )?(String|Long|Double|Boolean|Variant|Object|Document)\b", "", ma)
    chuoi = lambda s: '"' + s.replace('"', '""') + '"'
    ra = [ma, "Dim da, db, f, kq"]
    for a, b in cap:
        for t, d in (("da", a), ("db", b)):
            ra += [f"ReDim {t}({len(d)})", *(f"{t}({k}) = GonChu({chuoi(s)})" for k, s in enumerate(d))]
        ra.append(f'kq = kq & ChrW(-8190) & SoHaiBan(da, {len(a)}, db, {len(b)})')
    ra.append('Set f = CreateObject("Scripting.FileSystemObject").CreateTextFile(WScript.Arguments(0), True, True)\nf.Write kq\nf.Close')
    with tempfile.TemporaryDirectory() as t:
        x, y = pathlib.Path(t, "a.vbs"), pathlib.Path(t, "b.txt")
        x.write_text("\n".join(ra), "utf-16")
        r = subprocess.run(["cscript", "//nologo", str(x), str(y)], capture_output=True, timeout=50)
        if r.returncode or not y.exists():
            sys.exit(r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace"))
        return [[k.split("\t") for k in b.split("\n") if k] for b in y.read_bytes().decode("utf-16").split("\ue002")[1:]]


def ngau_nhien(r):
    tu = "giao văn phòng chủ trì phối hợp các đơn vị thực hiện kế hoạch ngày 15 tháng 3 năm 2027 kinh phí 5.000 triệu đồng, báo cáo; Điều 7 theo quy định.".split()
    a = [" ".join(r.choices(tu, k=r.choice((1, 3, 8, 25)))) for _ in range(r.randint(1, 14))]
    b = [x.split() for x in a]
    for _ in range(r.randint(0, 5)):
        v = r.randrange(6)
        i = r.randrange(len(b)) if b else 0
        if v == 0 or not b:
            b.insert(i, r.choices(tu, k=9))
        elif v == 1:
            del b[i]
        elif v == 2:
            b.insert(r.randrange(len(b)), b.pop(i))
        elif v == 3:
            b[i].insert(r.randint(0, len(b[i])), r.choice(tu))
        elif v == 4 and len(b[i]) > 1:
            del b[i][r.randrange(len(b[i]))]
        else:
            b[i][r.randrange(len(b[i]))] = r.choice(tu)
    return a, [" ".join(x) for x in b]


def soi(a, b, kq):
    """Bản trước, bỏ các từ báo bớt, thêm các từ báo thêm, phải ra đúng các từ của bản sau. Đoạn không được báo phải còn nguyên, đúng thứ tự."""
    dem = lambda ds: collections.Counter(w for s in ds for w in s.split())
    trong = lambda s: re.findall(f"{MO}(.*?){DONG}", s)
    x = dem(a) - collections.Counter()
    x.subtract(dem(t for k in kq for t in trong(k[3])))
    x.update(dem(t for k in kq for t in trong(k[4])))
    if {k: v for k, v in x.items() if v} != dict(dem(b)):
        return "sót hoặc thừa từ"
    ia, ib = {int(k[1]) for k in kq}, {int(k[2]) for k in kq}
    if [s for i, s in enumerate(a) if i not in ia] != [s for i, s in enumerate(b) if i not in ib]:
        return "có đoạn khác mà không báo"
    if a == b and kq:
        return "hai bản giống nhau mà vẫn báo"
    so = lambda s: [w.strip(".,;") for t in trong(s) for w in t.split() if re.search(r"\d|triệu", w)]
    for k in kq:
        if k[0] in ("chu", "nho") and so(k[3]) != so(k[4]):
            return "đổi số mà không gọi là đổi số"
        if k[0] == "chuyen" and a[int(k[1])] != b[int(k[2])]:
            return "báo chuyển chỗ mà chữ khác nhau"


if __name__ == "__main__":
    r = random.Random(int(sys.argv[1]) if len(sys.argv) > 1 else 30)
    ngau = [ngau_nhien(r) for _ in range(400)]
    kq = vbs([(a, b) for a, b, _ in CA] + ngau)
    sai = 0
    for (a, b, can), k in zip(CA, kq):
        if ",".join(x[0] for x in k) != can:
            sai += 1
            print("SAI", a, b, "cần", can or "không báo", "ra", k)
    for (a, b), k in zip(ngau, kq[len(CA):]):
        loi = soi(a, b, k)
        if loi:
            sai += 1
            if sai < 4:
                print("SAI", loi, a, b, k)
    print(f"{len(kq) - sai}/{len(kq)} ca đạt")
    sys.exit(sai > 0)
