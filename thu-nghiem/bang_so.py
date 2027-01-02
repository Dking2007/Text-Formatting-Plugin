"""Thử phần tính của src/BangSo.bas bằng cscript của Windows, không cần Word: python -X utf8 thu-nghiem/bang_so.py [hạt giống | file.docx ...]
Có tên file thì soát các bảng trong file đó và in hết những gì báo."""
import pathlib, random, re, subprocess, sys, tempfile

GOC = pathlib.Path(__file__).resolve().parent.parent
B = lambda s: [[c.strip() for c in h.split("|")] for h in s.strip().split("\n")]
MUA = "TT|Tên hàng|Số lượng|Đơn giá|Thành tiền\n1|Bàn|2|1.500.000|3.000.000\n2|Ghế|10|250.000|2.500.000\n3|Tủ|1|4.000.000|4.000.000\n"
# (bảng, các chỗ phải báo: mã@hàng,cột tính từ 0). Ô ghi < là bị ô bên trái gộp sang.
CA = [
    (MUA + "|Tổng cộng|||9.500.000", ""), (MUA + "|Tổng cộng|||9.550.000", "bang_tong@4,4"), (MUA + "Tổng cộng|<|<|<|9.050.000", "bang_tong@4,4"),
    (MUA.replace("2.500.000", "2.600.000") + "|Tổng cộng|||9.600.000", "bang_tich@2,4"),
    (MUA + "|Cộng|||9.500.000\n|Thuế GTGT 10%|||950.000\n|Tổng cộng|||10.450.000", ""), (MUA + "|Cộng|||9.500.000\n|Thuế GTGT 10%|||950.000\n|Tổng cộng|||10.540.000", "bang_tong@6,4"),
    ("Đơn vị|Nam|Nữ|Tổng số\nPhòng A|3|4|7\nPhòng B|5|2|7\nPhòng C|1|6|7\nTổng số|9|12|21", ""),
    ("Đơn vị|Nam|Nữ|Tổng số\nPhòng A|3|4|7\nPhòng B|5|2|8\nPhòng C|1|6|7\nTổng số|9|12|22", "bang_ngang@2,3,bang_ngang@4,3"),
    ("Đơn vị|Tổng số|Nam|Nữ\nTổng số|21|9|12\nPhòng A|7|3|4\nPhòng B|7|5|2\nPhòng C|7|1|6", ""), ("Đơn vị|Tổng số|Nam|Nữ\nTổng số|21|9|13\nPhòng A|7|3|4\nPhòng B|7|5|2\nPhòng C|7|1|6", "bang_tong@1,3,bang_ngang@1,1"),
    ("TT|Nội dung|Năm 2025|Năm 2026\nI|Xây lắp|30|40\n1|Nhà A|10|15\n2|Nhà B|20|25\nII|Thiết bị|5|6\n1|Máy|5|6\n|Tổng cộng|35|46", ""),
    ("TT|Nội dung|Năm 2025|Năm 2026\nI|Xây lắp|30|40\n1|Nhà A|10|15\n2|Nhà B|20|25\nII|Thiết bị|5|6\n1|Máy|5|6\n|Tổng cộng|35|48", "bang_tong@6,3"),
    ("TT|Nội dung|Kinh phí\nI|Xây lắp|30\n1|Nhà A|10\n2|Nhà B|20\n|Tổng cộng|77", ""),
    ("Phần|Tiền\nA1|5\nA2|6\nCộng mục I|11\nB1|7\nB2|8\nCộng mục II|15\nTổng cộng|26", ""), ("Phần|Tiền\nA1|5\nA2|6\nCộng mục I|12\nB1|7\nB2|8\nCộng mục II|15\nTổng cộng|26", "bang_tong@3,1"),
    ("Tên|Tỷ lệ\nA|40\nB|50\nTổng|100", ""), ("Tên|Tỉ trọng (%)\nA|40,1\nB|50,2\nTổng|100", ""), ("Tên|Điểm bình quân\nA|7\nB|8\nTổng số|7,5", ""),
    ("Tên|Triệu đồng\nA|1,24\nB|1,24\nC|1,24\nTổng|3,7", ""), ("Tên|Triệu đồng\nA|1,24\nB|1,24\nC|1,24\nTổng|3,9", "bang_tong@4,1"),
    ("Name|Tiền\nA|1,250,000\nB|2,500,000\nTổng|3,750,000", ""), ("Name|Tiền\nA|1,250,000\nB|2,500,000\nTổng|3,570,000", "bang_tong@3,1"), ("Tên|Tiền\nA|1,250\nB|2,500\nTổng|3,750", ""), ("Tên|Tiền\nA|1.5\nB|2.5\nTổng|4", ""),
    ("Tên|Số\n(1)|(2)\nA|5\nB|6\nTổng|11", ""), ("TT|Tên|Số\n1|2|3\n1|A|5\n2|B|6\n|Tổng|11", ""), ("Tên|Số người|<\n|2025|2026\nA|5|6\nB|6|7\nTổng|11|13", ""),
    ("Tên|Số\nTổng công ty A|5\nTổng cục B|6\nSở C|7\nTổng cộng|18", ""), ("Tên|Số\nA|5\nTrong đó: nữ|2\nB|6\nTổng cộng|11", ""), ("Tên|Số\nA|5 người\nB|6\nTổng cộng|12", ""),
    ("Tên|Số\nA|-\nB|6\nC|\nD|4\nTổng cộng|10", ""), ("Tên|Tiền\nDoanh thu|100\nGiảm trừ|20\nTổng cộng|80", ""), ("Tên|Ghi\nCộng đồng A|x\nB|y", ""),
    ("TT|Tên|Nam|Nữ\n1|A|3|4\n2|B|5|6\n|Tổng|8|10", ""), ("TT|Tên|Nam|Nữ\n1|A|3|4\n2|B|5|6\n|Tổng|8|11", "bang_tong@3,3"), ("TT|Phòng A|Nam\n1|Phòng B|3\n3|Phòng C|4\n|Tổng|7", ""),
    # Hay gặp trong văn bản hành chính và từng bị báo nhầm
    ("Đơn vị|Kế hoạch|Thực hiện|So với kế hoạch\nA|100|90|90\nB|50|50|100\nTổng cộng|150|140|93", ""),
    ("TT|Nội dung|Số lượng|Đơn giá|Số tháng|Thành tiền\n1|Thuê xe|2|500|1|1.000\n2|Thuê nhà|1|700|1|700\n3|Internet|1|300|3|900\n|Tổng cộng||||2.600", ""),
    ("TT|Hàng|Số lượng|Đơn giá|Thuế|Thành tiền\n1|A|2|100|0|200\n2|B|1|300|0|300\n3|C|1|100|10|110\n|Tổng cộng||||610", ""),
    ("TT|Hàng|Số lượng|Đơn giá|Thành tiền|Thuế\n1|A|2|100|200|0\n2|B|1|300|300|0\n3|C|1|100|110|10\n|Tổng cộng|||610|10", "bang_tich@3,4"),
    ("Đơn vị|Tổng số|Nữ|Đảng viên\nA|10|4|6\nB|8|3|5\nC|12|5|6\nTổng cộng|30|12|17", ""),
    ("Đơn vị tính|Số lượng|Đơn giá|Thành tiền\nA|2|100.000|200\nB|3|100.000|300\nTổng|||500", ""),
]

O = lambda tc="": f"<w:tc><w:tcPr><w:tcW/>{tc}</w:tcPr><w:p/></w:tc>"
XML = "<a><w:tbl><w:tblPr/><w:tr w:rsidR='1'>" + O('<w:vMerge w:val="restart"/>') + O('<w:gridSpan w:val="2"/>') + "</w:tr><w:tr>" + O("<w:vMerge/>") + O() + O() + "</w:tr></w:tbl></a>"


# Cách ghi trong ô, kiểm bằng SoatO
GHI = [
    ("Stt|nội dung|Đơn vị|Kế hoạch|Thực hiện\n1|Buổi diễn|Buổi|20|24\n2.|Giải xã|giải|5|6\n3|Lượt đọc|Lượt|3000|3.200\n04|Lớp|Lớp|5|5", "o_hoa@0,0,o_hoa@0,1,o_hoa@2,2,o_so@3,3,o_stt@2,0,o_stt@4,0"),
    ("STT|Nội dung|Đơn vị\n01|A|kg\n02|B|m2\n10|C|kWh", ""), ("STT|Tên|Số\n1.|An|5\n2.|Ba|6", ""), ("STT|Tên|Số\n1|An|5\n3.|Ba|6", ""),
    ("TT|Năm|Số dân\n1|2025|3.200\n2|2026|4100", "o_so@2,2"), ("TT|Đợt|Số dân\n1|2025|3.200\n2|2026|3.300", ""), ("TT|Mã hàng|Tiền\n1|10234|3.200\n2|10235|3.300", ""),
    ("TT|Tên|Tiền\n1|A|3000\n2|B|4000", ""), ("TT|Tên|Tiền\n1|A|3,200\n2|B|4000", ""), ("TT|Cao|Tiền\n1|1.75|3.200\n2|1.68|4000", ""), ("TT|Số điện thoại|Tiền\n1|0912345678|3.200\n2|0912345679|3.300", ""),
    ("5|6|7\n1|a b|c d", ""), ("TT|Tên|Loại\n1|bàn gỗ|x\n2|ghế gỗ|x\n3|Tủ|x", ""), ("TT|Tên|Tiền\n1|A|12500\n|Tổng|3.250.000", "o_so@1,2"),
]


def vbs(cap, ham="SoatBangSo"):
    """Bỏ kiểu dữ liệu để VBScript đọc được, giữ nguyên luật."""
    ma = (GOC / "src/BangSo.bas").read_text("utf-8").split("' ---------- Phần dùng Word")[0]
    ma = re.sub(r" As (New )?(String|Long|Double|Boolean|Variant|Object)\b", "", ma)
    chuoi = lambda s: '"' + s.replace('"', '""').replace("\n", " ") + '"'
    ra = [ma, "Dim o, f, kq"]
    for b in cap:
        sc = max(map(len, b))
        ra.append(f"ReDim o({len(b)}, {sc})")
        for i, h in enumerate(b):
            cu = ""
            for j, x in enumerate(h):
                if x == "<":
                    ra.append(f"o({i}, {j}) = ChrW(1) & {chuoi(cu)}")
                elif x:
                    cu = x
                    ra.append(f"o({i}, {j}) = {chuoi(x)}")
        ra.append(f"kq = kq & ChrW(-8190) & {ham}(o, {len(b)}, {sc})")
    ra.append(f'If LuoiXml({chuoi(XML)}) <> "0,0,1;0,1,2;1,1,1;1,2,1;" Then kq = "sai lưới ô gộp"')
    ra.append('Set f = CreateObject("Scripting.FileSystemObject").CreateTextFile(WScript.Arguments(0), True, True)\nf.Write kq\nf.Close')
    with tempfile.TemporaryDirectory() as t:
        x, y = pathlib.Path(t, "a.vbs"), pathlib.Path(t, "b.txt")
        x.write_text("\n".join(ra), "utf-16")
        r = subprocess.run(["cscript", "//nologo", str(x), str(y)], capture_output=True, timeout=50)
        if r.returncode or not y.exists():
            sys.exit(r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace"))
        assert "sai lưới" not in y.read_bytes().decode("utf-16"), "đọc sai vị trí ô gộp"
        return [[k.split("\t") for k in b.split("\n") if k] for b in y.read_bytes().decode("utf-16").split("\ue002")[1:]]


def ngau_nhien(r):
    """Bảng đúng, và chính nó với một ô tổng bị sửa. Trả về hai bảng cùng ô đã sửa."""
    hang, cot, le = r.randint(2, 15), r.randint(1, 4), r.choice((0, 0, 1, 2))
    so = [[r.randint(1, 10 ** r.choice((2, 5, 9))) for _ in range(cot)] for _ in range(hang)]
    def viet(v):
        s = str(v).rjust(le + 1, "0")
        n, t = (s[:-le], s[-le:]) if le else (s, "")
        return f"{int(n):,}".replace(",", ".") + ("," + t if le else "")
    dau = ["TT", "Nội dung"] + [f"Nguồn {j}" for j in range(cot)]
    than = [[str(i + 1), "Mục"] + [viet(v) for v in h] for i, h in enumerate(so)]
    tong = [sum(h[j] for h in so) for j in range(cot)]
    dong = lambda t: ["", "Tổng cộng"] + [viet(v) for v in t]
    j = r.randrange(cot)
    hong = tong[:]
    hong[j] += r.choice((-1, 1)) * r.randint(hang + 2, hang + 10 ** 4)
    if hong[j] <= 0:
        hong[j] = tong[j] + hang + 7
    tren = r.random() < 0.3
    ghep = lambda t: [dau] + ([dong(t)] + than if tren else than + [dong(t)])
    return ghep(tong), ghep(hong), f"bang_tong@{1 if tren else hang + 1},{j + 2}"


if __name__ == "__main__":
    if sys.argv[1:] and not sys.argv[1].isdigit():
        import docx
        for f in sys.argv[1:]:
            ds = []
            for t in docx.Document(f).tables:
                b = []
                for h in t.rows:
                    d, truoc = [], None
                    for c in h.cells:
                        d.append("<" if c._tc is truoc else c.text)
                        truoc = c._tc
                    b.append(d)
                ds.append(b)
            for i, k in enumerate(vbs(ds) if ds else []):
                for x in k:
                    print(pathlib.Path(f).name, "bảng", i + 1, x, ds[i][int(x[0])][int(x[1])])
            print(pathlib.Path(f).name, len(ds), "bảng")
        sys.exit()
    r = random.Random(int(sys.argv[1]) if len(sys.argv) > 1 else 30)
    cap = [(B(b), can) for b, can in CA]
    for _ in range(200):
        dung, hong, cho = ngau_nhien(r)
        cap += [(dung, ""), (hong, cho)]
    sai = 0
    for (b, can), k in zip(cap, vbs([b for b, _ in cap])):
        ra = ",".join(f"{x[2]}@{x[0]},{x[1]}" for x in k)
        if ra != can:
            sai += 1
            if sai < 9:
                print("SAI", b, "cần", can or "không báo", "ra", k)
    for (b, can), k in zip(GHI, vbs([B(b) for b, _ in GHI], "SoatO")):
        ra = ",".join(f"{x[2]}@{x[0]},{x[1]}" for x in k)
        if ra != can:
            sai += 1
            print("SAI ô", b, "cần", can or "không báo", "ra", ra)
    print(f"{len(cap) + len(GHI) - sai}/{len(cap) + len(GHI)} ca đạt")
    sys.exit(sai > 0)
