"""Thử phần chữ của src/MauThuan.bas bằng cscript của Windows, không cần Word: python -X utf8 thu-nghiem/mau_thuan.py [file.docx|.md ...]
Có tên file thì soát các file đó và in hết những gì báo."""
import pathlib, re, subprocess, sys, tempfile

GOC = pathlib.Path(__file__).resolve().parent.parent
# (các đoạn, mã phải báo)
CA = [
    (["Số tiền 1.250.000 đồng (Bằng chữ: Một triệu hai trăm năm mươi nghìn đồng chẵn)."], ""),
    (["Số tiền 1.250.000 đồng (Bằng chữ: Một triệu năm trăm hai mươi nghìn đồng)."], "tien_chu"),
    (["Kinh phí 2.000.000.000.000 đồng (bằng chữ: hai nghìn tỷ đồng)."], ""),
    (["Kinh phí 2.300.000.000.000 đồng (bằng chữ: hai nghìn tỷ ba trăm tỷ đồng)", "2.300.000.000.000 đồng (bằng chữ: hai nghìn ba trăm tỷ đồng)"], ""),
    (["Kinh phí 1.005.000.000 VNĐ (bằng chữ: một tỷ không trăm linh năm triệu đồng)."], ""),
    (["Kinh phí 105.000 đồng (bằng chữ: một trăm lẻ năm ngàn đồng)", "15.000 đồng (bằng chữ: mười lăm nghìn đồng)"], ""),
    (["Kinh phí 1.200.000 đồng (bằng chữ: một triệu hai)."], ""),
    (["Kinh phí 1,5 triệu đồng (bằng chữ: một triệu năm trăm nghìn đồng)."], ""),
    (["Kinh phí 21.000 đồng (bằng chữ: hai mươi mốt nghìn đồng); 24.000 đồng (bằng chữ: hai mươi lăm nghìn đồng)"], "tien_chu"),
    (["Họp ngày 31 tháng 4 năm 2026."], "ngay_sai"), (["Họp ngày 29/02/2026."], "ngay_sai"), (["Họp ngày 29/02/2028."], ""),
    (["Hạn nộp 15/13/2026"], "ngay_sai"), (["Ngày 29 tháng 02 hằng năm nhuận"], ""),
    (["Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ; tỷ lệ 45/60"], ""),
    (["Trong 24 tháng 12 đơn vị hoàn thành"], ""), (["..., ngày    tháng    năm 2026"], ""),
    (["Vào 8 giờ, thứ Tư, ngày 30 tháng 12 năm 2026."], ""), (["Vào 8 giờ, thứ Năm, ngày 30 tháng 12 năm 2026."], "thu_ngay"),
    (["Chủ nhật (03/01/2027)"], ""), (["Sáng thứ 2, ngày 03/01/2027"], "thu_ngay"),
    (["Họp thứ Hai, ngày 05/3/2026"], "thu_ngay"), (["Mời họp thứ hai, ngày 05/3/2026"], "thu_ngay"), (["Họp thứ Năm, ngày 05/3/2026"], ""),
    (["Cuộc họp thứ hai, ngày 05/3/2026", "Phiên họp thứ Hai, ngày 05/3/2026"], ""),
    (["Hội nghị lần thứ hai, ngày 30/12/2026"], ""), (["Kỳ họp thứ Hai, ngày 30/12/2026"], ""), (["Đây là nội dung thứ hai, ngày 30/12/2026 đã thống nhất"], ""),
    (["Thực hiện từ ngày 20/3/2026 đến ngày 15/3/2026."], "han_nguoc"), (["Từ ngày 01 tháng 01 năm 2026 đến hết ngày 31 tháng 12 năm 2026"], ""),
    (["Theo Quyết định ngày 20/3/2026 đến ngày 15/3/2026"], ""),
    (["Điều 1. Phạm vi", "Điều 2. Tổ chức theo Điều 5 Quy chế này", "Điều 3. Hiệu lực"], "dan_dieu"),
    (["Điều 1. Phạm vi", "Điều 2. Theo Điều 15 Luật Lưu trữ và Điều 1 Quyết định này"], ""),
    (["Theo Điều 9 Quyết định này"], ""),
    (["Điều 1 : Phạm vi", "Điều 2 . Theo Điều 1 Quyết định này", "Điều 3. Theo Điều 2 Quyết định này"], ""),
    (["Điều 1 : Phạm vi", "Điều 2. Theo Điều 5 Quyết định này"], "dan_dieu"),
    (["Nội dung tại Phụ lục III kèm theo Quyết định này", "Phụ lục I", "Phụ lục II"], "dan_phu_luc"),
    (["Nội dung tại Phụ lục II ban hành kèm theo Quyết định này; Phụ lục V Nghị định 30/2020/NĐ-CP", "PHỤ LỤC I", "PHỤ LỤC II"], ""),
    (["Nội dung tại Phụ lục III kèm theo Quyết định này"], ""),
]


def vbs(ds):
    """Bỏ kiểu dữ liệu để VBScript đọc được, giữ nguyên luật."""
    ma = (GOC / "src/MauThuan.bas").read_text("utf-8").split("' ---------- Phần dùng Word")[0]
    ma = re.sub(r" As (New )?(String|Long|Double|Boolean|Variant)\b", "", ma)
    ma = re.sub(r"\b(Mid|Left|Right|LCase|UCase|Trim|RTrim)\$", r"\1", ma).replace("10000#", "10000")
    chuoi = lambda s: '"' + s.replace('"', '""').replace("\n", " ").replace("\r", " ") + '"'
    ra = [ma, "Dim ds, f, kq"]
    for i, d in enumerate(ds):
        ra += [f"ReDim ds({len(d) - 1})", *(f"ds({k}) = {chuoi(s)}" for k, s in enumerate(d)), f'kq = kq & "#{i}" & vbLf & SoatMauThuan(ds)']
    ra.append('Set f = CreateObject("Scripting.FileSystemObject").CreateTextFile(WScript.Arguments(0), True, True)\nf.Write kq\nf.Close')
    with tempfile.TemporaryDirectory() as t:
        a, b = pathlib.Path(t, "a.vbs"), pathlib.Path(t, "b.txt")
        a.write_text("\n".join(ra), "utf-16")
        r = subprocess.run(["cscript", "//nologo", str(a), str(b)], capture_output=True, timeout=60)
        if r.returncode or not b.exists():
            sys.exit(r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace"))
        return [k.split("\n", 1)[1].splitlines() for k in b.read_text("utf-16").split("#")[1:]]


def doc_file(f):
    if f.endswith((".docx", ".dotx")):
        import docx
        from docx.oxml.ns import qn
        if f.endswith(".dotx"):
            import io, zipfile
            o = io.BytesIO()
            with zipfile.ZipFile(f) as z, zipfile.ZipFile(o, "w") as m:
                for n in z.namelist():
                    m.writestr(n, z.read(n).replace(b"template.main+xml", b"document.main+xml"))
            f = o
        return ["".join(t.text or "" for t in p.iter(qn("w:t"))) for p in docx.Document(f).element.body.iter(qn("w:p"))] or [""]
    return pathlib.Path(f).read_text("utf-8").splitlines() or [""]


if len(sys.argv) > 1:
    ds = [doc_file(f) for f in sys.argv[1:]]
    kq = vbs(ds)
    for f, d, k in zip(sys.argv[1:], ds, kq):
        for x in k:
            m = x.split("\t")
            print(pathlib.Path(f).name, "|", m[3], "|", d[int(m[0])][int(m[1]) - 1:int(m[1]) - 1 + int(m[2])], "|", m[5])
    print(f"{len(ds)} file, {sum(map(len, ds))} đoạn, {sum(map(len, kq))} chỗ báo")
else:
    sai = 0
    for (d, can), k in zip(CA, vbs([d for d, _ in CA])):
        ra = ",".join(x.split("\t")[3] for x in k)
        if ra != can:
            sai += 1
            print("SAI", d, "cần", can or "không báo", "ra", k)
    print(f"{len(CA) - sai}/{len(CA)} ca đạt")
    sys.exit(sai > 0)
