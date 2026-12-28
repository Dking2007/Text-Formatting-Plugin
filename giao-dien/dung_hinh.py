"""Dựng hình động cho README: python giao-dien/dung_hinh.py (cần Pillow và Chrome hoặc Edge).

Hình là mô phỏng, chưa quay từ Word. Chữ sai, gợi ý và chữ mã cũ lấy thẳng từ src/chinh_ta.py và src/phong_cu.py.
"""
import base64
import html
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from PIL import Image

GOC = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(GOC / "src"))
import chinh_ta as ct  # noqa: E402
from phong_cu import ma_cu  # noqa: E402

R, C = 960, 540
e = html.escape
CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{width:960px;font:13px/1.4 "Segoe UI",sans-serif;color:#1b2430}
.k{position:relative;width:960px;height:540px;overflow:hidden;background:#dfe2e7}
.k>*,.rb>*{position:absolute}
.tab{left:0;top:0;width:960px;height:28px;background:#f4f5f7;padding:5px 14px;color:#566173;word-spacing:0}
.tab span{margin-right:22px}.tab b{color:#1d4b8f;border-bottom:3px solid #1d4b8f;padding-bottom:3px;font-weight:600}
.rb{left:0;top:28px;width:960px;height:94px;background:#fff;border-bottom:1px solid #c9ced6;font-size:12px}
.lon{height:70px;top:3px;text-align:center;line-height:1.15;border:1px solid transparent;padding-top:3px}.lon img{display:block;margin:0 auto 2px;width:30px;height:30px}
.nho{height:23px;line-height:21px;padding:0 6px;border:1px solid transparent;white-space:nowrap}
.an{background:#cddcf0;border-color:#8fb0dc!important}
.nh{top:75px;font-size:11px;color:#566173;text-align:center}.vach{top:6px;width:1px;height:82px;background:#e2e5ea}
.tt{left:0;top:514px;width:960px;height:26px;background:#f4f5f7;border-top:1px solid #c9ced6;padding:3px 14px;color:#566173;font-size:12.5px}
.tt i{float:right;font-style:normal;color:#7d8796}
.giay{top:136px;height:420px;background:#fff;border:1px solid #cfd3da;font:15.5px/1.32 "Times New Roman",serif;color:#000;padding:22px 34px 0 52px}
.hai{display:grid;grid-template-columns:42fr 58fr;text-align:center;font-size:14px}
.giay p{text-align:justify;text-indent:30px}.giua{text-align:center}
.hang{position:relative}.ra{background:#e4ecf7}
.the{font:600 13px/20px "Segoe UI";color:#1d4b8f;border-left:3px solid #1d4b8f;padding-left:9px;position:absolute;left:calc(100% + 52px);top:0;white-space:nowrap;text-indent:0}
.bang{left:640px;top:136px;width:306px;height:368px;background:#f4f5f7;border:1px solid #7d8796;box-shadow:0 6px 18px rgb(27 36 48/.18)}
.bang>header{background:#fff;height:28px;line-height:27px;padding-left:12px;font-size:12.5px}
.bang h3{font-size:18px;font-weight:600;line-height:1.25}.ghi{color:#566173;font-size:12px}
.dong{display:flex;justify-content:space-between;padding:5px 12px;border-bottom:1px solid #dfe3e8;border-left:4px solid transparent}
.dong.chon{background:#e4ecf7;border-left-color:#1d4b8f}
.sai{color:#b02318;background:#fbe6e3;padding:0 6px;font-size:12px}.xem{color:#805300;background:#fff0cc;padding:0 6px;font-size:12px}.dat{color:#1c6637;background:#e1f1e6;padding:0 6px;font-size:12px}
.nut{display:inline-block;height:26px;line-height:24px;padding:0 12px;border:1px solid #7d8796;background:#fff}.nut.ch{background:#1d4b8f;border-color:#1d4b8f;color:#fff;font-weight:600}.nut.an{background:#163b72}
.den{background:#b5d3f7}.loi{text-decoration:underline wavy #b02318 1.3px;text-underline-offset:3px}
.tro{width:20px;height:26px;z-index:9}
.to{position:relative;width:84px;height:118px;background:#fff;border:1px solid #7d8796;flex:none}.to i{position:absolute;background:#d5dae2}
.o3{display:flex;gap:14px;justify-content:center}.o3 div{border:2px solid #c9ced6;background:#fff;padding:10px 26px 12px;text-align:center;min-width:150px}
.o3 small{display:block;font-size:14px;color:#566173}.o3 b{font-size:44px;font-weight:600;line-height:1.2}
.o3 .x{border-color:#b02318;background:#fbe6e3}.o3 .d{border-color:#1c6637;background:#e1f1e6}
"""


def anh(ten):
    return "data:image/png;base64," + base64.b64encode((GOC / f"src/anh/{ten}.png").read_bytes()).decode()


# Tab: tên -> (x, y, rộng, cao, ảnh). Nhãn và thứ tự theo src/ribbon.xml
NUT = {}
for ten, x, a in (("Tạo văn bản", 8, "tao"), ("Nhận diện", 246, "nhan"), ("Kiểm tra", 566, "kiem"), ("Chuẩn hóa", 636, "chuan"), ("Soát chính tả", 706, "chinhta")):
    NUT[ten] = (x, 3, 68, 70, a)
for x, rong, ds in ((80, 76, ("Công văn", "Quyết định", "Tờ trình")), (158, 76, ("Báo cáo", "Kế hoạch", "Thông báo")),
                    (318, 116, ("Gắn loại ▾", "Chuyển phông cũ", "Đổi số tự động")), (436, 118, ("Dọn khoảng trắng", "Nối dòng bị ngắt")),
                    (790, 124, ("Đọc số ra chữ", "Thông tin đơn vị", "Hướng dẫn"))):
    for i, t in enumerate(ds):
        NUT[t] = (x, 3 + 23 * i, rong, 23, None)


def giua(ten):
    x, y, r, c, a = NUT[ten]
    return x + (r * .5 if a else r * .6), 28 + y + c * .6


def ribbon(an=None):
    s = ""
    for t, (x, y, r, c, a) in NUT.items():
        lop = ("lon" if a else "nho") + (" an" if t == an else "")
        s += f'<div class="{lop}" style="left:{x}px;top:{y}px;width:{r}px">' + (f'<img src="{anh(a)}">' if a else "") + e(t) + "</div>"
    for x, r, t in ((8, 226, "1. Tạo mới"), (246, 308, "1. File cũ"), (566, 208, "2. Soát văn bản"), (790, 124, "Tiện ích")):
        s += f'<div class="nh" style="left:{x}px;width:{r}px">{t}</div>'
    return '<div class="rb">' + s + "".join(f'<div class="vach" style="left:{x}px"></div>' for x in (240, 560, 782)) + "</div>"


def khung(than, tro=None, an=None, bao=""):
    t = f'<svg class="tro" style="left:{tro[0]:.0f}px;top:{tro[1]:.0f}px" viewBox="0 0 20 26"><path d="M2 1v19l5-4 3 8 4-2-3-7h7z" fill="#fff" stroke="#111" stroke-width="1.6"/></svg>' if tro else ""
    return (f'<div class="k"><div class="tab"><span>Trang đầu</span><span>Chèn</span><span>Bố trí</span><span>Xem lại</span><b>Thể thức</b></div>{ribbon(an)}'
            f'{than}<div class="tt"><i>Mô phỏng từ mã nguồn, chưa quay từ Word</i>{e(bao)}</div>{t}</div>')


def di(a, b, n=7):
    """Con trỏ đi từ a tới b, chậm dần về cuối."""
    return [(a[0] + (b[0] - a[0]) * k, a[1] + (b[1] - a[1]) * k) for k in (1 - (1 - i / n) ** 2 for i in range(1, n + 1))]


# ---------- Công văn mẫu ----------
TRAI = [("UBND TỈNH MẪU", ""), ("SỞ VĂN THƯ MẪU", "b"), ("Số: 12/SVT-VP", "")]
PHAI = [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "b"), ("Độc lập - Tự do - Hạnh phúc", "b"), ("Mẫu, ngày 05 tháng 12 năm 2026", "i")]
THAN = ["Để thống nhất việc quản lý văn bản, Sở đề nghị các đơn vị thực hiện nội dung sau.",
        "Rà soát toàn bộ mẫu văn bản đang dùng, thay các mẫu chưa đúng quy định trước ngày 20 tháng 12 năm 2026.",
        "Lưu hồ sơ theo khoản 2 điều 5 của Quy chế, báo cáo kết quả về Văn phòng Sở để tổng hợp./."]
GUI, KY = "Kính gửi: Các phòng, ban trực thuộc.", ("Nơi nhận:", "GIÁM ĐỐC")


def cong_van(xong=99, loi=(), the=0, x=170, rong=620):
    """xong: số dòng đã đổi sang Unicode. loi: lỗi định dạng còn lại. the: số hàng đã nhận ra."""
    dem = [0]

    def d(s, k=""):
        dem[0] += 1
        s = e(s if dem[0] <= xong else ma_cu(s, "tcvn"))
        return f"<{k}>{s}</{k}>" if k else s
    nhan = ["Cơ quan chủ quản · Quốc hiệu", "Cơ quan ban hành · Tiêu ngữ", "Số, ký hiệu · Địa danh", "Kính gửi", "Nội dung", "Nội dung", "Nội dung", "Nơi nhận · Chức vụ"]
    hang = [0]

    def o(noi, lop="", kieu=""):
        """Một hàng của văn bản, kèm nhãn ở lề phải nếu đã nhận ra."""
        hang[0] += 1
        co = hang[0] <= the
        chip = f'<span class="the">{nhan[hang[0] - 1]}</span>' if co else ""
        return f'<div class="{lop} hang {"ra" if co else ""}" style="{kieu}">{noi}{chip}</div>'
    t = [d(s, "" if "dam" in loi and k == "b" else k) for s, k in TRAI]
    p = [d(s, k) for s, k in PHAI]
    s = "".join(o(f"<div>{a}</div><div>{b}</div>", "hai") for a, b in zip(t, p)) + o(d(GUI), "giua", "margin:12px 0")
    for i, c in enumerate(THAN):
        s += o(f'<p style="{"font:14px/1.45 Arial" if i == 1 and "phong" in loi else ""}">{d(c)}</p>', "", "margin-bottom:7px")
    s += o(f'<div style="text-align:left">{d(KY[0], "b")}</div><div>{d(KY[1], "b")}</div>', "hai", "grid-template-columns:45fr 55fr;margin-top:12px")
    le = "padding-left:30px;" if "le" in loi else ""
    return f'<div class="giay" style="left:{x}px;width:{rong}px;{le}">{s}</div>', dem[0]


def canh_phong():
    g, n = cong_van(0)
    nut, bd = giua("Chuyển phông cũ"), (760, 430)
    bao = "Công văn cũ gõ bằng phông .VnTime, máy không có phông này nên chữ bị vỡ"
    k = [(khung(g, bd, bao=bao), 1900)] + [(khung(g, p, bao=bao), 45) for p in di(bd, nut)] + [(khung(g, nut, "Chuyển phông cũ", bao), 260)]
    k += [(khung(cong_van(i)[0], nut, bao="Đang đổi từng đoạn..."), 130) for i in range(1, n + 1)]
    return k + [(khung(cong_van()[0], nut, bao=f"Đã chuyển {n} đoạn sang Times New Roman. Ctrl+Z một lần để hoàn tác."), 3200)]


def bang_kiem(sai, chon=None, an=False):
    LOI = [("dam", "Cơ quan ban hành: chữ đậm", 8, 12), ("le", "Lề trái 25 mm", 12, 40), ("phong", "Nội dung: phông Arial", 12, 53), (None, "Viện dẫn “điều 5”", 12, 66)]
    to = "".join(f'<i style="left:{x}%;top:{y}%;width:{r}%;height:{c}%"></i>' for x, y, r, c in ((8, 6, 32, 4), (48, 6, 42, 9), (25, 27, 50, 5), (10, 82, 28, 8), (56, 82, 30, 10)))
    ds = ""
    for ma, ten, x, y in LOI:
        loai = "xem" if ma is None else "sai" if ma in sai else "dat"
        mau = {"xem": "#e2a520", "sai": "#b02318", "dat": "#63a87a"}[loai]
        to += f'<i style="left:{x}%;top:{y}%;width:{34 if y < 20 else 78}%;height:{5 if y < 20 else 10}%;background:{mau}"></i>'
        ds += f'<div class="dong {"chon" if chon == ma and ma else ""}"><span>{ten}</span><span class="{loai}">{dict(xem="Xem lại", sai="Sai", dat="Đã sửa")[loai]}</span></div>'
    tong, phu = (f"{len(sai)} chỗ sai", "1 chỗ cần bạn xem lại") if sai else ("1 chỗ cần xem lại", "Đã sửa 3 chỗ, chữ không đổi")
    nut = f'<span class="nut ch {"an" if an else ""}">{f"Sửa cả {len(sai)} chỗ sai" if sai else "Xong"}</span>'
    return (f'<div class="bang"><header>Kiểm tra thể thức</header><div style="display:flex;gap:14px;padding:12px;background:#fff;border-bottom:1px solid #c9ced6"><div class="to">{to}</div>'
            f'<div><h3>{tong}</h3><p class="ghi">{phu}</p></div></div>{ds}<div style="position:absolute;right:12px;bottom:12px">{nut}</div></div>')


def canh_kiem():
    L = ("dam", "le", "phong")
    v = lambda the=0, loi=L, **k: cong_van(loi=loi, the=the, x=12, rong=612)[0]
    a, b, c, bd = giua("Nhận diện"), giua("Kiểm tra"), (860, 480), (560, 440)
    bao = "File cũ, chưa biết đoạn nào là gì"
    k = [(khung(v(), bd, bao=bao), 1000)] + [(khung(v(), p, bao=bao), 45) for p in di(bd, a)] + [(khung(v(), a, "Nhận diện", bao), 220)]
    k += [(khung(v(i), a, bao="Nhận diện từng thành phần theo vị trí và cách viết"), 170) for i in range(1, 9)]
    k += [(khung(v(8), a, bao="Đã nhận ra 12 thành phần. Đoạn không chắc thì tool báo, không đoán"), 1300)]
    k += [(khung(v(8), p), 45) for p in di(a, b)] + [(khung(v(8), b, "Kiểm tra"), 220)]
    bao = "Đỏ là sai và sửa được, vàng là cần người xem"
    k += [(khung(v() + bang_kiem(L, m), b, bao=bao), t) for m, t in ((None, 1500), ("dam", 800), ("phong", 800))]
    k += [(khung(v() + bang_kiem(L), p, bao=bao), 45) for p in di(b, c)] + [(khung(v() + bang_kiem(L, an=True), c, bao=bao), 220)]
    for con in (("le", "phong"), ("phong",), ()):
        k.append((khung(v(loi=con) + bang_kiem(con), c, bao="Sửa định dạng, so lại từng chữ"), 380))
    return k + [(khung(v(loi=()) + bang_kiem(()), c, bao="Đã sửa 3 chỗ. Chữ không đổi. Ctrl+Z để hoàn tác."), 3000)]


CAU = ["Các nghành, địa phương đựơc giao xử dụng kinh phí phải báo cáo trước ngày 15 hàng tháng.",
       "Trưòng hợp chậm chễ, đơn vị phải giãi trình bằng văn bản với với Sở.",
       "Không xử dụng kinh phí sai mục đích. Việc giám sát nhập khẩu thực hiện theo quy định."]


def canh_chinh_ta():
    cau, bo, k = list(CAU), giua("Soát chính tả"), []

    def loi():
        gom = {}
        for c in cau:
            for sai, dung in ct.kiem(c):
                gom.setdefault(sai, [dung, 0])[1] += 1
        return gom

    def trang(chon=None, song=True):
        s = ""
        for c in cau:
            c = e(c)
            for w in loi() if song else ():
                c = c.replace(w, f'<span class="{"den" if w == chon else "loi"}">{w}</span>')
            s += f'<p style="font-size:18px;line-height:1.5;margin-bottom:12px">{c}</p>'
        return f'<div class="giay" style="left:12px;width:612px;padding-top:34px">{s}</div>'

    def bang(an=False):
        ds = list(loi().items())
        s = "".join(f'<div class="dong {"chon" if i == 0 else ""}"><span>{w}</span><span class="ghi">{n} chỗ</span></div>' for i, (w, (_, n)) in enumerate(ds))
        duoi = ""
        if ds:
            w, (dung, n) = ds[0]
            hoa = dung[0].upper() + dung[1:] if w[0].isupper() else dung
            duoi = (f'<div style="position:absolute;left:12px;right:12px;bottom:12px"><p class="ghi">Sửa thành</p><div style="border:1px solid #7d8796;background:#fff;padding:3px 8px;margin:2px 0 9px;font-weight:600">{hoa}</div>'
                    f'<span class="nut ch {"an" if an else ""}">{"Sửa chỗ này" if n == 1 else f"Sửa cả {n} chỗ"}</span> <span class="nut">Bỏ qua chữ này</span></div>')
        return (f'<div class="bang"><header>Soát chính tả</header><div style="padding:9px 12px;background:#fff;border-bottom:1px solid #c9ced6"><h3>{f"{len(ds)} chữ nghi sai" if ds else "Không thấy chữ nghi sai"}</h3></div>{s}{duoi}</div>')
    bd, nut = (520, 440), (700, 488)
    k += [(khung(trang(song=False), bd, bao="Bạn duyệt từng chữ, tool không tự sửa"), 1300)] + [(khung(trang(song=False), p), 45) for p in di(bd, bo)]
    k += [(khung(trang(song=False), bo, "Soát chính tả"), 220)]
    chon = next(iter(loi()))
    k += [(khung(trang(chon) + bang(), bo, bao="Bấm một chữ thì Word tới đúng chỗ đó"), 1500)] + [(khung(trang(chon) + bang(), p), 45) for p in di(bo, nut)]
    while loi():
        w, (dung, n) = next(iter(loi().items()))
        k += [(khung(trang(w) + bang(), nut, bao=f"“{w}” → “{dung}”"), 750), (khung(trang(w) + bang(True), nut, bao=f"“{w}” → “{dung}”"), 170)]
        cau[:] = [c.replace(w, dung[0].upper() + dung[1:] if w[0].isupper() else dung) for c in cau]
    return k + [(khung(trang() + bang(), nut, bao="“giám sát nhập khẩu” không bị báo nhầm thành “sáp nhập”"), 3000)]


TEN_THANH = ["ngang", "huyền", "sắc", "hỏi", "ngã", "nặng"]


def canh_luat():
    def man(tu, tieu, o, duoi):
        o3 = "".join(f'<div class="{lop}"><small>{a}</small><b>{b}</b></div>' for a, b, lop in o)
        return (f'<div class="k" style="background:#f4f5f7"><div style="left:0;top:34px;width:960px;text-align:center;font-size:18px;color:#566173">{tieu}</div>'
                f'<div style="left:0;top:66px;width:960px;text-align:center;font-size:84px;font-weight:600;line-height:1.2">{tu}</div><div style="left:0;top:206px;width:960px" class="o3">{o3}</div>'
                f'<div style="left:80px;top:350px;width:800px;text-align:center;font-size:23px;line-height:1.5">{duoi}</div></div>')
    k = []
    for tu in ("nghành", "đựơc"):
        goc, thanh, vt = ct.tach_dau(tu)
        dau, van = ct.tach_phu_am(goc)
        dung = ct.goi_y(tu)
        goc2, _, vt2 = ct.tach_dau(dung)
        dau2, van2 = ct.tach_phu_am(goc2)
        ghep = van in ct.CHO[dau]
        o = lambda a, b, c, d=dau, v=van: [("Phụ âm đầu", d, a), ("Vần", v, b), ("Thanh", TEN_THANH[thanh], c)]
        t = "Tách chữ thành ba phần"
        k += [(man(tu, "Chữ trong văn bản", [], ""), 900), (man(tu, t, o("", "", ""), ""), 1100)]
        if not ghep:
            cho = " ".join(sorted({v[0] for v in ct.CHO[dau]}, key="eêi".find))
            k += [(man(tu, "Tra bảng ghép âm", o("x", "x", ""), f"“{dau}” chỉ đứng trước <b>{', '.join(cho.split())}</b> nên không ghép được với “{van}”"), 2200)]
        else:
            k += [(man(tu, "Ghép âm đúng, xét tới chỗ đặt dấu", o("d", "d", "x"), f"Dấu {TEN_THANH[thanh]} đang ở chữ <b>{goc[vt]}</b>, đúng ra phải ở chữ <b>{goc2[vt2]}</b>"), 2200)]
        k += [(man(f'<span style="color:#1c6637">{dung}</span>', "Thử cách viết gần nhất mà đúng luật", o("d", "d", "d", dau2, van2), "Gợi ý sửa. Người dùng bấm thì mới đổi"), 2000)]
    cum = "sát nhập"
    for sau, tieu, duoi in (("xã", "Tra danh sách cụm hay nhầm", f"“{cum}” nên viết là <b>“{ct.NHAM[cum]}”</b>"),
                            ("khẩu", "Xem cả chữ đứng sau để không báo oan", "“giám sát nhập khẩu” là đúng, tool <b>bỏ qua</b>")):
        assert bool(ct.kiem(f"giám {cum} {sau}")) == (sau == "xã")
        mau = "#b02318" if sau == "xã" else "#1c6637"
        truoc = "giám " if sau == "khẩu" else ""
        k.append((man(f'<span style="font-size:64px">{truoc}<span style="color:{mau}">{cum}</span> {sau}</span>', tieu, [], duoi).replace("top:350px", "top:230px"), 2600))
    return k


def chup(ten, canh):
    ds = canh()
    trinh = next(p for p in (shutil.which("chrome"), shutil.which("google-chrome"), r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                             r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe") if p and Path(p).exists())
    hinh, MOI = [], 24                       # Chrome không chụp được trang quá cao nên chia thành từng tờ 24 khung
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tam:
        for i in range(0, len(ds), MOI):
            to = ds[i:i + MOI]
            f, png = Path(tam, f"{i}.html"), Path(tam, f"{i}.png")
            f.write_text(f'<!DOCTYPE html><html lang="vi"><meta charset="utf-8"><style>{CSS}</style><body>{"".join(x for x, _ in to)}', encoding="utf-8")
            subprocess.run([trinh, "--headless=new", "--disable-gpu", "--hide-scrollbars", f"--user-data-dir={tam}/hs", f"--window-size={R},{C * len(to)}",
                            f"--screenshot={png}", f.as_uri()], check=True, capture_output=True, timeout=60)
            with Image.open(png) as im:
                hinh += [im.convert("RGB").crop((0, C * j, R, C * (j + 1))) for j in range(len(to))]
    mau = Image.new("RGB", (R, C * 3))       # một bảng màu chung để không nháy giữa các khung
    for j, x in enumerate((hinh[0], hinh[len(hinh) * 2 // 3], hinh[-1])):
        mau.paste(x, (0, C * j))
    if ten == "luat-am-tiet":
        hinh = [x.crop((0, 0, R, 440)) for x in hinh]
    bang = mau.quantize(96, dither=Image.Dither.NONE)
    hinh = [x.quantize(palette=bang, dither=Image.Dither.NONE) for x in hinh]
    ra = GOC / f"docs/images/{ten}.gif"
    hinh[0].save(ra, save_all=True, append_images=hinh[1:], duration=[t for _, t in ds], loop=0, optimize=True)
    return f"{ra.name}: {len(ds)} khung, {sum(t for _, t in ds) / 1000:.0f} giây, {ra.stat().st_size // 1024} KB"


if __name__ == "__main__":
    CANH = {"phong-cu": canh_phong, "kiem-tra": canh_kiem, "chinh-ta": canh_chinh_ta, "luat-am-tiet": canh_luat}
    with ThreadPoolExecutor(4) as tp:
        for kq in tp.map(chup, CANH, CANH.values()):
            print(kq)
