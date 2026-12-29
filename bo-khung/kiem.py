"""Kiểm các bộ khung trong thư mục này: python bo-khung/kiem.py. Chạy tự động với mỗi pull request.

Mỗi thư mục con là một bộ, gồm đúng một file .docx (xuất từ ND30) và README.md có dòng "Nguồn:" kèm đường dẫn.
Bản kiểm này độc lập với add-in, nên khóa mới phải thêm ở cả đây lẫn src/ChiaSe.bas, src/Bia.bas.
"""
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NOI = Path(__file__).resolve().parent
sys.path.insert(0, str(NOI.parent / "khung"))
import tao_khung as tk  # noqa: E402

KHUNG = "{urn:nd30:bo-khung}khung"
STYLE = {he["ten"]: set(he["style"]) for he in (tk.HANH_CHINH, tk.DANG)}
MA = re.compile(r"[A-Z][A-Za-z0-9]{0,39}")
SO = re.compile(r"-?\d+(\.\d+)?")
CHO_PHEP = re.compile(r"(\[Content_Types\]\.xml|_rels/\.rels|docProps/(app|core)\.xml|customXml/(item\d+|itemProps\d+)\.xml|customXml/_rels/item\d+\.xml\.rels"
                      r"|word/(document|styles|settings|webSettings|fontTable|numbering|theme/theme1)\.xml|word/_rels/document\.xml\.rels)")
# khóa -> (nhỏ nhất, lớn nhất)
RIENG = {"dam": (0, 1), "ng": (0, 1), "can": (0, 9), "co": (6, 72)}
LOI_VAN = {"thut": (-60, 60), "dong": (-100, 100)}
BIA = {"trai": (-60, 300), "truoc": (0, 300), "trong": (0, 60), "rong": (0, 300), "cao": (0, 300), "cot": (0, 20), "nhieu": (0, 1)}


def trong_khoang(s, k):
    return bool(SO.fullmatch(s)) and k[0] <= float(s) <= k[1]


def khoa_dung(he, k, gt):
    loai, _, duoi = k.partition(".")
    bia = he == "KHAC"
    la_tp = (lambda x: bool(MA.fullmatch(x))) if bia else (lambda x: x in STYLE[he])
    if not duoi or any(ord(c) < 32 for c in gt):
        return False
    if k == "id.file":
        return bool(re.fullmatch(r"[a-z0-9]{2,20}", gt))
    if loai == "le":
        return duoi in ("tren", "duoi", "trai", "phai") and trong_khoang(gt, (1, 80))
    if loai == "phan":
        return la_tp(duoi) and gt == "1"
    if bia and loai == "vien":
        return duoi in ("kieu", "day") and gt.isdigit() and len(gt) <= 3
    if bia and re.fullmatch(r"neo\d", loai):
        return la_tp(duoi) and 0 < len(gt) <= 120
    if not bia and loai == "chu":
        return duoi in ("CoQuanBanHanh", "CoQuanChuQuan", "DiaDanh") and len(gt) <= 200
    if not la_tp(loai):
        return False
    if duoi in RIENG:
        # cỡ chữ của trang bìa có thể là khoảng "20-24"
        cac = gt.split("-") if bia and duoi == "co" else [gt]
        return len(cac) <= 2 and all(trong_khoang(x, RIENG[duoi]) for x in cac)
    if bia:
        return duoi == "phong" and 0 < len(gt) <= 40 or duoi in BIA and trong_khoang(gt, BIA[duoi])
    if loai == "NoiDung" and duoi in LOI_VAN:
        return trong_khoang(gt, LOI_VAN[duoi])
    return loai == "NoiDung" and duoi == "cach" and all(trong_khoang(x, (0, 100)) for x in gt.split("/")) and gt.count("/") == 1


def kiem_chu(s):
    """s: phần ẩn đã giải mã. Trả về danh sách lỗi."""
    dong, loi, dau, so_do, tp = s.split("\n"), [], {}, 0, 0
    if not re.fullmatch(r"ND30-BO-KHUNG\|[12]", dong[0]):
        return ["không phải bộ khung ND30 bản 1 hoặc 2"]
    for x in dong[1:]:
        ten, co, gt = x.partition("|")
        if ten in ("ten", "he", "loai", "cq", "ngay") and co:
            dau[ten] = gt
        elif ten == "tp" and dau.get("he") == "KHAC":
            m = gt.split("|")
            tp += 1
            if len(m) != 4 or not MA.fullmatch(m[0]) or not m[1] or max(map(len, m)) > 200:
                loi.append(f"thành phần sai: {gt[:60]}")
        elif ten == "do" and co:
            so_do += 1
        elif ten == "-" and so_do and dau.get("he") in (*STYLE, "KHAC"):
            k, _, g = gt.partition("=")
            if not khoa_dung(dau["he"], k, g):
                loi.append(f"khóa lạ hoặc số vô lý: {gt[:60]}")
        elif ten == "chinh" and dau.get("he") in (*STYLE, "KHAC"):
            m = re.fullmatch(r"([^=]+)=([01])\|(.*)", gt)
            # chỉ bật tắt thì không kèm số, khi đó thử khóa với một giá trị chắc chắn hợp lệ
            if not m or not any(khoa_dung(dau["he"], m[1], g) for g in ([m[3]] if m[3] else ["1", "12", "6/6"])):
                loi.append(f"quy tắc sai: {gt[:60]}")
        else:
            loi.append(f"dòng lạ: {x[:60]}")
    if dau.get("he") not in (*STYLE, "KHAC") or not dau.get("ten") or not dau.get("loai") or so_do < 2:
        loi.append("thiếu tên, hệ, loại, hoặc học từ ít hơn 2 văn bản")
    if dau.get("he") == "KHAC" and not tp:
        loi.append("bộ trang bìa không có thành phần nào")
    return loi


def kiem_file(f):
    loi, khung = [], []
    try:
        with zipfile.ZipFile(f) as z:
            if sum(x.file_size for x in z.infolist()) > 20_000_000:
                return ["file quá lớn"]
            loi += [f"có phần không được phép: {n}" for n in z.namelist() if not CHO_PHEP.fullmatch(n)]
            for n in z.namelist():
                b = z.read(n)
                if b"<!DOCTYPE" in b or b"<!ENTITY" in b:
                    return [f"{n} có khai báo DTD"]
                if n.endswith(".rels") and b'TargetMode="External"' in b:
                    loi.append(f"{n} trỏ ra ngoài file")
                if n.endswith("core.xml"):
                    loi += [f"còn thông tin người tạo: {x.text[:40]}" for x in ET.fromstring(b).iter() if x.tag.endswith(("creator", "lastModifiedBy")) and x.text]
                if re.fullmatch(r"customXml/item\d+\.xml", n):
                    goc = ET.fromstring(b)
                    if goc.tag == KHUNG:
                        khung.append(goc.text or "")
                    elif goc.tag.endswith("}bo"):           # mẫu đi kèm: cả văn bản Word nằm trong một chuỗi XML
                        if re.search(r"vbaProject|binaryData|TargetMode=\"External\"", goc.text or ""):
                            loi.append(f"{n}: mẫu đi kèm có macro, ảnh hoặc liên kết ngoài")
                    else:
                        loi.append(f"{n}: phần ẩn lạ")
    except (zipfile.BadZipFile, ET.ParseError) as e:
        return [f"file hỏng: {e}"]
    if len(khung) != 1:
        return [*loi, "không có đúng một phần quy tắc"]
    return loi + kiem_chu(re.sub(r"~([0-9A-F]{4})", lambda m: chr(int(m[1], 16)), khung[0]))


def kiem_bo(thu_muc):
    f, gt = list(thu_muc.glob("*.docx")), thu_muc / "README.md"
    la = [x.name for x in thu_muc.iterdir() if x.name != "README.md" and x.suffix != ".docx"]
    if la or len(f) != 1 or not gt.exists():
        return ["mỗi thư mục chỉ gồm một file .docx và README.md"]
    loi = kiem_file(f[0])
    if not re.search(r"^Nguồn:.*https://\S+", gt.read_text(encoding="utf-8"), re.M):
        loi.append('README.md thiếu dòng "Nguồn:" có đường dẫn https')
    return loi


def tu_thu():
    """Bộ kiểm phải bắt được lỗi cài sẵn."""
    tot = "ND30-BO-KHUNG|2\nten|T\nhe|KHAC\nloai|trang bia\ncq|T\nngay|2026-12-30\ntp|TenDeTai|Tên đề tài||\ndo|\n-|TenDeTai.co=24\ndo|\n-|neo1.TenDeTai=?\nchinh|TenDeTai.co=1|20-24"
    assert kiem_chu(tot) == [], kiem_chu(tot)
    for a, b in (("co=24", "co=900"), ("TenDeTai.co=24", "TenDeTai.la=1"), ("TenDeTai.co=24", "nhan.X=1"), ("|KHAC", "|XXXX"), ("KHUNG|2", "KHUNG|9"),
                 ("tp|TenDeTai|Tên đề tài||\n", ""), ("do|\n-|neo1", "-|neo1"), ("1|20-24", "1|20-999"), ("ngay|", "macro|")):
        assert a in tot and kiem_chu(tot.replace(a, b, 1)), (a, b)


if __name__ == "__main__":
    tu_thu()
    hong, bo = 0, sorted(x for x in NOI.iterdir() if x.is_dir() and not x.name.startswith((".", "_")))
    for x in bo:
        loi = kiem_bo(x)
        hong += bool(loi)
        print(f"{'LỖI' if loi else 'Đạt'}: {x.name}", *loi, sep="\n  ")
    print(f"{len(bo) - hong}/{len(bo)} bộ đạt")
    sys.exit(hong > 0)
