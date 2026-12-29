"""Rà các lỗi Word từ chối biên dịch mà LibreOffice bỏ qua: dòng quá dài, sai số tham số, biến ByRef khác kiểu, tên bị che."""
import re


def gop(m):
    return re.sub(r" _\r?\n\s*", " ", m)


def bo_chu(x):
    return re.sub(r'"(?:[^"]|"")*"', '""', x).split("'")[0]


def tach(s):
    """Tách theo dấu phẩy ở ngoài ngoặc."""
    ra, sau, c = [], 0, ""
    for h in s:
        sau += (h == "(") - (h == ")")
        if h == "," and sau == 0:
            ra.append(c.strip())
            c = ""
        else:
            c += h
    return ra + [c.strip()] if c.strip() or ra else ra


def tham_so(s):
    kq = []
    for a in tach(s):
        k = re.match(r"(Optional )?(ByVal |ByRef )?(\w+)(\(\))?(?: As (?:New )?([\w.]+))?", a)
        kq.append((k[2] == "ByVal ", k[3].lower(), (k[5] or "Variant") + (k[4] or ""), bool(k[1])))
    return kq


def bien(s):
    kq = {}
    for x in re.findall(r"(?:Dim|Private|Public|Static) (?!Function|Sub|Const|WithEvents)(.*)", s):
        for a in tach(x):
            k = re.match(r"(\w+)(\([^)]*\))?(?: As (?:New )?([\w.]+))?", a)
            if k:
                kq[k[1].lower()] = (k[3] or "Variant") + ("()" if k[2] else "")
    return kq


def ra(modules):
    """modules: (tên, loại, mã). Trả về danh sách lỗi."""
    loi, ma, ham = [], {}, []
    for t, _, m in modules:
        loi += [f"{t}:{i} dòng dài {len(x)} ký tự, Word chỉ nhận 1023" for i, x in enumerate(m.splitlines(), 1) if len(x) > 1000]
        if re.search(r"(?: _\r?\n.*){25}", m):
            loi.append(f"{t}: nối quá 24 dòng")
        ma[t] = "\n".join(map(bo_chu, gop(m).splitlines()))
        for k in re.finditer(r"^(Private |Public )?(Function|Sub) (\w+)\((.*?)\)(?: As \w+)?\s*$(.*?)^End \2", ma[t], re.M | re.S):
            ham.append((t, k[3], k[1] != "Private ", tham_so(k[4]), k[5]))
    for t, n, _, pa, than in ham:
        dau = re.split(r"^(?:Private |Public )?(?:Function|Sub) ", ma[t], maxsplit=1, flags=re.M)[0]
        cuc = {**bien(than), **{a: k for _, a, k, _ in pa}}
        v = {**bien(dau), **cuc}
        loi += [f"{t}.{n}: {a} khai báo hai lần" for _, a, _, _ in pa if a in bien(than)]
        for dong in than.splitlines():
            for k in re.finditer(r"(?<![.\w])(\w+)(\(| )", dong):
                ten = k[1].lower()
                ung = [x for x in ham if x[1].lower() == ten and (x[0] == t or x[2])]
                if not ung:
                    continue
                if ten in cuc and ten != n.lower():
                    loi.append(f"{t}.{n}: biến {k[1]} che mất hàm cùng tên")
                    continue
                s = dong[k.end():]
                if k[2] == "(":
                    sau = i = 0
                    while i < len(s) and sau >= 0:
                        sau += (s[i] == "(") - (s[i] == ")")
                        i += 1
                    s = s[:i - 1]
                elif re.match(r"\s*(=|<|>|&|And|Or|Then|\+|-)", s) or not re.search(r"(^|Then|Else|:)\s*$", dong[:k.start()]):
                    continue
                else:
                    s = re.split(r": |\bElse\b", s)[0]
                gui, nhan = tach(s), ([x for x in ung if x[0] == t] or ung)[0][3]
                if not sum(not p[3] for p in nhan) <= len(gui) <= len(nhan):
                    loi.append(f"{t}.{n}: gọi {k[1]} sai số tham số")
                for a, p in zip(gui, nhan):
                    kieu = v.get(a.lower())
                    phan = re.fullmatch(r"(\w+)\(.*\)", a)      # phần tử của biến Variant cũng bị Word coi là sai kiểu
                    if phan and v.get(phan[1].lower()) == "Variant":
                        kieu = "Variant"
                    if kieu and not p[0] and p[2] != "Variant" and kieu != p[2]:
                        loi.append(f"{t}.{n}: gọi {k[1]}, {a} là {kieu} nhưng cần {p[2]}")
    return loi
