"""Luật âm tiết tiếng Việt và các cụm hay viết nhầm. Tự lập, không lấy từ bộ từ điển nào.

dong_goi.py đưa các bảng này vào add-in. Hàm kiem() là bản Python của ChinhTa.bas, dùng để thử và đo báo nhầm.
"""
import itertools
import re
import unicodedata

VAN = """a ac ach ai am an ang anh ao ap at au ay ăc ăm ăn ăng ăp ăt âc âm ân âng âp ât âu ây
e ec em en eng eo ep et ê êch êm ên ênh êp êt êu i ia ich im in inh ip it iu iêc iêm iên iêng iêp iêt iêu y
o oc oi om on ong op ot oa oac oach oai oam oan oang oanh oao oap oat oay oăc oăm oăn oăng oăt oe oem oen oeo oet oong ooc
ô ôc ôi ôm ôn ông ôp ôt ơ ơi ơm ơn ơp ơt u ua uc ui um un ung up ut uân uâng uât uây uê uêch uênh uôc uôi uôm uôn uông uôt
uơ uy uya uych uyên uyêt uynh uyt uyu uyn uyp ư ưa ưc ưi ưm ưng ưt ưu ươc ươi ươm ươn ương ươp ươt ươu""".split()
VAN_Y = "yêm yên yêng yêt yêu".split()
VAN_QU = """a ac ach ai an ang anh ao at au ay ăc ăm ăn ăng ăp ăt ân âng ât âu ây e en eo et ê êch ên ênh êt êu
i ít y ych yên yêt ynh yt yu ơ ôc""".replace("ít", "it").split()
DAU = "b ch d đ h kh l m n nh p ph r s t th tr v x".split()


def _nhom():
    khac = lambda bo: [v for v in VAN if v[0] not in bo]
    chi = lambda giu: [v for v in VAN if v[0] in giu]
    bang = {"": [v for v in VAN if not v.startswith("iê")] + VAN_Y, "c": khac("eêiy"), "k": chi("eêiy"), "gh": chi("eêi"),
            "ngh": chi("eêi"), "g": khac("eêiy"), "ng": khac("eêiy"), "gi": ["", "n", "êng"] + khac("iy"), "qu": VAN_QU}
    return bang | {d: VAN for d in DAU}


CHO = _nhom()      # phụ âm đầu -> các vần ghép được

# Không đưa vào các cụm nằm lọt trong cụm đúng: "năng xuất" (khả năng xuất khẩu), "sơ xuất" (hồ sơ xuất cảnh),
# "công xuất", "xúc tích", "cũng cố", "dàng buộc", "xã thải"
NHAM = dict(x.split(">") for x in """xử dụng>sử dụng|sử lý>xử lý|sử lí>xử lí|sử phạt>xử phạt|bổ xung>bổ sung|sát nhập>sáp nhập|xát nhập>sáp nhập
chỉnh chu>chỉn chu|thăm quan>tham quan|xắp xếp>sắp xếp|sắp sếp>sắp xếp|xắp sếp>sắp xếp|suất sắc>xuất sắc|xuất xắc>xuất sắc
lãi xuất>lãi suất|hiệu xuất>hiệu suất|áp xuất>áp suất|xác xuất>xác suất|sản suất>sản xuất
đề suất>đề xuất|đột suất>đột xuất|kiểm xoát>kiểm soát|rà xoát>rà soát|khảo xát>khảo sát|giám xát>giám sát
chia xẻ>chia sẻ|cọ sát>cọ xát|xuyên xuốt>xuyên suốt|trong xuốt>trong suốt|xuốt quá>suốt quá|tranh dành>tranh giành
che dấu>che giấu|cất dấu>cất giấu|dấu diếm>giấu giếm|kỹ niệm>kỷ niệm|kỹ luật>kỷ luật|kỹ cương>kỷ cương|kỷ thuật>kỹ thuật|kỷ năng>kỹ năng
thế kỹ>thế kỷ|mạnh mẻ>mạnh mẽ|vui vẽ>vui vẻ|sẳn sàng>sẵn sàng|vỉnh viễn>vĩnh viễn|lảnh đạo>lãnh đạo|lảnh thổ>lãnh thổ|bảo lảnh>bảo lãnh
bảo đãm>bảo đảm|đãm bảo>đảm bảo|đãm nhiệm>đảm nhiệm|sữa đổi>sửa đổi|sữa chữa>sửa chữa|sửa chửa>sửa chữa|sữa chửa>sửa chữa
chử ký>chữ ký|chử viết>chữ viết|nghĩ phép>nghỉ phép|nghĩ hưu>nghỉ hưu|nghĩ việc>nghỉ việc|nghĩ lễ>nghỉ lễ|suy nghỉ>suy nghĩ|ý nghỉa>ý nghĩa
kết quã>kết quả|hiệu quã>hiệu quả|giãi quyết>giải quyết|giãi pháp>giải pháp|giãi trình>giải trình|giãi thích>giải thích|hướng dẩn>hướng dẫn
mâu thuẩn>mâu thuẫn|tiêu chuẫn>tiêu chuẩn|chuẫn bị>chuẩn bị|khẫn trương>khẩn trương|khã năng>khả năng|thũ tục>thủ tục|thũ trưởng>thủ trưởng
trưỡng phòng>trưởng phòng|quãn lý>quản lý|bão vệ>bảo vệ|bão đảm>bảo đảm|bảo hiễm>bảo hiểm|nguy hiễm>nguy hiểm|kiễm tra>kiểm tra
kiễm soát>kiểm soát|triễn khai>triển khai|phát triễn>phát triển|địa điễm>địa điểm|thời điễm>thời điểm|đặc điễm>đặc điểm|cơ quang>cơ quan
liên quang>liên quan|trãi qua>trải qua|vô hình chung>vô hình trung|tựu chung>tựu trung|đọc giả>độc giả|câu truyện>câu chuyện
chính xát>chính xác|chuyễn đổi>chuyển đổi|luân chuyễn>luân chuyển|vận chuyễn>vận chuyển|trân thành>chân thành|chân trọng>trân trọng
trao dồi>trau dồi|chậm chễ>chậm trễ|chau dồi>trau dồi|chao đổi>trao đổi|trú trọng>chú trọng|trú ý>chú ý|nổ lực>nỗ lực|nỗi bật>nổi bật|xả hội>xã hội
cỗ phần>cổ phần|cỗ vũ>cổ vũ|hổ trợ>hỗ trợ|cãi cách>cải cách|cãi thiện>cải thiện|cãi tạo>cải tạo
rõ dàng>rõ ràng|rễ dàng>dễ dàng|thời hạng>thời hạn|thực hiên>thực hiện|nhiệm vũ>nhiệm vụ|nghĩa vũ>nghĩa vụ
trách nhiêm>trách nhiệm|quyết đinh>quyết định|đề nghi>đề nghị|kiến nghi>kiến nghị|hội nghi>hội nghị|nghi định>nghị định|nghi quyết>nghị quyết
cũa>của|nhửng>những|củ thể>cụ thể|cụ thễ>cụ thể|có thễ>có thể|tập thễ>tập thể|đã giử>đã giữ|giử gìn>giữ gìn|gìn giử>gìn giữ|lưu giử>lưu giữ
biễu mẫu>biểu mẫu|biễu đồ>biểu đồ|biễu quyết>biểu quyết|đại biễu>đại biểu|tiêu biễu>tiêu biểu|phát biễu>phát biểu|mẫu củ>mẫu cũ
rủi do>rủi ro|lý gio>lý do|bao gồn>bao gồm|đồng trí>đồng chí|tiết kiệp>tiết kiệm
nghành>ngành|sảy ra>xảy ra|bàn dao>bàn giao|trùng nắp>trùng lắp""".replace("\n", "|").split("|"))
# Quên dấu thanh, mà tiếng đó chỉ có một cách điền
NHAM |= dict(x.split(">") for x in """viêc>việc|đươc>được|quyêt>quyết|thưc>thực|hoăc>hoặc|trươc>trước|nươc>nước|chưc>chức|tôt>tốt|môt>một
rât>rất|nhât>nhất|luât>luật|cuôc>cuộc|quôc>quốc|xuât>xuất|đât>đất|chât>chất|thuât>thuật|biêt>biết|tiêp>tiếp|nghiêp>nghiệp|câp>cấp|hơp>hợp
thuôc>thuộc|buôc>buộc""".replace("\n", "|").split("|"))
# Tiếng đứng sau làm cụm thành đúng: giám sát nhập khẩu, lịch sử lý luận, thăm quan chức, chống bão đảm bảo
SAU_DUNG = "khẩu cảnh kho liệu học hàng luận thuyết chức bảo sinh".split()
TEN_RIENG = "đắk lắk kạn krông kơ".split()      # địa danh không theo luật âm tiết
LAP = "của các và là cho được trong những với để theo tại đã về có khi này".split()

# Tên phải viết hoa đúng như thế này, cụm dài đứng trước. Không đưa vào tên nằm lọt trong lời văn thường khi bỏ hoa:
# "công nghệ an toàn", "tương lai châu Á", "tham gia lai tạo", "chiều cao bằng", "nông lâm đồng bộ", "an ninh bình thường"
TEN_HOA = """Mặt trận Tổ quốc Việt Nam|Cộng hòa xã hội chủ nghĩa Việt Nam|Đảng Cộng sản Việt Nam|Ủy ban nhân dân|Uỷ ban nhân dân|Hội đồng nhân dân|Tòa án nhân dân
Thủ tướng Chính phủ|Chính phủ|Quốc hội|Bộ Chính trị|Liên hợp quốc|Việt Nam|Hồ Chí Minh|Hà Nội|Đà Nẵng|Hải Phòng|Cần Thơ
An Giang|Bắc Giang|Bắc Kạn|Bắc Ninh|Bạc Liêu|Bến Tre|Bình Định|Bình Phước|Bình Thuận|Cà Mau|Đắk Lắk|Đắk Nông|Đồng Nai|Đồng Tháp|Hà Giang|Hà Tĩnh
Hậu Giang|Hưng Yên|Khánh Hòa|Kiên Giang|Kon Tum|Lạng Sơn|Lào Cai|Ninh Thuận|Phú Thọ|Phú Yên|Quảng Bình|Quảng Nam|Quảng Ngãi|Quảng Ninh|Quảng Trị
Sóc Trăng|Tây Ninh|Thái Nguyên|Tiền Giang|Trà Vinh|Tuyên Quang|Vĩnh Long|Vĩnh Phúc|Yên Bái
tỉnh Nghệ An|tỉnh Lâm Đồng|tỉnh Gia Lai|tỉnh Hòa Bình|tỉnh Cao Bằng|tỉnh Nam Định|tỉnh Thanh Hóa|tỉnh Ninh Bình|tỉnh Bình Dương
tỉnh Thái Bình|tỉnh Hải Dương|tỉnh Lai Châu|tỉnh Điện Biên""".replace("\n", "|").split("|")
LOAI_CO_SO = "nghị định|thông tư|quyết định|nghị quyết|chỉ thị|công văn|công điện|tờ trình|thông báo|pháp lệnh".split("|")   # "nghị định số 30"

_THANH = {"\u0300": 1, "\u0301": 2, "\u0309": 3, "\u0303": 4, "\u0323": 5}


def tach_dau(tu):
    """"đựơc" -> ("đươc", 5, 1): chữ không thanh, thanh, vị trí chữ mang thanh."""
    ra, thanh, vi_tri = "", 0, -1
    for c in unicodedata.normalize("NFD", tu.lower()):
        if c in _THANH:
            if thanh:
                return tu, -1, -1
            thanh, vi_tri = _THANH[c], len(unicodedata.normalize("NFC", ra)) - 1
        else:
            ra += c
    return unicodedata.normalize("NFC", ra), thanh, vi_tri


def tach_phu_am(goc):
    for n in (3, 2, 1, 0):
        if goc[:n] in CHO and len(goc) >= n:
            return goc[:n], goc[n:]


def cho_dat(dau, van):
    """Các vị trí được đặt thanh, tính từ đầu chữ. Vị trí đầu tiên là cách nên dùng."""
    if dau == "gi" and van in ("", "n"):
        return [1]
    mu = [i for i, c in enumerate(van) if c in "ăâêôơư"]
    if mu:
        return [len(dau) + mu[-1]]
    n = next((i for i, c in enumerate(van) if c not in "aeiouy"), len(van))
    if n == 1:
        return [len(dau)]
    if n == 2 and len(van) == 2:
        return [len(dau), len(dau) + 1] if van in ("oa", "oe", "uy") else [len(dau)]
    return [len(dau) + 1]


def hop_le(tu):
    goc, thanh, vi_tri = tach_dau(tu)
    if thanh < 0:
        return False
    dau, van = tach_phu_am(goc)
    if van not in CHO[dau] or (van.endswith(("c", "ch", "p", "t")) and thanh not in (2, 5)):
        return False
    return not thanh or vi_tri in cho_dat(dau, van)


SUA = [("", ""), ("ngh", "ng"), ("ng", "ngh"), ("gh", "g"), ("g", "gh"), ("k", "c"), ("c", "k"), ("dd", "đ"), ("ưo", "ươ"), ("uơ", "ươ")]


def goi_y(tu):
    """Chỉ gợi ý khi chắc: đặt sai chỗ dấu thanh, nhầm ng/ngh, g/gh, c/k, sót dd, ưo."""
    goc, thanh, _ = tach_dau(tu)
    for a, b in SUA:
        if thanh < 0 or not (goc.startswith(a) if len(a) != 2 or a.isascii() else a in goc):
            continue
        moi = goc.replace(a, b, 1) if a else goc
        dau, van = tach_phu_am(moi)
        if van in CHO[dau]:
            if thanh:
                i = cho_dat(dau, van)[0]
                moi = unicodedata.normalize("NFC", moi[:i + 1] + next(k for k, v in _THANH.items() if v == thanh) + moi[i + 1:])
            if moi != tu.lower() and hop_le(moi):
                return moi
    return ""


def kiem(chu):
    """Danh sách (chỗ sai, gợi ý) trong một đoạn."""
    ra, truoc, dau_cau = [], "", True
    cac_cum = unicodedata.normalize("NFC", chu).split()
    for k, cum in enumerate(cac_cum):
        if len(cum) > 3 and cum.endswith("./."):      # dấu hết văn bản dính vào chữ cuối
            cum = cum[:-3]
        ke = "".join(itertools.takewhile(str.isalpha, "".join(cac_cum[k + 1:k + 2]).lower()))
        if cum in (".", "./.") and truoc:
            ra.append((f"{truoc} .", truoc + "."))
        if any(c.isdigit() or c in "@/\\_" for c in cum):
            truoc, dau_cau = "", False
            continue
        if cum[0] in ",;:!?" and truoc:
            ra.append((f"{truoc} {cum[0]}", truoc + cum[0]))
        elif cum[0] == "." and truoc and cum[1:3].isalpha() and cum[1:3].istitle() and len(cum) > 2:      # "nhà nước .Các đơn vị"
            ra.append((f"{truoc} .", truoc + ". "))
        elif (cum[0] in ",;" or cum == ".") and k and (cac_cum[k - 1][-1] == ")" or cac_cum[k - 1][-1].isdigit()):      # "31/4/2026 ," và "(để báo cáo) ;"
            ra.append((f"{cac_cum[k - 1][-1]} {cum[0]}", cac_cum[k - 1][-1] + cum[0]))
        tu = ""
        for n, c in enumerate(cum + "\0"):
            if c.isalpha():
                tu += c
                continue
            if tu:
                t = tu.lower()
                if t in NHAM:
                    ra.append((tu, NHAM[t]))
                elif f"{truoc} {tu}".lower() in NHAM and not (c == "\0" and ke in SAU_DUNG):
                    ra.append((f"{truoc} {tu}", NHAM[f"{truoc} {tu}".lower()]))
                elif t in LAP and truoc.lower() == t:
                    ra.append((f"{truoc} {tu}", truoc))
                elif not hop_le(tu) and not bo_qua(tu, dau_cau) and "-" not in (c, cum[n - len(tu) - 1:n - len(tu)]):      # Mát-xcơ-va
                    ra.append((tu, goi_y(tu)))
                truoc, tu, dau_cau = tu, "", False
            if c != "\0":
                sau = next((x for x in cum[n + 1:].split(",") if x), "") if c in ",;" else ""
                sau = "".join(itertools.takewhile(str.isalpha, sau))
                if truoc and sau and not (truoc + sau).isascii():
                    ra.append((f"{truoc}{c}{sau}", f"{truoc}{c} {sau}"))
                truoc = ""
        if cum[-1] in ".:!?":
            dau_cau = True
    return ra


def viet_hoa(chu, truoc=""):
    """Chỗ phải viết hoa theo Phụ lục II Nghị định 30: tên riêng, đầu câu, đầu đoạn. truoc là đoạn đứng trên, "" thì không xét đầu đoạn."""
    chu = unicodedata.normalize("NFC", chu)
    ra, thuong = [], chu.lower()
    for ten in TEN_HOA:
        for m in re.finditer(rf"(?<!\w){ten.lower()}(?!\w)", thuong):
            goc = chu[m.start():m.end()]
            thuong = thuong[:m.start()] + "#" * len(goc) + thuong[m.end():]
            if ten[:5] == "tỉnh ":
                goc, dung = goc[5:], ten[5:]
            else:
                dung = ten
            if goc != dung and not goc.isupper() and not (dung == "Chính phủ" and chu[:m.start()].lower().endswith("phi ")):
                ra.append((goc, dung))
    for loai in LOAI_CO_SO:
        ra += [(f"{loai} số", f"{loai[0].upper()}{loai[1:]} số") for _ in re.finditer(rf"(?<!\w){loai} số \d", chu)]
    for m in re.finditer(r"(?<![\w.])(\w{2,})([.?!]) (\w+)(?=[ ,])", chu):
        a, dau, b = m.groups()
        if a.islower() and b.islower() and hop_le(a) and hop_le(b):
            ra.append((m[0], f"{a}{dau} {b[0].upper()}{b[1:]}"))
    m = re.match(r"[ \t\xa0]*((?:[a-zđ]\)|\d+[.)]|[-+]) )?(\w+)(?= )", chu)
    if m and (m[1] or truoc.rstrip()[-1:] in tuple(".;:!?/")) and m[2].islower() and hop_le(m[2]):
        ra.append((m[2], m[2][0].upper() + m[2][1:]))
    return ra


def bo_qua(tu, dau_cau):
    """Chữ nước ngoài, chữ viết tắt, tên riêng: không kết luận được bằng luật âm tiết."""
    if tu.isascii() or len(tu) == 1 or tu.lower() in TEN_RIENG:
        return True
    if tu.isupper():
        return all(c in "ĐƯ" or c.isascii() for c in tu)      # UBND, HĐND, BCHTƯ
    # Tên riêng: chỉ báo khi sai mỗi chỗ đặt dấu thanh
    return tu[0].isupper() and not dau_cau and tach_dau(goi_y(tu))[0] != tach_dau(tu)[0]
