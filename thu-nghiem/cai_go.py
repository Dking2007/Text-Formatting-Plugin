"""Thử cài rồi gỡ bằng đúng hai file .cmd trong phat-hanh/ND30.zip: python -X utf8 thu-nghiem/cai_go.py (chỉ chạy trên Windows)

Chạy trên hồ sơ người dùng giả và nhánh registry riêng, không đụng bản cài thật và không cần Word.
"""
import os
import shutil
import subprocess
import tempfile
import winreg
import zipfile
from pathlib import Path

GOC = Path(__file__).resolve().parent.parent
NHANH = rf"Software\ND30thu{os.getpid()}"
CAI, GO = "Cai-dat-ND30.cmd", "Go-cai-dat-ND30.cmd"
MUC_GO = r"\Microsoft\Windows\CurrentVersion\Uninstall\ND30"
RIENG = r"\VB and VBA Program Settings\ND30-AddIn"
ADDIN = r"\Microsoft\Office\Word\Addins\ND30.DocAnh"


def doc(khoa, ten=""):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, NHANH + khoa) as k:
            return winreg.QueryValueEx(k, ten)[0]
    except OSError:
        return None


def khoa_con(khoa=""):
    """Mọi khóa có giá trị nằm dưới nhánh thử."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, NHANH + khoa) as k:
            con, gia_tri, _ = winreg.QueryInfoKey(k)
            ten = [winreg.EnumKey(k, i) for i in range(con)]
    except OSError:
        return []
    return ([khoa] if gia_tri else []) + [x for t in ten for x in khoa_con(khoa + "\\" + t)]


def xoa_nhanh(khoa=NHANH):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, khoa) as k:
            ten = [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
    except OSError:
        return
    for t in ten:
        xoa_nhanh(khoa + "\\" + t)
    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, khoa)


class May:
    """Một máy giả. Tên thư mục có dấu, dấu cách và ngoặc như tên tài khoản hay gặp."""

    def __init__(self, tam, ten):
        xoa_nhanh()
        self.goc = Path(tam) / f"{ten} Nguyễn Văn (A) & B"
        self.goi, self.ao = self.goc / "goi", self.goc / "AppData/Roaming"
        self.dia = self.goc / "AppData/Local"
        self.kho, self.mau = self.ao / "Microsoft/Word/STARTUP", self.ao / "Microsoft/Templates"
        for d in (self.goi, self.ao, self.dia, self.goc / "Desktop", self.goc / "tam"):
            d.mkdir(parents=True)
        with zipfile.ZipFile(GOC / "phat-hanh/ND30.zip") as z:
            z.extractall(self.goi)
        (self.goi / "ND30-docanh/tessdata").mkdir(parents=True)
        (self.goi / "ND30-docanh/ND30.DocAnh.dll").write_bytes(b"MZ gia")
        (self.goi / "ND30-docanh/tessdata/vie.traineddata").write_bytes(b"gia")
        for f in (CAI, GO):
            s = (self.goi / f).read_text("ascii")
            assert "WINWORD.EXE" in s and r"HKCU\Software" in s
            self.ghi(f, s.replace("WINWORD.EXE", "ND30KHONGCO.EXE").replace(r"HKCU\Software", "HKCU\\" + NHANH))

    def ghi(self, f, s):
        (self.goi / f).write_text(s, "ascii", newline="\r\n")

    def chay(self, f, go_vao="\n", lenh=None):
        mt = dict(os.environ, APPDATA=str(self.ao), LOCALAPPDATA=str(self.dia), USERPROFILE=str(self.goc), OneDrive=str(self.goc), TEMP=str(self.goc / "tam"))
        r = subprocess.run(lenh or f'cmd.exe /d /c ""{self.goi / f}""', input=(go_vao + "\n" * 5).encode(), env=mt, capture_output=True, timeout=120)
        return r.returncode, (r.stdout + r.stderr).decode("ascii", "replace")

    def con_file(self):
        return sorted(p.relative_to(self.goc).as_posix() for d in (self.ao, self.dia) for p in d.rglob("*") if p.is_file())


def thu_het(tam):
    # 1. Cài, tạo đồ của người dùng, gỡ từ mục trong Windows sau khi đã xóa thư mục giải nén, chọn giữ
    m = May(tam, "1")
    cu = m.dia / "ND30-docanh/tesseract/libssh2-1.dll"       # bản trước để lại, nay không dùng
    cu.parent.mkdir(parents=True)
    cu.write_bytes(b"cu")
    ma, chu = m.chay(CAI)
    assert not cu.exists()
    assert ma == 0 and "[!]" not in chu.replace("[!] KHONG THAY MICROSOFT WORD", "") and "[TU CHOI]" not in chu, chu
    assert (m.kho / "ND30.dotm").read_bytes() == (m.goi / "ND30.dotm").read_bytes()
    assert len(list(m.mau.glob("ND30-*.dotx"))) == len(list((m.goi / "ND30-khung").glob("ND30-*.dotx"))) > 60
    assert doc(ADDIN, "LoadBehavior") == 0 and doc(MUC_GO, "DisplayVersion") not in (None, "0.0.0")
    for w in ("", r"\Wow6432Node"):
        for so, lop in ((1, "NoiVoiWord"), (2, "KhungDocAnh")):
            k = rf"\Classes{w}\CLSID\{{6D8F3C52-0E0B-4C56-9A53-2D1F7C3B300{so}}}\InprocServer32"
            assert doc(k) == "mscoree.dll" and doc(k, "Class") == lop
            assert doc(k, "CodeBase") == "file:///" + (m.dia / "ND30-docanh/ND30.DocAnh.dll").as_posix(), doc(k, "CodeBase")
    cua = [m.mau / "ND30mau-123.dotx", m.mau / "Normal.dotm", m.mau / "MW1.dotm", m.kho / "khac.dotm", m.kho / "ND30-khung/rieng/giay-moi.dotx",
           m.kho / "ND30-khung/dang/ghi-chu.txt"]
    for f in cua:
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_bytes(b"cua nguoi dung")
    winreg.SetValue(winreg.HKEY_CURRENT_USER, NHANH + RIENG, winreg.REG_SZ, "x")
    winreg.SetValue(winreg.HKEY_CURRENT_USER, NHANH + r"\Microsoft\Office\Word\Addins\Khac", winreg.REG_SZ, "x")
    lenh = doc(MUC_GO, "UninstallString")
    shutil.rmtree(m.goi)
    ma, chu = m.chay(None, "\n", lenh)
    assert "[OK] Da go ND30" in chu and "Da giu mau" in chu and "[SOT]" not in chu, chu
    assert m.con_file() == sorted(f.relative_to(m.goc).as_posix() for f in cua), m.con_file()
    assert not (m.dia / "ND30").exists() and not (m.dia / "ND30-docanh").exists()
    assert khoa_con() == [r"\Microsoft\Office\Word\Addins\Khac", RIENG], khoa_con()

    # 2. Cài đè lên bản đang có, rồi gỡ và chọn xóa cả đồ riêng
    m = May(tam, "2")
    m.chay(CAI)
    ma, chu = m.chay(CAI)
    assert ma == 0 and "[TU CHOI]" not in chu, chu
    for f in (m.mau / "ND30mau-123.dotx", m.mau / "Normal.dotm", m.kho / "ND30-khung/rieng/giay-moi.dotx"):
        f.write_bytes(b"x")
    winreg.SetValue(winreg.HKEY_CURRENT_USER, NHANH + RIENG, winreg.REG_SZ, "x")
    ma, chu = m.chay(GO, "xoa\n")
    assert "Da xoa ca mau" in chu, chu
    assert m.con_file() == ["AppData/Roaming/Microsoft/Templates/Normal.dotm"] and khoa_con() == [], (m.con_file(), khoa_con())
    ma, chu = m.chay(GO)      # gỡ lần nữa trên máy đã sạch
    assert "[OK] Da go ND30" in chu and "[SOT]" not in chu, chu

    # 3. Khai báo bị từ chối: nói rõ mục nào, không báo đã xong, hỏi thử lại
    m = May(tam, "3")
    that = (m.goi / CAI).read_text("ascii")
    assert that.count(r"\Microsoft\Office\Word\Addins") == 1
    m.ghi(CAI, that.replace(rf"HKCU\{NHANH}\Microsoft\Office\Word\Addins", r"HKXX\Addins"))
    ma, chu = m.chay(CAI, "l\n\n")
    assert ma == 0 and chu.count("Windows tu choi") == 2 and "[TU CHOI] HKXX" in chu and "Da dat khung doc anh" not in chu, chu
    m.ghi(CAI, that)
    ma, chu = m.chay(CAI)
    assert "Da dat khung doc anh" in chu, chu

    # 4. File đang bị giữ: báo còn sót, giữ mục gỡ để chạy lại được
    with open(m.kho / "ND30.dotm", "rb"):
        ma, chu = m.chay(GO)
    assert ma == 1 and "CHUA GO HET" in chu and "[OK]" not in chu and doc(MUC_GO, "UninstallString"), chu
    ma, chu = m.chay(GO)
    assert "[OK] Da go ND30" in chu and m.con_file() == [] and khoa_con() == [], (chu, m.con_file(), khoa_con())


with tempfile.TemporaryDirectory() as tam:
    try:
        thu_het(tam)
    finally:
        xoa_nhanh()
print("Đạt: cài, cài đè, gỡ giữ đồ riêng, gỡ xóa hết, bị từ chối, file bị giữ")
