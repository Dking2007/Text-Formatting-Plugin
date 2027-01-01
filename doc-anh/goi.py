"""Dựng thư mục ND30-docanh: ND30.DocAnh.dll (khung trong Word), Tesseract, dữ liệu tiếng Việt, giấy phép. Rồi ghép với phat-hanh/ND30.zip
thành ND30-day-du.zip cạnh thư mục đó. Chỉ chạy trên Windows.

python -X utf8 doc-anh/goi.py <thư mục Tesseract đã cài hoặc đã bung> <thư mục ra> [vie.traineddata]
Không đưa vie.traineddata thì tải từ kho chính thức. Mọi file tải về đều được so mã SHA-256.
"""
import hashlib, pathlib, shutil, subprocess, sys, urllib.request, zipfile

DAY = pathlib.Path(__file__).resolve().parent
NET = r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319" + "\\"
WINMD = r"C:\Windows\System32\WinMetadata" + "\\"
LOI = ["Nan.cs", "BoCuc.cs", "VePdf.cs", "BoDoc.cs", "KieuChu.cs", "DocAnh.cs"]
VIE = ("https://raw.githubusercontent.com/tesseract-ocr/tessdata_best/main/vie.traineddata",
       "b6b49293d95d0b6dbd8780174627e82c75be957b6f4ed9862155540d6b00bb45")
# tesseract.exe và đúng những thư viện nó cần, không lấy công cụ huấn luyện
FILE = """tesseract.exe libtesseract-5.dll libleptonica-6.dll libarchive-13.dll libtiff-6.dll libc++.dll libwebp-7.dll
libzstd.dll liblzma-5.dll libLerc.dll libjpeg-8.dll libdeflate.dll libz-1.dll libsharpyuv-0.dll
libiconv-2.dll libbz2-1.dll libb2-1.dll liblz4.dll
libgif-7.dll libopenjp2-7.dll libpng16-16.dll zlib1.dll libwebpmux-3.dll""".split()

# Thiếu file này thì Tesseract hỏng khi thư mục cài có dấu, ví dụ tên người dùng Windows là tiếng Việt. Cần Windows 10 bản 1903 trở lên.
UTF8 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0"><application xmlns="urn:schemas-microsoft-com:asm.v3"><windowsSettings>
<activeCodePage xmlns="http://schemas.microsoft.com/SMI/2019/WindowsSettings">UTF-8</activeCodePage></windowsSettings></application></assembly>
"""


def bien_dich(ra, them, kieu, may="anycpu"):
    """Biên dịch lõi đọc ảnh cùng các file trong "them" bằng csc có sẵn trong Windows."""
    lib = [NET + f"System.Runtime{x}.dll" for x in ("", ".WindowsRuntime", ".InteropServices.WindowsRuntime")] + [WINMD + f"Windows.{x}.winmd" for x in ("Foundation", "Storage", "Data")]
    r = subprocess.run([NET + "csc.exe", "/nologo", f"/target:{kieu}", f"/platform:{may}", "/optimize", "/codepage:65001", f"/resource:{DAY / 'cap-chu.txt'},cap-chu.txt", f"/out:{ra}", *("/r:" + x for x in lib),
                        "/r:System.IO.Compression.dll", "/r:System.Drawing.dll", "/r:System.Windows.Forms.dll", "/r:Microsoft.CSharp.dll", *(str(DAY / f) for f in LOI + them)], capture_output=True)
    if r.returncode:
        sys.exit(r.stdout.decode("utf8", "replace"))


def khong_mang(ra):
    """Tesseract đòi libcurl để tải ảnh từ web. Thay bằng file cùng tên không làm gì, để phần đọc ảnh không còn thư viện tải mạng."""
    r = subprocess.run([NET + "ilasm.exe", "/nologo", "/quiet", "/dll", "/x64", "/pe64", f"/output={ra}", "KhongMang.il"], cwd=DAY, capture_output=True)
    if r.returncode:
        sys.exit(r.stdout.decode("utf8", "replace"))


def main():
    nguon, ra = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]).resolve()
    if ra.exists():
        sys.exit(f"{ra} đã có, xóa hoặc chọn thư mục khác")
    (ra / "tesseract").mkdir(parents=True)
    (ra / "tessdata").mkdir()
    for f in FILE:
        shutil.copyfile(nguon / f, ra / "tesseract" / f)
    khong_mang(ra / "tesseract/libcurl-4.dll")
    (ra / "tesseract/tesseract.exe.manifest").write_text(UTF8, "utf8")
    shutil.copyfile(nguon / "doc/LICENSE", ra / "tesseract/LICENSE")
    shutil.copyfile(nguon / "doc/sbom.spdx.json", ra / "tesseract/sbom.spdx.json")
    shutil.copyfile(DAY / "GIAY-PHEP.txt", ra / "GIAY-PHEP.txt")
    b = pathlib.Path(sys.argv[3]).read_bytes() if len(sys.argv) > 3 else urllib.request.urlopen(VIE[0], timeout=120).read()
    if hashlib.sha256(b).hexdigest() != VIE[1]:
        sys.exit("vie.traineddata không đúng mã SHA-256")
    (ra / "tessdata/vie.traineddata").write_bytes(b)
    bien_dich(ra / "ND30.DocAnh.dll", ["Khung.cs"], "library")
    with zipfile.ZipFile(DAY.parent / "phat-hanh/ND30.zip") as nhe, zipfile.ZipFile(ra.parent / "ND30-day-du.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for x in nhe.infolist():
            z.writestr(x, nhe.read(x), zipfile.ZIP_DEFLATED)
        for f in sorted(ra.rglob("*")):
            if f.is_file():
                z.write(f, "ND30-docanh/" + f.relative_to(ra).as_posix())
    print(f"Đã dựng {ra}, {sum(f.stat().st_size for f in ra.rglob('*') if f.is_file()) / 1e6:.0f} MB")


if __name__ == "__main__":
    main()
