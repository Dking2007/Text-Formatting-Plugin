# Add-in ND30, bản v0.7.0 chạy thử

**Mới thử trên một máy** (Word 16.0, Windows 11), mọi bài tự kiểm đều đạt. Lần đầu hãy bấm **Tự kiểm**, rồi thử với bản sao của văn bản.

## Cài

Cần Word trên Windows.

1. Tải `ND30-day-du.zip` (có đọc ảnh) hoặc `ND30.zip` (gói nhẹ) ở mục [Releases](https://github.com/Dking2007/Text-Formatting-Plugin/releases). Bấm chuột phải vào file, chọn **Giải nén tất cả**.
2. Đóng hết cửa sổ Word.
3. Mở thư mục vừa giải nén, chạy `Cai-dat-ND30.cmd`. Đây là file chữ, mở bằng Notepad xem được nó làm gì. Nó chỉ chép file và đọc vài thông tin về Word, không sửa cài đặt nào.
4. Mở Microsoft Word. Tab **Thể thức** nằm sau tab Xem lại.

Nếu máy không cho chạy file `.cmd` thì cài tay: nhấn `Windows + R`, dán `%APPDATA%\Microsoft\Word\Startup` rồi Enter, chép `ND30.dotm` vào đó. Rồi mở `%APPDATA%\Microsoft\Templates` và chép các file `ND30-*.dotx` trong thư mục `ND30-khung` vào. Để sai chỗ thì Word chặn khung tải từ mạng.

### Không thấy tab Thể thức

1. **Đang mở bằng chương trình nào?** ND30 chỉ chạy trong Microsoft Word trên Windows. Biểu tượng hay tên cửa sổ là WPS Office thì tab không hiện.
2. **Word đã nạp ND30 chưa?** Vào Tệp, Tùy chọn, Phần bổ trợ (File, Options, Add-ins), tìm `ND30.dotm`.
   - Có trong danh sách đang hoạt động: vào Tùy chọn, Tùy chỉnh Ribbon, xem **Thể thức** có bị bỏ dấu chọn không.
   - Có trong danh sách bị tắt (Disabled): ở ô Quản lý chọn mục Disabled Items, bấm Đi, chọn ND30 rồi bấm Bật.
   - Không có: chạy lại `Cai-dat-ND30.cmd` và đọc các dòng có dấu `[!]`.
3. **Xem Word có báo lỗi gì:** Tùy chọn, Nâng cao, mục Chung, đánh dấu "Hiển thị lỗi giao diện người dùng của bổ trợ" (Show add-in user interface errors), rồi mở lại Word.
4. Vẫn không được thì mở Issue, kèm ảnh cửa sổ cài, ảnh trang Phần bổ trợ và phiên bản Word.

Gỡ phần đọc ảnh: xóa thư mục `%LOCALAPPDATA%\ND30-docanh` và biểu tượng Ảnh thành văn bản trên màn hình nền.

Gỡ add-in: đóng Word, xóa `ND30.dotm` và thư mục `ND30-khung` trong Startup, xóa các file `ND30-*.dotx` trong Templates.

Đừng bật "Enable all macros" hay tắt phần mềm diệt virus để cài. Nếu máy cơ quan chặn, hãy hỏi bộ phận CNTT. Nếu Word báo lỗi, mở Issue kèm ảnh chụp thông báo và phiên bản Word. Đừng gửi công văn thật.

## Dùng

- **Tạo văn bản:** chọn trong 64 khung, điền thông tin, kể cả Kính gửi và Nơi nhận. Lần đầu tool hỏi tên đơn vị, chỉ lưu trên máy.
- **Gợi ý khi soạn** (từ bản 0.11.0): nhắc cách soạn phần đang đặt con trỏ. Gõ xong một đoạn rồi bấm Enter thì báo chỗ sai của đoạn đó, bấm **Sửa** để sửa, **Bỏ qua** để không nhắc nữa. Bấm nút để bật tắt cho văn bản đang mở, bấm mũi tên cạnh nút để chọn chế độ chung.
- **Ảnh thành văn bản** (gói đầy đủ, từ bản 0.12.0): mở biểu tượng trên màn hình nền, hoặc kéo ảnh thả vào biểu tượng đó. Nhiều trang thì đặt tên file theo thứ tự. Dò từng dòng với ảnh, sửa ngay trong ô, rồi bấm **Mở trong Word**. File Word nằm cạnh ảnh đầu tiên, không ghi đè file có sẵn. Trong Word bấm **Xử lý văn bản**.
- **Chuyển phông cũ:** cho file gõ bằng `.VnTime`, `VNI-Times`. Làm trước Nhận diện, rồi đọc lại một lượt.
- **Đổi số tự động:** cho file có số thứ tự do Word tự đánh. Làm trước Nhận diện.
- **Nhận diện (file cũ):** tìm từng thành phần của văn bản để kiểm được đủ. Đoạn không chắc thì báo, bạn bấm **Gắn loại** để chọn. Hãy làm trên bản sao.
- **Dọn khoảng trắng:** xóa dấu cách thụt dòng, dấu cách đôi, dòng trống thừa. Dùng sau Nhận diện.
- **Nối dòng bị ngắt:** bôi đen các dòng của một đoạn chép từ PDF rồi bấm.
- **Tự kiểm:** chạy thử mọi chức năng trên văn bản tạm, khoảng một hai phút, rồi ghi kết quả ra văn bản mới. Khi báo lỗi thì gửi kèm kết quả này.
- **Đọc số ra chữ:** bôi đen một số nguyên rồi bấm.
- **Kiểm tra:** liệt kê chỗ sai (sửa được) và chỗ cần xem lại. Chỉ sửa khi bạn bấm **Sửa chỗ này**, **Sửa cả … lỗi** hoặc **Sửa nốt … việc**.
- **Chuẩn hóa:** sửa mọi lỗi định dạng, giữ nguyên chữ. Ctrl+Z một lần là hoàn tác.

- **Soát chính tả:** liệt kê chữ nghi sai, mỗi chữ kèm câu chứa nó. Bấm **Sửa hết … chữ** để sửa một lượt mọi chữ có gợi ý chắc, hoặc dùng **Sửa chỗ này**, **Sửa cả … chỗ**, **Bỏ qua chữ này**, **Thêm vào từ điển** để không báo lại nữa.
- **Tự sửa chính tả:** sửa ngay mọi chữ có gợi ý chắc rồi liệt kê những chữ đã sửa. **Hoàn tác** hoặc Ctrl+Z một lần là trả lại.
- **Hộp công cụ:** 24 công cụ chia năm nhóm. Công cụ có nhãn **Bôi đen** thì phải bôi đen phần cần làm trước. Công cụ về bảng chỉ sửa bảng đang đặt con trỏ, con trỏ ở ngoài thì sửa mọi bảng có kẻ khung. Mục lục và Giữ khối chữ ký cần bấm **Nhận diện** trước.

Khung riêng của đơn vị: chép file `.dotx` vào `%APPDATA%\Microsoft\Word\Startup\ND30-khung\rieng`, tên file không dấu. Khung riêng tải từ mạng có thể bị Word chặn. Muốn điền tự động thì ô trong khung phải có nhãn giống [khung có sẵn](../khung/README.md).

## Thử lần đầu

- [ ] Word mở không báo lỗi, có tab Thể thức
- [ ] Bấm Tạo văn bản: hộp thoại hiện ra, chữ tiếng Việt đủ dấu
- [ ] Tạo một công văn: tên cơ quan, trích yếu, người ký vào đúng chỗ
- [ ] Đổi phông và lề, bấm Kiểm tra: thấy lỗi
- [ ] Bấm Chuẩn hóa: định dạng về đúng, Ctrl+Z một lần thì trở lại như trước
- [ ] Mở [công văn giả có lỗi](../thu-nghiem/README.md), bấm Nhận diện, so với bảng kết quả mong đợi

- [ ] Mở [văn bản giả sai chính tả](../thu-nghiem/chinh-ta-loi.docx), bấm Soát chính tả: có danh sách, bấm từng dòng thì Word tới đúng chữ, sửa được và Ctrl+Z được
- [ ] Mở [công văn phông cũ](../thu-nghiem/phong-cu.docx), bấm Chuyển phông cũ: chữ đọc được, dòng nào đậm vẫn đậm. Bấm Đổi số tự động: hai đoạn có số "1." và "2."
- [ ] Mở Hộp công cụ, bôi đen một họ tên, chọn Viết Hoa Đầu Mỗi Chữ, bấm Làm ngay rồi Hoàn tác

## Đóng gói lại

```
pip install python-docx
python src/thu.py
python src/dong_goi.py
```

Thêm cụm hay viết nhầm: sửa `NHAM` trong `src/chinh_ta.py`, chạy `thu.py` rồi đóng gói lại.

Sửa số trong `khung/tao_khung.py` hoặc `khung/kiem_tra.py` rồi đóng gói lại, add-in tự lấy số mới. Thêm khung vào bộ chung cũng vậy: khai báo trong `tao_khung.py`, không chỉ chép file vào thư mục.

Gói có phần đọc ảnh do GitHub dựng ([day-du.yml](../.github/workflows/day-du.yml)). Dựng trên máy mình, cần Windows và Tesseract 5.5.6 đã cài:

```
python -X utf8 doc-anh/goi.py "C:\Program Files\Tesseract-OCR" ra/ND30-docanh
python -X utf8 doc-anh/thu.py ra/ND30-docanh
```

## Phát hành

Ghi mục mới trong `CHANGELOG.md`, đóng gói, commit và đẩy lên. Rồi gắn thẻ, GitHub tự tạo Release:

```
git tag v0.5
git push origin v0.5
```
