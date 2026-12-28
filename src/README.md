# Add-in ND30, bản v0.5 chạy thử

**Chưa được mở bằng Word thật.** File `.dotm` được đóng gói bằng Python theo đặc tả công khai của Microsoft, nên lần đầu hãy thử với một văn bản nháp.

## Cài

Cần Word trên Windows.

1. Tải `ND30.zip` ở mục [Releases](https://github.com/Dking2007/Text-Formatting-Plugin/releases) và giải nén.
2. Đóng Word.
3. Nhấn `Windows + R`, dán `%APPDATA%\Microsoft\Word\Startup` rồi Enter. Nếu báo không có, tạo thư mục `Startup` trong `%APPDATA%\Microsoft\Word`.
4. Chép cả `ND30.dotm` và thư mục `ND30-khung` vào đó.
5. Mở Word. Tab **Thể thức** nằm sau tab Xem lại.

Gỡ: đóng Word rồi xóa hai thứ vừa chép.

Đừng bật "Enable all macros" hay tắt phần mềm diệt virus để cài. Nếu máy cơ quan chặn, hãy hỏi bộ phận CNTT. Nếu Word báo lỗi, mở Issue kèm ảnh chụp thông báo và phiên bản Word. Đừng gửi công văn thật.

## Dùng

- **Tạo văn bản:** chọn trong 64 khung, điền thông tin, kể cả Kính gửi và Nơi nhận. Lần đầu tool hỏi tên đơn vị, chỉ lưu trên máy.
- **Chuyển phông cũ:** cho file gõ bằng `.VnTime`, `VNI-Times`. Làm trước Nhận diện, rồi đọc lại một lượt.
- **Đổi số tự động:** cho file có số thứ tự do Word tự đánh. Làm trước Nhận diện.
- **Nhận diện (file cũ):** tìm từng thành phần của văn bản để kiểm được đủ. Đoạn không chắc thì báo, bạn bấm **Gắn loại** để chọn. Hãy làm trên bản sao.
- **Dọn khoảng trắng:** xóa dấu cách thụt dòng, dấu cách đôi, dòng trống thừa. Dùng sau Nhận diện.
- **Nối dòng bị ngắt:** bôi đen các dòng của một đoạn chép từ PDF rồi bấm.
- **Đọc số ra chữ:** bôi đen một số nguyên rồi bấm.
- **Kiểm tra:** liệt kê chỗ sai (sửa được) và chỗ cần tự xem lại. Không sửa gì.
- **Chuẩn hóa:** sửa mọi lỗi định dạng, giữ nguyên chữ. Ctrl+Z một lần là hoàn tác.

- **Soát chính tả:** liệt kê chữ nghi sai, mỗi chữ kèm câu chứa nó. Bấm **Sửa chỗ này**, **Sửa cả … chỗ**, **Bỏ qua chữ này**, hoặc **Thêm vào từ điển** để không báo lại nữa. Không sửa gì khi bạn chưa bấm.

Khung riêng của đơn vị: chép file `.dotx` vào `ND30-khung/rieng`, tên file không dấu. Muốn điền tự động thì ô trong khung phải có nhãn giống [khung có sẵn](../khung/README.md).

## Thử lần đầu

- [ ] Word mở không báo lỗi, có tab Thể thức
- [ ] Bấm Tạo văn bản: hộp thoại hiện ra, chữ tiếng Việt đủ dấu
- [ ] Tạo một công văn: tên cơ quan, trích yếu, người ký vào đúng chỗ
- [ ] Đổi phông và lề, bấm Kiểm tra: thấy lỗi
- [ ] Bấm Chuẩn hóa: định dạng về đúng, Ctrl+Z một lần thì trở lại như trước
- [ ] Mở [công văn giả có lỗi](../thu-nghiem/README.md), bấm Nhận diện, so với bảng kết quả mong đợi

- [ ] Mở [văn bản giả sai chính tả](../thu-nghiem/chinh-ta-loi.docx), bấm Soát chính tả: có danh sách, bấm từng dòng thì Word tới đúng chữ, sửa được và Ctrl+Z được
- [ ] Mở [công văn phông cũ](../thu-nghiem/phong-cu.docx), bấm Chuyển phông cũ: chữ đọc được, dòng nào đậm vẫn đậm. Bấm Đổi số tự động: hai đoạn có số "1." và "2."

## Đóng gói lại

```
pip install python-docx
python src/thu.py
python src/dong_goi.py
```

Thêm cụm hay viết nhầm: sửa `NHAM` trong `src/chinh_ta.py`, chạy `thu.py` rồi đóng gói lại.

Sửa số trong `khung/tao_khung.py` hoặc `khung/kiem_tra.py` rồi đóng gói lại, add-in tự lấy số mới. Thêm khung vào bộ chung cũng vậy: khai báo trong `tao_khung.py`, không chỉ chép file vào thư mục.

## Phát hành

Ghi mục mới trong `CHANGELOG.md`, đóng gói, commit và đẩy lên. Rồi gắn thẻ, GitHub tự tạo Release:

```
git tag v0.5
git push origin v0.5
```
