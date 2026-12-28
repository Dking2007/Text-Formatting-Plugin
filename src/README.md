# Add-in ND30, bản v0.2 chạy thử

**Chưa được mở bằng Word thật.** File `.dotm` được đóng gói bằng Python theo đặc tả công khai của Microsoft, nên lần đầu hãy thử với một văn bản nháp.

## Cài

Cần Word trên Windows.

1. Tải [ND30.zip](../phat-hanh/ND30.zip) và giải nén.
2. Đóng Word.
3. Nhấn `Windows + R`, dán `%APPDATA%\Microsoft\Word\Startup` rồi Enter. Nếu báo không có, tạo thư mục `Startup` trong `%APPDATA%\Microsoft\Word`.
4. Chép cả `ND30.dotm` và thư mục `ND30-khung` vào đó.
5. Mở Word. Tab **Thể thức** nằm sau tab Xem lại.

Gỡ: đóng Word rồi xóa hai thứ vừa chép.

Đừng bật "Enable all macros" hay tắt phần mềm diệt virus để cài. Nếu máy cơ quan chặn, hãy hỏi bộ phận CNTT. Nếu Word báo lỗi, mở Issue kèm ảnh chụp thông báo và phiên bản Word. Đừng gửi công văn thật.

## Dùng

- **Tạo văn bản:** chọn trong 64 khung, điền thông tin. Lần đầu tool hỏi tên đơn vị, chỉ lưu trên máy.
- **Kiểm tra:** liệt kê chỗ sai (sửa được) và chỗ cần tự xem lại. Không sửa gì.
- **Chuẩn hóa:** sửa mọi lỗi định dạng, giữ nguyên chữ. Ctrl+Z một lần là hoàn tác.

Văn bản không tạo từ khung thì mới chỉ kiểm khổ giấy và lề. File cũ sẽ làm ở v0.3.

## Thử lần đầu

- [ ] Word mở không báo lỗi, có tab Thể thức
- [ ] Bấm Tạo văn bản: hộp thoại hiện ra, chữ tiếng Việt đủ dấu
- [ ] Tạo một công văn: tên cơ quan, trích yếu, người ký vào đúng chỗ
- [ ] Đổi phông và lề, bấm Kiểm tra: thấy lỗi
- [ ] Bấm Chuẩn hóa: định dạng về đúng, Ctrl+Z một lần thì trở lại như trước

## Đóng gói lại

```
pip install python-docx
python src/thu.py
python src/dong_goi.py
```

Sửa số trong `khung/tao_khung.py` hoặc `khung/kiem_tra.py` rồi đóng gói lại, add-in tự lấy số mới. Thêm khung cũng vậy: khai báo trong `tao_khung.py`, không chỉ chép file vào thư mục.
