# Khung văn bản

64 file mẫu Word (`.dotx`), không có macro:

- [Hành chính](hanh-chinh/): 31 file cho đủ 29 loại theo Nghị định 30. Quyết định có hai bản, thêm một khung cho văn bản kèm theo quyết định.
- [Đảng](dang/): 33 file, gồm 25 thể loại và 8 loại giấy tờ hành chính theo Quy định 399-QĐ/TW.

## Cách dùng

1. Tải file cần dùng rồi bấm đúp. Word mở ra một văn bản mới, file mẫu không bị ghi đè.
2. Bấm vào chữ xám trong ngoặc vuông rồi gõ, chữ gõ vào tự đúng định dạng.
3. Xóa những dòng không dùng, ví dụ cơ quan chủ quản hoặc nơi nhận thứ hai.
4. Muốn thêm Điều, khoản, căn cứ: chép dòng cùng loại rồi sửa.
5. Trước khi in, tìm dấu `[` để chắc không còn ô trống.

## Cần biết

- **Chưa thử trên Word.** Mới xem bằng LibreOffice. Gặp lỗi thì mở Issue.
- **Khung tự chọn, chưa có mẫu chính thức:** hợp đồng, bản ghi nhớ, bản thỏa thuận, thư công (hành chính 17, 20, 21, 29) và giấy tờ hành chính của Đảng (26 đến 33). Nên so với mẫu của đơn vị trước khi dùng.
- Cách chia mục `I.`, `1.`, `a)` trong phần thân chỉ là gợi ý, sửa theo nội dung thật.
- Đường kẻ dưới tên cơ quan và trích yếu dài cố định (22 mm và 40 mm) khi mở khung trực tiếp. Tạo bằng add-in thì đường kẻ tự dài theo chữ.
- Công văn chưa có dòng địa chỉ, điện thoại ở cuối trang đầu, vì quy định chỉ yêu cầu khi cần.

## Sửa khung

Không sửa tay từng file. Sửa `tao_khung.py` rồi chạy (cần Python và `python-docx`):

```powershell
python khung/tao_khung.py
python khung/kiem_tra.py
```

`kiem_tra.py` so lề, cỡ chữ, kiểu chữ, giãn dòng, số trang và ký hiệu của mọi khung với bộ quy tắc.
