# Kho bộ khung chung

Bộ khung là quy tắc trình bày của một loại giấy tờ, do **Bộ chuẩn** của ND30 đo từ vài file đã đúng. Tải về, nhập vào là dùng, không phải học lại từ đầu.

| Bộ | Loại | Nguồn |
|---|---|---|
| [vi-du-trang-bia](vi-du-trang-bia/) | Trang bìa báo cáo tốt nghiệp | Ví dụ, trường bịa |

## Dùng một bộ

1. Tải file `.docx` trong thư mục của bộ đó.
2. Trong Word: tab Thể thức, Mẫu của tôi, Bộ chuẩn, **Nhập bộ khung**.
3. Máy đã có bộ cùng loại thì chọn gộp vào bộ cũ, thay bộ cũ, hoặc giữ cả hai.

Bộ của trang bìa cần ND30 bản 0.12.0 trở lên.

## Đóng góp một bộ

Chỉ nhận bộ:

- dựa trên **quy định công khai**, có đường dẫn https tới nguồn;
- học từ **dữ liệu giả**, không có tên người thật;
- không kèm logo, con dấu hay mẫu có bản quyền của bên khác.

Không nhận bộ khung nội bộ của cơ quan.

1. Tự soạn từ 3 file giả làm đúng quy định, cho Bộ chuẩn học rồi bấm **Xuất bộ khung**.
2. Tạo thư mục `bo-khung/<ten-khong-dau>/` gồm đúng hai file: file `.docx` vừa xuất và `README.md` có dòng `Nguồn: ... https://...`. Xem [vi-du-trang-bia](vi-du-trang-bia/README.md).
3. Chạy `python bo-khung/kiem.py`, thêm một dòng vào bảng ở trên rồi mở pull request.

Bước kiểm tự động chặn file có macro, ảnh, liên kết ra ngoài, tên người tạo và khóa lạ. Nó **không** biết quy định có thật hay tên người có thật, nên vẫn cần người xem trước khi nhận.
