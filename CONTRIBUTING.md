# Đóng góp cho ND30

## Nguyên tắc bắt buộc

- **Không gửi công văn thật** hay dữ liệu nhạy cảm. Cần ví dụ thì tự bịa, xem [thu-nghiem](thu-nghiem/README.md).
- **Quy tắc phải có nguồn.** Đổi một con số thì ghi rõ điều, khoản trong Nghị định hoặc Hướng dẫn.
- **Lệnh nào sửa văn bản cũng nằm giữa `MoDau` và `KetThuc`** trong `src/ChuanHoa.bas`, để gộp thành một bước Ctrl+Z và so chữ trước, sau.
- **Không chắc thì báo, không sửa.** Văn bản đúng (ca L24) không được bị báo sai.
- **Tự viết mã.** Không chép từ phần mềm có bản quyền hoặc dự án không ghi giấy phép.

## Các bước

1. Mở issue bằng mẫu có sẵn.
2. Tạo nhánh từ `main`, sửa trong `src/` hoặc `khung/`. Chữ tiếng Việt viết bình thường, bộ đóng gói tự đổi mã.
3. Chạy trước khi gửi:

   ```
   pip install python-docx
   python khung/kiem_tra.py
   python src/thu.py
   python src/dong_goi.py
   python bo-khung/kiem.py
   ```

4. Ghi thay đổi vào [CHANGELOG.md](CHANGELOG.md) rồi mở pull request. Nói rõ đã thử trên Word phiên bản nào, hoặc chưa thử.

Muốn góp quy tắc của một loại giấy tờ mà không viết mã thì xem [kho bộ khung chung](bo-khung/README.md).

Trao đổi lịch sự, góp ý vào việc chứ không vào người.
