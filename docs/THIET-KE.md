# Thiết kế tool

Xem cách các dự án mở đang làm, chọn cách tốt nhất cho từng phần, rồi **tự viết lại từ đầu**. Đọc mã ngày 28/12/2026.

Mục tiêu: add-in Word **mã nguồn mở, miễn phí cho mọi người**, chạy offline, bên trong không dùng AI.

## 1. Đã học từ đâu

Chỉ đọc mã, chưa chạy dự án nào. Cột "Đã xem" ghi đúng phần đã đọc.

| Dự án | Giấy phép | Đã xem | Bài học |
|---|---|---|---|
| [gw](https://github.com/xkonglong/gw) (Trung Quốc, VBA) | MIT | Phần đầu macro tự định dạng | Chia mỗi việc một thủ tục. Nhưng macro này xóa định dạng cũ, bỏ trường tự động và đánh số lại: **không làm theo** |
| [gongwen-formatter](https://github.com/liuhanning/gongwen-formatter) (Trung Quốc, VBA) | Không ghi | Ghi chú lỗi mã hóa và WPS | Ký tự lạ trong mã VBA có thể bị vỡ. WPS cần sửa riêng |
| [chinese-formal-document-format](https://github.com/ianlinkstudy/chinese-formal-document-format) | MIT | Giới thiệu, danh sách hàm | "Chỉ sửa định dạng, không đổi một chữ": so lại nội dung, lệch thì dừng |
| [CoolWord](https://github.com/phongvanvu/CoolWord) (C#) | Không ghi | Phần chuẩn hóa và khối đầu trang | Gộp thành một lần Ctrl+Z. Bỏ qua bảng, trường, ảnh, danh sách tự động. Khối đầu và cuối là bảng ẩn viền |
| [nd30fmt](https://github.com/TrungXibia/nd30fmt) (Python) | MIT | Quy tắc mẫu, nhận diện, kiểm tra | Mỗi thông số có khoảng cho phép và giá trị sửa. Chỗ không chắc chỉ báo, không sửa |
| [vanban-formatter](https://github.com/cuongbkcareer/vanban-formatter) | Không ghi | Hướng dẫn cài, đầu file kiểm tra | Nằm trong khoảng là đạt. Thiếu thành phần thì báo |
| [nd30](https://github.com/kanazawahere/nd30) | MIT | Luật thể thức, lỗi hay gặp | Tìm chỗ còn để trống. Phân biệt `Ð` (U+00D0) với `Đ` (U+0110), nhìn giống hệt nhau |
| [vietnamese-docs-style](https://github.com/bGiaHuy/vietnamese-docs-style) | MIT | Giới thiệu, luật công văn | Bảng: lặp tiêu đề, không cắt hàng. Có danh sách "chưa kiểm được" |
| [viet-style](https://github.com/sefxvn16/viet-style) | CC BY-NC 4.0, cấm thương mại | Giới thiệu, giấy phép | Không lấy nội dung, vì giấy phép không hợp với dự án mở cho mọi người |

**Chỗ cần tránh khi đối chiếu với Phụ lục I:** nd30 chỉ chấp nhận lề 3-2-2-2 cm, trong khi quy định cho khoảng (trên, dưới 20-25 mm; trái 30-35 mm; phải 15-20 mm). Tool của mình không được báo lỗi giá trị nằm trong khoảng.

## 2. Chọn cách làm

| Phần | Cách chọn | Lý do |
|---|---|---|
| Nhận ra từng thành phần | Đọc **style** của khung. File cũ thì tool nhận ra dòng có dấu hiệu rõ, dòng không chắc để người dùng gắn | Biết chắc, không phải đoán |
| Quy tắc | Giá trị mặc định nằm trong style của khung. Khoảng cho phép nằm trong một bảng ở mã | Mỗi con số chỉ có một chỗ để sửa |
| Kiểm tra | Chỉ đọc, chia ba nhóm: sai, cần xem lại, chưa kiểm được | Không để người dùng tưởng đã kiểm hết |
| Chuẩn hóa | Chỉ sửa chỗ nằm ngoài khoảng | File đúng thì giữ nguyên (ca L24) |
| Giữ nguyên chữ | Chép chữ trước khi sửa, so lại sau khi sửa. Lệch thì hoàn tác và báo | Lỗi nặng nhất là làm mất chữ mà không ai biết |
| Xử lý một lượt | Gọi lại đúng các bước riêng lẻ theo thứ tự cố định, lặp tới khi không còn mục tự sửa được, tối đa bốn vòng | Mỗi bước vẫn tự so chữ và tự hoàn tác, nút lớn không có luật riêng |
| Đánh lại điểm, khoản | Chỉ sửa khi trong văn bản không có chỗ nào viện dẫn tới số sắp đổi. Số Điều luôn hỏi | Đổi số mà quên chỗ viện dẫn thì sai nội dung |
| Dọn khoảng trắng | Nút riêng. So chữ sau khi bỏ hết khoảng trắng | Việc này có đổi ký tự, không trộn với Chuẩn hóa |
| Hoàn tác | [`UndoRecord`](https://learn.microsoft.com/office/vba/word/concepts/working-with-word/working-with-the-undorecord-object) của Word, luôn đóng lại kể cả khi lỗi | Một lần Ctrl+Z là về như cũ |
| Đường kẻ dưới chữ | Viền dưới của đoạn, thụt hai bên theo độ rộng chữ do Word đo | Không dùng hình vẽ nổi, đỡ bị trôi |
| Số trang | Đầu trang, căn giữa, bật "Trang đầu khác" trong khung | Có sẵn trong Word |

## 3. Cấu trúc

```text
khung/hanh-chinh/       31 khung hành chính, chứa toàn bộ style
khung/dang/             33 khung của Đảng
khung/tao_khung.py      sinh lại toàn bộ khung
khung/kiem_tra.py       kiểm tra khung theo bộ quy tắc
src/dong_goi.py         đóng gói .dotm, sinh bảng quy tắc và danh mục từ khung/
src/vba_bin.py          ghi vbaProject.bin không cần Word
src/thu.py              tự kiểm bộ đóng gói
src/TaoMoi.bas          tạo và điền văn bản từ khung
src/MauRieng.bas        Mẫu của tôi: lưu, dùng, xuất, nhập file mẫu, tạo loạt từ Excel, đoạn hay dùng
src/HopMau.bas          các hộp của Mẫu của tôi và Đoạn hay dùng
src/HocLuat.bas         Bộ chuẩn: đo văn bản, rút quy tắc, đè lên khoảng của Nghị định khi kiểm và sửa
src/ChiaSe.bas          xuất, nhập bộ khung: lọc dữ liệu, chặn file lạ
src/GoiY.bas            gợi ý khi soạn: theo con trỏ, kiểm đoạn vừa gõ, hộp nhắc, nút bật tắt
src/clsTheoDoi.cls      nối sự kiện của Word về GoiY
src/HopBo.bas           các hộp của Bộ chuẩn
src/KiemTra.bas         đọc và liệt kê lỗi
src/ChuanHoa.bas        sửa lỗi, so chữ, hoàn tác
src/NhanDien.bas        đoán loại từng đoạn của file cũ, gắn style
src/DonDep.bas          dọn khoảng trắng, nối dòng, đọc số
src/CongCu.bas          các công cụ trong Hộp công cụ
src/PhongCu.bas         bảng mã cũ, chữ vỡ, dấu rời, đưa về một phông
src/XuLy.bas            nút Xử lý văn bản: thứ tự các bước
src/LienKet.bas         nhân bản, trả lời, câu viện dẫn từ văn bản khác
src/GiaoDien.bas        các hộp thoại
src/Ribbon.bas          nối các nút với lệnh
src/ribbon.xml          tab và nút trên Word
giao-dien/              thiết kế giao diện và bản mẫu bấm thử
thu-nghiem/             công văn giả theo 24 ca
```

- **Chữ tiếng Việt không viết thẳng trong mã VBA.** Mã VBA phụ thuộc bảng mã của máy nên dễ vỡ dấu. Nguồn trong `src/` là UTF-8, lúc đóng gói mọi chữ có dấu được đổi thành mã Unicode dạng `~1EDF`, nên mã trong `.dotm` chỉ có ký tự ASCII. `ribbon.xml` là UTF-8 nên viết tiếng Việt bình thường.
- Hai file khi phát hành: add-in `.dotm` và khung `.dotx`. File trong thư mục Startup được Word nạp ngầm, [không dùng để tạo văn bản mới](https://learn.microsoft.com/answers/a/11935367), nên khung phải để riêng.

## 4. Cài đặt an toàn

- Word chặn macro trong file tải từ mạng. Thư mục `%APPDATA%\Microsoft\Word\Startup` là [vị trí tin cậy mặc định](https://learn.microsoft.com/microsoft-365-apps/security/trusted-locations), và vị trí tin cậy [được xét trước bước chặn đó](https://learn.microsoft.com/microsoft-365-apps/security/internet-macros-blocked). Vì vậy chỉ cần chép file vào đây.
- Máy cơ quan có thể bị quản trị viên khóa macro. Khi đó phải hỏi quản trị viên, không tìm cách lách.
- **Không bao giờ** bảo người dùng tắt Windows Defender hoặc bật "Enable all macros".
- Mã nguồn để công khai cho ai cũng đọc được trước khi cài.

## 5. Phải thử trên Word trước khi tin

- [x] Word mở được `.dotm` đóng gói ngoài Word và chữ tiếng Việt hiện đúng dấu trong hộp thoại
- [x] Đo độ rộng tên cơ quan để đặt đường kẻ, kể cả khi tên dài hai dòng
- [x] Hoàn tác tự động khi chữ bị lệch
- [x] Khối chữ ký không bị tách trang
- [x] Tốc độ trên văn bản dài: 454 đoạn, mỗi lần Kiểm tra khoảng 1,4 giây

## 6. Chưa làm

WPS, Word trên Mac, Word trên web, đọc PDF. Có người cần thì mở Issue.

## 7. Giấy phép

Mã sẽ tự viết, không chép từ dự án nào. Dự án không ghi giấy phép chỉ dùng để tham khảo ý tưởng. Nếu sau này lấy một đoạn từ dự án MIT thì phải giữ ghi chú bản quyền của họ. Repo này dùng [giấy phép MIT](../LICENSE).
