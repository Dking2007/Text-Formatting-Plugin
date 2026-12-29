# Thiết kế giao diện

Bản mẫu bấm thử được: [ban-mau.html](ban-mau.html). Tải về rồi mở bằng trình duyệt. Đây là bản mô phỏng, chưa phải add-in chạy trong Word.

![Cửa sổ Kiểm tra](kiem-tra.jpg)

![Cửa sổ Tạo văn bản](tao-van-ban.jpg)

## 1. Ý tưởng chính

**Tờ giấy thu nhỏ.** Mỗi thành phần của văn bản là một ô nằm đúng vị trí trên trang A4. Cùng một hình dùng ở hai nơi:

- Khi tạo: đang điền ô nào thì ô đó sáng lên, người mới biết chữ sẽ nằm ở đâu.
- Khi kiểm tra: ô đỏ là sai, ô vàng là cần xem lại. Bấm vào ô thì nhảy tới chỗ đó trong văn bản.

## 2. Học từ đâu

| Nguồn | Lấy | Không lấy |
|---|---|---|
| [PerfectIt](https://support.perfectit.com/kb/guide/en/correcting-with-perfectit-for-word-windows-I6lyu5nAZA/Steps/2437983) (soát lỗi) | Danh sách chỗ lỗi, bấm để nhảy tới, sửa từng chỗ hoặc sửa hết, [sửa xong thì ghi "đã sửa"](https://support.perfectit.com/kb/guide/en/in-the-locations-box-i-see-the-words-fixed-changed-or-no-error-found-what-do-they-mean-j2JUHm00jN/Steps/2304779) | Đi từng bước qua mọi phép kiểm |
| [Litera](https://www.litera.com/node/108) (văn bản luật) | Gom việc soạn và soát vào một tab | Nhiều sản phẩm, nhiều nút |
| CoolWord (Nghị định 30) | Một nút chuẩn hóa, có chỗ sửa thông tin cơ quan | Giấu nhiều lệnh trong menu xổ |
| [Hướng dẫn Ribbon của Microsoft](https://learn.microsoft.com/windows/win32/uxguide/cmd-ribbons) | Tên nhóm theo việc cần làm, tối đa 7 nhóm | |
| [Hướng dẫn bố cục của Microsoft](https://learn.microsoft.com/windows/win32/uxguide/vis-layout) | Mỗi cửa sổ có một điểm nhìn đầu tiên, nút hoàn tất ở góc dưới bên phải | |

Phần PerfectIt và Litera dựa trên tài liệu của hãng, chưa dùng thử sản phẩm.

## 3. Tab trên Word

| Nhóm | Nút | Có từ |
|---|---|---|
| 1. Tạo mới | **Tạo văn bản**, 6 loại hay dùng | v0.2 |
| 1. File cũ | **Nhận diện**, Gắn loại, Dọn khoảng trắng, Nối dòng bị ngắt (v0.3), Chuyển phông cũ, Đổi số tự động (v0.5) | v0.5 |
| 2. Soát văn bản | **Kiểm tra**, **Chuẩn hóa** (v0.2), **Soát chính tả** (v0.4), Tự sửa chính tả (v0.5.8) | v0.5.8 |
| 3. Công cụ | **Hộp công cụ**, menu Đổi chữ hoa, menu Làm nhanh | v0.6.0 |
| Tiện ích | Đọc số ra chữ, Thông tin đơn vị, Hướng dẫn | v0.3 |

Tab xếp theo **thứ tự công việc**, đọc từ trái sang phải: bước 1 có hai lối vào (viết mới hoặc có file cũ), bước 2 dùng chung. Sáu nút lớn: năm việc chính và Hộp công cụ. Lệnh nào chỉ dùng khi tool không chắc thì để nút nhỏ. Nút chưa làm xong thì không hiện.

Hình động trên trang chính dựng bằng `python giao-dien/dung_hinh.py`, cần Pillow và Chrome hoặc Edge. Đổi tab thì sửa cả bảng nút trong script đó.

## 4. Các cửa sổ

- **Tạo văn bản:** chọn loại ở bên trái, điền ở giữa, xem vị trí ở bên phải. Gõ "to trinh" vẫn ra "Tờ trình". Chỉ hiện ô mà loại đó cần. Bỏ trống ô nào thì văn bản giữ ô xám ở chỗ đó.
- **Kiểm tra:** mở cạnh văn bản, vẫn gõ được trong văn bản. Kết luận to nhất ở trên cùng, danh sách ở giữa, chi tiết "đang là / quy định" ở dưới. Nút "Sửa cả" chỉ sửa lỗi định dạng.
- **Thông tin đơn vị:** hai bộ riêng cho văn bản hành chính và văn bản Đảng, vì tên cơ quan, ký hiệu và người ký khác nhau.

Lời trên màn hình:

- Không bao giờ ghi "Đúng thể thức". Chỉ ghi "Không thấy chỗ sai", kèm phần tool không kiểm được.
- Sửa xong luôn báo số chỗ đã sửa và chữ có đổi hay không.
- Lỗi phải kèm con số đang có và con số quy định.

## 5. Màu, chữ, khoảng cách

| Thứ | Giá trị |
|---|---|
| Chữ | Segoe UI 13 px, kết luận 20 px, tên loại 17 px |
| Màu nhấn | Xanh mực `#1D4B8F`, chỉ dùng cho nút chính và mục đang chọn |
| Sai / Xem lại / Đã sửa | `#B02318` / `#805300` / `#1C6637`, luôn đi kèm chữ |
| Nền / thẻ chi tiết / viền | `#FFFFFF` / `#F4F6F9` / `#C8CFD9` |
| Khoảng cách | 8, 12, 16 px |
| Nút, ô nhập | Cao 28 px, góc vuông |

Màu chữ trên nền đều đạt tương phản từ 4,5:1.

## 6. Giới hạn của VBA

Bản mẫu chỉ dùng khối phẳng, viền mảnh, góc vuông để hộp thoại VBA làm theo được. Những chỗ sẽ khác:

- Khung bên cạnh (task pane) cần loại add-in khác, nên **Kiểm tra** là một cửa sổ nổi. Người dùng kéo đi được.
- Danh sách có sẵn của VBA không tô màu từng dòng. Từ v0.5.8, danh sách ở Kiểm tra và Soát chính tả tự vẽ bằng nhãn phẳng nên có màu và sáng lên khi rê chuột, đổi lại phải lật trang thay vì lăn chuột. Lăn chuột cần gọi Windows API, mà máy cơ quan có thể chặn macro gọi API.
- Ô trên tờ giấy chỉ bấm được bằng chuột. Người dùng bàn phím đi qua danh sách.
- Nền không tối đi khi mở hộp thoại.

Phải thử trên Word:

- [ ] Tiêu đề cửa sổ có hiện đúng dấu tiếng Việt không
- [ ] Cửa sổ Kiểm tra có nằm trên văn bản mà vẫn gõ được không
- [ ] Hộp thoại có bị cắt ở mức phóng to 125% và 150% không
- [ ] Bộ gõ UniKey, EVKey gõ được trong ô nhập

## 7. Bản mẫu chưa có

Danh mục trong bản mẫu gồm 29 loại hành chính và 12 loại của Đảng. Add-in sẽ lấy đủ từ 64 khung. Lỗi trong văn bản mẫu được cài sẵn, không phải kết quả kiểm tra thật.
