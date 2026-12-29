# Nghiên cứu các kênh video

Thực hiện ngày 28/12/2026. Mục tiêu: tìm xem người dùng vướng ở đâu và lỗi nào hay bị trả văn bản, để tool xử lý đúng chỗ.

## 1. Cách làm và giới hạn

- Tìm YouTube bằng 8 từ khóa, chọn 17 video. 16 video có lời thoại: đọc hết hoặc gần hết 10, đọc một phần 6.
- Đọc khoảng 150 bình luận hàng đầu của 16 video.
- TikTok: chỉ xem được tiêu đề trong kết quả tìm kiếm, **chưa xem nội dung**. Chưa khảo sát Facebook.
- Lời thoại phần lớn do máy nhận dạng, và chưa xem hình ảnh trong video. Số liệu nào dùng làm quy tắc đều đã tra lại ở văn bản gốc.

## 2. Video chính

Lượt xem tính đến ngày khảo sát.

| Video | Lượt xem | Dùng được gì |
|---|---|---|
| [Hướng dẫn soạn thảo theo Nghị định 30, Sang Nguyen Khac](https://www.youtube.com/watch?v=tcShRc4Am68) | 382.389 | Nhu cầu rất lớn, nhưng có chỗ sai (xem mục 5) |
| [Căn chỉnh tiểu luận, Thầy Phong](https://www.youtube.com/watch?v=QK3Tcq5jAyA) | 227.525 | Sinh viên cần bộ thông số riêng của trường |
| [Đánh số chương tự động, Tin học dạo](https://www.youtube.com/watch?v=Gx3Z_IfOiJE) | 108.454 | Người dùng vướng ở đánh số và mục lục |
| [Cách canh lề, Kiến thức Tin học](https://www.youtube.com/watch?v=WoqHiumDOuY) | 32.211 | Người dùng không rõ có được chọn tự do trong khoảng không |
| [Kinh nghiệm chỉnh sửa, Anh Văn phòng xã](https://www.youtube.com/watch?v=Gm3cUKI6-Yg) | 15.013 | Trình tự làm thực tế ở cấp xã |
| [ChatGPT định dạng theo Nghị định 30](https://www.youtube.com/watch?v=LUG3VV8EQgY) | 3.041 | Phải sửa lệnh nhiều lần: sai khổ giấy, thừa dòng trống, sai kiểu chữ |
| [Tiện ích MyWord](https://www.youtube.com/watch?v=y_3Vb8l71CI) | 316 | Add-in cùng loại với tool này |
| [Web chuẩn hóa văn bản, Thầy Chiến](https://www.youtube.com/watch?v=Smj5QXiCSEs) | 400 | Báo số lỗi trước, so sánh bản gốc và bản đã sửa |
| [Trình bày công văn, làm một lần dùng mãi](https://www.youtube.com/watch?v=OWu5psbBGqY) | 47 | **Hữu ích nhất**: cách người thẩm định soi 7 chỗ |
| [7 lỗi hay bị trả lại](https://www.youtube.com/watch?v=qssg1fPemUU) | 14 | Nguồn ca kiểm thử |
| [13 lỗi trình bày hay bị trả lại](https://www.youtube.com/watch?v=KY6lTcSDjOk) | 16 | Nguồn ca kiểm thử |
| [4 lỗi khiến văn bản bị trả về](https://www.youtube.com/watch?v=E9bCO87_7ug) | 46 | Nguồn ca kiểm thử |
| [Hướng dẫn 05-HD/VPTW toàn tập](https://www.youtube.com/watch?v=20lekubD-lQ) | 46 | Khớp với [quy tắc văn bản Đảng](QUY-TAC-DANG.md) ở các điểm đã so |

## 3. Người dùng vướng ở đâu

1. **Phần đầu bị xô lệch.** Nhiều người gõ dấu cách để đẩy chữ sang phải. Thêm một chữ bên trái là bên phải lệch theo.
2. **Khối chữ ký bị đẩy xuống** khi thêm dòng ở Nơi nhận.
3. **Sửa đè lên công văn cũ**, còn sót ngày cũ, số cũ hoặc mất bản gốc.
4. **Không biết khoảng cho phép dùng thế nào.** Có người hỏi: chọn lề trái 30 mm thì các lề khác có phải chọn số đầu không? Không. Phụ lục I chỉ yêu cầu **cỡ chữ** tăng giảm thống nhất.
5. **Đánh số trang và mục lục**, nhất là bài của sinh viên: bỏ số ở trang bìa, bắt đầu từ phần mở đầu.
6. **Khó cài công cụ.** Người làm video phải dành hẳn một đoạn để hướng dẫn mở khóa file tải về, giải nén và đặt đúng thư mục.

Khung dùng bảng ẩn viền hai cột giải quyết được mục 1 và 2. File mẫu mở ra bản mới giải quyết được mục 3.

## 4. Bộ ca kiểm thử

Công văn giả sẽ cài sẵn các lỗi này. Cột "Tool" là việc tool phải làm.

| Mã | Lỗi trong file | Đúng theo Phụ lục I | Tool |
|---|---|---|---|
| L01 | Khổ Letter | A4 | Sửa |
| L02 | Lề 2,54 cm cả bốn phía | Trên, dưới 20-25; trái 30-35; phải 15-20 mm | Sửa |
| L03 | Quốc hiệu cỡ 14 | 12-13, đi theo bộ với Tiêu ngữ | Sửa |
| L04 | Tiêu ngữ viết hoa toàn bộ | Chỉ hoa chữ đầu mỗi cụm từ | Báo, vì Chuẩn hóa không đổi chữ |
| L05 | Tiêu ngữ dùng gạch dài hoặc thiếu cách | Gạch nối `-`, có cách chữ | Báo, vì Chuẩn hóa không đổi chữ |
| L06 | Dùng gạch chân hoặc gõ dãy `---` | Đường kẻ nét liền | Sửa trong khung, file cũ thì báo |
| L07 | Kẻ dưới tên cơ quan dài hết dòng | 1/3 đến 1/2 dòng chữ | Sửa được nét vẽ và viền đoạn |
| L08 | Cơ quan chủ quản in đậm | Không đậm, chỉ cơ quan ban hành đậm | Sửa |
| L09 | `Số: 5/CV-UBND` | Số 05, công văn không có `CV` | Thêm 0, báo chữ `CV` |
| L10 | `Hà Nội ngày 5 tháng 1`, chữ đứng | `Hà Nội, ngày 05 tháng 01`, nghiêng | Sửa trong khung, file cũ thì báo |
| L11 | `tháng 04` | Chỉ tháng 1, 2 bắt buộc thêm 0 | Báo, không tự sửa |
| L12 | Trích yếu công văn đậm, lệch trái | `V/v`, đứng, không đậm, giữa dưới số | Sửa |
| L13 | Kính gửi nhiều nơi, gạch đầu dòng lệch | Các gạch thẳng hàng dưới dấu `:` | Sửa |
| L14 | Thụt đầu dòng bằng dấu cách | 1 hoặc 1,27 cm bằng lệnh thụt dòng | Xóa dấu cách đầu dòng, đặt thụt dòng |
| L15 | Dùng dòng trống để tách đoạn | Cách đoạn tối thiểu 6pt | Xóa dòng trống, đặt cách đoạn |
| L16 | Điểm đánh `d), e), f)` | `d), đ), e)` | Báo |
| L17 | Căn cứ chữ đứng, dấu cuối dòng sai | Nghiêng, `;`, dòng cuối `.` | Sửa |
| L18 | Số trang ở cuối trang, hiện ở trang đầu | Giữa lề trên, ẩn trang đầu | Sửa |
| L19 | Ký thừa lệnh chỉ ghi `TL. GIÁM ĐỐC` | Thêm dòng chức vụ của người ký | Báo |
| L20 | Họ tên người ký IN HOA, có `ThS.` | In thường, đậm, không học vị (trừ ngành có quy định riêng) | Báo |
| L21 | Nơi nhận cả khối cỡ 14, `Lưu VT;` | Cỡ 12 và 11, `Lưu: VT, ...` rồi dấu `.` | Sửa |
| L22 | Kế hoạch còn dòng "Như trên" | Không có Kính gửi thì không có "Như trên" | Báo |
| L23 | Hai cột căn bằng dấu cách | Bảng ẩn viền hai cột | Báo, đề nghị tạo khung mới |
| L24 | **File đúng nhưng khác mặc định**: lề trái 35 mm, cỡ 13, giãn 1,5 | Vẫn đúng | **Không được sửa** |

L24 quan trọng nhất: tool sửa nhầm file đã đúng thì tệ hơn là không sửa.

## 5. Chỗ video nói sai hoặc dễ gây nhầm

| Nguồn | Nói | Văn bản gốc |
|---|---|---|
| Video 382.389 lượt xem | Hướng dẫn gõ gạch đầu dòng trước căn cứ; bình luận còn nhắc căn cứ chưa in nghiêng và `TM.` bị ghi thành `T/M` | Căn cứ in nghiêng, `TM.`; phần mô tả video cũng thừa nhận thiếu sót ở phần căn cứ |
| [So sánh Đảng và Nhà nước](https://www.youtube.com/watch?v=OblDIIufzXs) | Cả hai hệ đặt số trang cách mép giấy 10 mm | Chỉ Hướng dẫn 05 ghi 10 mm, Nghị định 30 không ghi |
| Cùng video trên | Tên loại văn bản Đảng cỡ 16 | Cỡ 15-16 |

`T/M` và gạch đầu dòng trước căn cứ là cách của hệ Đảng. Đây là lý do tool phải tách riêng hai hệ.

## 6. Công cụ mới tìm thấy: MyWord

[MyWord](https://myword.vn/) là add-in Word đang bán, giá từ 380.000 đ/máy, mua một lần. Có định dạng nhanh theo Nghị định 30, chèn quốc hiệu và khối chữ ký từ thư viện mẫu người dùng tự thêm được, soát chính tả offline.

Đọc thêm [trang giới thiệu](https://myword.vn/) ngày 29/12/2026. Chỉ học ý tưởng từ phần công khai, không cài và không xem mã của họ:

| MyWord giới thiệu | ND30 |
|---|---|
| Định dạng theo Nghị định 30 | Có, kèm danh sách lỗi và con số quy định |
| Đọc số ra chữ | Có từ 0.3 |
| Kiểm tra logic văn bản (trang không nói kiểm gì) | Có từ 0.3, liệt kê rõ từng luật |
| Soát chính tả offline | Có từ 0.4, theo luật âm tiết và danh sách cụm tự lập |
| Trộn thư, gửi mail, mã QR, in và khóa PDF | Không làm: ngoài việc soát thể thức, trộn thư đã có sẵn trong Word |

- **Học theo:** thư viện mẫu là một thư mục, thêm file vào là dùng được, không phải sửa mã.
- **Rút kinh nghiệm:** trang này lưu ý phần mềm diệt virus có thể xóa add-in. Tool cần công khai mã nguồn và hướng dẫn cài rõ, không yêu cầu tắt bảo vệ của máy.
- **Không làm theo:** nút chèn ảnh con dấu và chữ ký. Dễ bị lạm dụng để làm giả văn bản.

## 7. Thay đổi đưa vào dự án

- [Quy tắc chung](QUY-TAC.md): thêm dấu phẩy sau địa danh, gạch nối ở Tiêu ngữ, viết tắt tên cơ quan chủ quản, vị trí gạch đầu dòng ở Kính gửi, cách ghi ký thừa lệnh, dòng chỉ dẫn của phụ lục điện tử.
- [Kế hoạch](KE-HOACH.md): dùng 24 ca ở mục 4 làm bộ kiểm thử, khung mở ra bản mới để không ghi đè, thư viện mẫu là một thư mục, thêm phần đánh số trang cho bài của sinh viên.
