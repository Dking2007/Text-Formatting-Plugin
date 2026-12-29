# Kế hoạch từng bước

Xong bước nào thì đánh dấu `[x]` bước đó. Mỗi giai đoạn kết thúc bằng một phiên bản trên GitHub.

## Đã chốt

- Add-in `.dotm` viết bằng VBA, gắn vào Word trên Windows.
- Offline, không dùng AI.
- Mã nguồn mở, miễn phí cho mọi người. Học cách làm từ nhiều dự án rồi tự viết lại, xem [thiết kế](THIET-KE.md).
- Dùng khung có ô điền sẵn để tool biết chắc từng thành phần, không phải đoán.
- **Hoàn thiện bộ quy tắc trước**, duyệt xong mới dựng khung.
- Dựng khung cho **tất cả các loại** cùng lúc bằng một script, xem [khung văn bản](../khung/README.md).

## Tổng quan

| Giai đoạn | Kết quả | Phiên bản |
|---|---|---|
| 1. Thu thập và chốt quy tắc | Bộ quy tắc đủ các loại văn bản, được duyệt | - |
| 2. Khung văn bản | 64 file mẫu mở lên điền được ngay | v0.1 |
| 3. Add-in | Tab riêng trong Word, có nút Tạo công văn, Kiểm tra và Chuẩn hóa | v0.2 |
| 4. Xử lý file cũ | Các nút gắn loại, dọn văn bản copy từ PDF | v0.3 |
| 4b. Soát chính tả | Soát offline theo luật âm tiết và danh sách cụm hay nhầm | v0.4 |
| 4c. Phông cũ, số tự động | Chuyển TCVN3, VNI sang Unicode, đổi số tự động thành chữ | v0.5 |
| 4d. Hộp công cụ | 24 công cụ cho chữ, bảng, ảnh, trang, file cũ và khâu hoàn tất | v0.6 |
| 5. Thử thật và chia sẻ | Bản ổn định kèm hướng dẫn cài | v1.0 |
| 6. Mở rộng | Mẫu thật của đơn vị, bộ thông số riêng | v1.1 trở đi |

## Giai đoạn 1: Thu thập và chốt quy tắc

- [x] Tìm và đọc văn bản gốc, ghi [nguồn và hiệu lực](NGUON.md)
- [x] Lập [quy tắc chung](QUY-TAC.md) và quy tắc viết hoa
- [x] Lập [quy tắc riêng cho 29 loại văn bản hành chính](QUY-TAC-TUNG-LOAI.md), gom thành 8 khung
- [x] Lập [quy tắc văn bản của Đảng](QUY-TAC-DANG.md)
- [x] [Khảo sát các công cụ đang có](KHAO-SAT.md), chọn điểm nên học
- [x] [Nghiên cứu các kênh video](NGHIEN-CUU-VIDEO.md), lập 24 ca kiểm thử
- [x] Đọc mã các dự án mở, viết [bản thiết kế](THIET-KE.md)
- [x] Chọn giấy phép cho repo: [MIT](../LICENSE)
- [ ] Tạo công văn giả cài sẵn lỗi theo 24 ca, thử trên vài công cụ có sẵn
- [ ] Bổ sung quy định riêng của đơn vị, ngành hoặc trường (nếu có)
- [ ] Bổ sung mẫu hợp đồng, bản ghi nhớ, bản thỏa thuận, thư công (nếu cần dùng)
- [x] Người dùng duyệt các giá trị "Mặc định" và "Tự chọn"

**Xong khi:** người dùng duyệt bộ quy tắc. Đã duyệt ngày 28/12/2026, các mục còn trống làm song song với giai đoạn 2.

## Giai đoạn 2: Khung văn bản (v0.1)

- [x] Đặt khổ giấy, lề, số trang
- [x] Tạo style riêng cho từng thành phần
- [x] Đầu trang: bảng ẩn viền hai cột (cơ quan, số/ký hiệu, "V/v" | Quốc hiệu, Tiêu ngữ, địa danh, ngày tháng)
- [x] Phần "Kính gửi" và phần nội dung
- [x] Cuối trang: bảng ẩn viền hai cột (Nơi nhận | chức vụ, họ tên người ký)
- [x] Giữ khối Nơi nhận và chữ ký không bị tách sang hai trang
- [x] Gắn nhãn từng ô điền để add-in tìm được
- [x] Lưu dạng file mẫu, mỗi lần mở ra một văn bản mới, không ghi đè bản gốc

- [x] Sinh đủ 31 khung hành chính và 33 khung của Đảng
- [x] Script kiểm tra mọi khung theo bộ quy tắc
- [ ] Mở và in thử bằng Word thật

**Xong khi:** mở bằng Word, điền thử một công văn dài hơn một trang, in ra PDF và mọi mục đều khớp bảng quy tắc.

## Giai đoạn 3: Add-in (v0.2)

- [x] Thiết kế giao diện và bản mẫu ([giao-dien](../giao-dien/README.md))
Dấu [x] là đã viết xong mã. Từ bản 0.5.4 đã thử trong Word thật trên một máy.

- [x] Tab riêng trên thanh công cụ
- [x] Nút **Tạo văn bản**: chọn và điền 64 khung
- [x] Nút **Kiểm tra**: chỉ liệt kê lỗi, không sửa gì
- [x] Nút **Chuẩn hóa**: sửa lỗi theo nhãn ô, giữ nguyên giá trị đã nằm trong khoảng cho phép, sau đó báo đã sửa gì và còn chỗ nào cần điền
- [x] Lưu thông tin đơn vị: tên cơ quan, chữ viết tắt, địa danh, người ký
- [x] Lưu nơi nhận hay dùng
- [x] Tự thêm gạch đầu dòng, dấu câu ở Kính gửi
- [x] Tự thêm gạch đầu dòng, dấu câu ở Nơi nhận
- [x] Khung riêng đặt trong thư mục `rieng`, thêm file vào là có thêm mẫu
- [x] So chữ trước và sau khi chuẩn hóa, lệch thì tự hoàn tác
- [x] Gộp mỗi lần chuẩn hóa thành một bước Ctrl+Z
- [x] Đóng gói `.dotm`, cài vào thư mục Startup của Word

**Xong khi:** làm lệch định dạng một công văn rồi bấm Chuẩn hóa thì về đúng, chữ không đổi, Ctrl+Z hoàn tác được, thử trên Word thật.

## Giai đoạn 4: Xử lý file cũ (v0.3)

Dấu [x] là đã viết mã và chạy đúng trên văn bản giả. Từ bản 0.5.4 đã thử trong Word thật trên một máy.

- [x] Menu gắn loại cho đoạn đang chọn
- [x] Tự nhận ra khối đầu, Chương, Mục, Điều, khoản, điểm, khối ký, Nơi nhận
- [x] Dọn khoảng trắng, dòng trống thừa. Nút riêng để nối dòng bị ngắt
- [x] Tìm chữ `Ð` sai mã và ô còn để trống
- [x] Chỗ không chắc: đưa vào danh sách cần xem, bấm là tới. Không tô vàng, vì tô màu là đổi văn bản và dễ quên xóa trước khi in
- [x] Kiểm logic lời văn: điểm đ), số Điều, "Như trên", ký thừa lệnh, học vị
- [x] Đọc số ra chữ
- [x] Soát chính tả offline, có từ điển riêng trên máy (v0.4)
- [x] Đoạn đánh số tự động: đổi thành số gõ tay rồi nhận diện (v0.5)
- [x] Chuyển phông TCVN3, VNI sang Unicode (v0.5)
- [x] Kiểm độ dài đường kẻ ở file cũ (L07)

**Xong khi:** thử trên bản sao của file cũ, ngoài phần dọn dẹp thì không mất hay đổi chữ nào.

## Giai đoạn 5: Thử thật và chia sẻ (v1.0)

- [ ] Chạy đủ 24 ca kiểm thử, trong đó file đã đúng (L24) không bị sửa
- [ ] Dùng trên bản sao của 5-10 file thật, ghi lỗi vào Issues
- [ ] Kiểm tra file có bảng, ảnh, chân trang
- [x] Bảng sang trang không lặp tiêu đề: báo
- [ ] Bảng: không cắt đôi hàng, không tràn lề
- [ ] Thử trên một máy khác
- [ ] Viết hướng dẫn cài, chép vào thư mục Startup, không yêu cầu hạ mức bảo mật của Word

## Giai đoạn 6: Mở rộng

- [ ] Thay các khung tự chọn (hợp đồng, bản ghi nhớ, bản thỏa thuận, thư công, giấy tờ của Đảng) khi có mẫu thật
- [ ] Bộ thông số riêng cho từng trường hoặc đơn vị, gồm cả bỏ số trang ở bìa
- [x] Cảnh báo phông cũ TCVN3, VNI
- [x] Đọc ảnh chụp, ảnh scan thành văn bản (v0.12). Còn PDF scan, bảng kẻ khung, chữ viết tay

## Cách cập nhật

1. Lỗi và ý tưởng mới ghi vào Issues trên GitHub.
2. Mã VBA lưu dạng chữ (`.bas`) để xem được từng lần sửa đã đổi gì.
3. File `.dotm` hoàn chỉnh đăng ở mục Releases theo số phiên bản.
4. Không đưa công văn thật hay dữ liệu nhạy cảm lên repo, kể cả repo riêng tư.
