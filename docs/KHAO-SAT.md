# Khảo sát các công cụ định dạng văn bản

Khảo sát ngày 28/12/2026, dựa trên trang giới thiệu, README và bài viết. **Chưa cài hay chạy thử công cụ nào**, nên các tính năng dưới đây là theo lời nhà cung cấp.

## 1. Các công cụ đã xem

| Công cụ | Dạng | Dữ liệu | Giá | Điểm mạnh |
|---|---|---|---|---|
| [ChuanWord](https://www.chuanword.vn/) | Web | Tải file lên | Đang miễn phí | 26 tiêu chí, chấm điểm, báo lỗi rõ, có chuẩn đồ án/luận văn |
| [Cổng NĐ30, TLU](https://nghidinh30.tlu.edu.vn/) | Web | Xử lý ngay trong trình duyệt | Không thấy ghi giá | Mẫu 25 loại văn bản, chuẩn hóa file có sẵn |
| [Tấn Phát Digital](https://tanphatdigital.com/vi/tools/the-thuc-van-ban) | Web, điền form | Không thấy nói rõ | Không thấy ghi giá | 18 loại, xem trước A4, chỉ cho chọn giá trị trong khoảng quy định |
| [SLS Văn bản](https://slscompanyvietnam-tech.github.io/) | File HTML offline, có add-in Word | Trên máy | 299.000 đ/máy/năm (đang giảm còn 209.000 đ) | 28 loại và văn bản Đảng, soát hàng loạt, so sánh trước/sau, chuyển phông TCVN3/VNI |
| [Soạn thảo văn bản](https://soanthaovanban.vn/) | Web, dùng AI | Tải lên, tự xóa sau 7 ngày | Miễn phí | Soạn cả nội dung |
| [Căn chỉnh NĐ30, GiaovienDoiMoi](https://quantrimang.com/huong-dan-can-chinh-van-ban-theo-dung-nd-30-215440) | Web, cần tài khoản | Tải file lên | Bài viết nói sẽ thu phí sau 1/7 | Một nút bấm |
| [Chuẩn hóa thể thức, AnonyViet giới thiệu](https://anonyviet.com/cong-cu-chinh-the-thuc-van-ban-hanh-chinh-chuan-nd-30/) | Add-in Word | Không nói rõ | Miễn phí | Nút trên Ribbon, xoay trang ngang, giữ đoạn cùng trang |
| [MyWord](https://myword.vn/) | Add-in Word | Soát chính tả offline, các phần khác không nói rõ | Từ 380.000 đ/máy, mua một lần | Định dạng nhanh, thư viện mẫu tự thêm được |
| [vanban-formatter](https://github.com/cuongbkcareer/vanban-formatter) | Add-in Word và web | Trên máy | Miễn phí, **không ghi giấy phép** | Không dùng AI, kiểm tra và sửa tại chỗ, học định dạng từ file mẫu |
| [DocStd](https://github.com/sunfvn-tech/dinh-dang-van-ban-chuan) | Ứng dụng Windows | Trên máy | Miễn phí, **không ghi giấy phép** | Hỗ trợ Nghị định 78, xử lý bảng, đọc PDF, nhật ký những gì đã sửa |
| [vn-doc-format](https://github.com/quangns/vn-doc-format) | Dòng lệnh Python | Trên máy | Miễn phí, MIT | Kiểm tra kỹ, mục lục, bảng, hình, luận văn |
| [vn-nd30-document-engine](https://github.com/vbc-official/vn-nd30-document-engine) | Dòng lệnh Python | Trên máy | Miễn phí, MIT | Tạo và kiểm định file `.docx` |

## 2. Nhận xét

- **Ý tưởng của mình không mới.** Gần nhất là vanban-formatter và add-in của SLS.
- **Không tin sẵn số liệu của công cụ khác.** ChuanWord ghi tên loại văn bản cỡ 14-15, trong khi Phụ lục I ghi 13-14. Tác giả vanban-formatter nói thẳng số liệu "nhập từ trí nhớ, chưa đối chiếu với văn bản gốc". Bộ quy tắc của mình lấy từ bản gốc, đây là lợi thế cần giữ.
- **Cẩn thận với add-in được AnonyViet giới thiệu.** Bài hướng dẫn bảo thêm thư mục vào danh sách bỏ qua của Windows Defender. Không nên làm theo.
- **Giấy phép:** dự án không ghi giấy phép thì chỉ tham khảo ý tưởng, **không chép mã**. Dự án MIT được dùng lại nếu giữ ghi chú bản quyền.

## 3. Điểm học được

| Học từ | Áp dụng vào tool | Giai đoạn |
|---|---|---|
| ChuanWord, vanban-formatter | Nút **Kiểm tra**: liệt kê lỗi trước, người dùng xem rồi mới sửa | 3 |
| vanban-formatter, Tấn Phát | Giá trị đã nằm trong khoảng cho phép thì **giữ nguyên**, không ép về mặc định | 3 |
| DocStd | Sau khi sửa, báo đã sửa gì và còn chỗ nào cần điền | 3 |
| SLS | Lưu sẵn thông tin đơn vị: tên cơ quan, địa danh, người ký, nơi nhận | 3 |
| Tấn Phát | Tự thêm "Như trên", gạch đầu dòng, dấu `;` và `.` | 3 |
| AnonyViet, Soạn thảo văn bản | Khối chữ ký và Nơi nhận không bị tách sang hai trang | 2 |
| DocStd, vn-doc-format | Bảng: lặp dòng tiêu đề, không cắt đôi một hàng, không tràn lề | 5 |
| ChuanWord, vanban-formatter | Bộ thông số riêng cho từng trường hoặc đơn vị | 6 |
| SLS | Nhận ra phông cũ TCVN3, VNI và cảnh báo | 6 |

## 4. Không làm

Soạn nội dung bằng AI, soát chính tả, đọc PDF, mã QR, sổ văn bản, hồ sơ lưu trữ, chấm điểm trên thang 100. Các phần này đã có công cụ khác làm, hoặc không giúp file đúng thể thức hơn.

## 5. Chỗ đứng của tool

- Quy tắc lấy từ văn bản gốc, có ghi nguồn và ngày kiểm tra.
- Nằm ngay trong Word, một file `.dotm`, không cần mạng và không cần máy chủ.
- Có khung điền sẵn, nên ít phải đoán hơn các công cụ đọc file tự do.
- Tùy chỉnh được theo đơn vị.

## 6. Việc nên làm trước khi viết code

Dùng cùng một công văn giả, thử vài công cụ ở trên và ghi lại chỗ sai. Danh sách đó sẽ thành bộ ca kiểm thử cho tool. **Không tải công văn thật lên các trang web.**
