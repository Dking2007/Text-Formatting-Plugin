# Hai file để thử bản 0.8.1

Tên cơ quan, người và số liệu đều bịa. Tạo lại bằng `python thu-nghiem/ban-0.8.1/tao.py`.

**Cột "Dự kiến" suy ra từ mã của tool, chưa chạy hai file này trong Word.** Thấy khác thì chụp lại màn hình.

Thử trên bản sao để còn làm lại được.

## Phần 1. `1-cong-van-nhieu-loi.docx`, bấm Xử lý văn bản

| Chỗ trong file | Lỗi cài sẵn | Dự kiến sau khi xử lý |
|---|---|---|
| Khối đầu | "Số: 8 /CV-STD", tiêu ngữ viết hoa hết, "hà nội" viết thường, trích yếu đậm, "KÍNH GỬI" | Đúng thể thức, có đường kẻ dưới cơ quan và tiêu ngữ |
| "1. Chuẩn bị báo cáo" | Nghiêng, trong khi mục sau đậm | **Mới ở 0.8.1:** cả hai tiêu đề đậm, đứng |
| Điểm a, b, d, g; mục 1, 3 | Nhảy cóc | a, b, c, d; mục 1, 2 |
| Bốn đoạn chữ vỡ | TCVN3, VNI, VPS, VISCII, phông ghi là Arial | Đọc được tiếng Việt |
| "Đoạn này chép từ điện thoại" | Dấu tách rời khỏi chữ | Nhìn như cũ, bấm Ctrl+F gõ "điện thoại" thì tìm thấy |
| "Đoạn này dán từ trang web" | Chữ xanh, Calibri 11 | Đen, Times New Roman 14 |
| Ảnh có chữ "ẢNH THỬ" | Rộng quá lề, bị che | Nằm trọn trong lề. **Mới:** không còn báo "Nội dung: cỡ chữ" |
| Ba dòng trống dưới ảnh | Dòng giữa có ghi chú | **Mới:** còn lại dòng có ghi chú, ghi chú không mất |
| "Bổ xung", "xử dụng", " ," | Chính tả, dấu cách thừa | Bổ sung, sử dụng, hết dấu cách trước dấu phẩy |
| Khối ký | "KT GIÁM ĐỐC", "PGS.TS." trước tên, "Nơi nhận :" | "KT. GIÁM ĐỐC", bỏ học vị, nơi nhận đủ dấu chấm phẩy |
| "hội trường tầng 3 (chờ xác nhận)" | Tô vàng | **Vẫn còn**, tool để bạn quyết |

Rồi thử tiếp:

1. Bấm **Xử lý văn bản** lần hai. **Mới:** không còn báo "Đưa cả văn bản về Times New Roman".
2. Mở lại bản sao khác, xử lý xong bấm **Hoàn tác** trong hộp kết quả: văn bản về như lúc mới mở.

## Phần 2. `2-cong-van-den.docx`, thử liên kết văn bản

1. Mở file, bấm **Xử lý văn bản**.
2. Bấm **Soạn công văn trả lời**: hộp tạo văn bản có sẵn nơi gửi Sở Ví dụ và câu trả lời Công văn số 125/SVD-VP ngày 10 tháng 02 năm 2026.
3. Mở một văn bản trống, bấm **Chèn viện dẫn từ file khác**, chọn file này: có dòng "Căn cứ Công văn số 125/SVD-VP...".
