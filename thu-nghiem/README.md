# Văn bản giả để thử

Tên cơ quan, người và số liệu đều bịa. Tạo lại bằng `python thu-nghiem/tao.py`. Mã L.. xem [24 ca kiểm thử](../docs/NGHIEN-CUU-VIDEO.md).

| File | Có sẵn | Kết quả mong đợi sau Nhận diện |
|---|---|---|
| [cong-van-loi.docx](cong-van-loi.docx) | L01, L02, L03, L05, L09, L10, L12 đến L16, L18 đến L21 | 31 lỗi định dạng, sửa được hết, gồm cả Quốc hiệu bị rớt dòng và vị trí các khối. Các lỗi trong lời văn được liệt kê để tự sửa |
| [quyet-dinh-loi.docx](quyet-dinh-loi.docx) | L08, L11, L17, L22 | "UBND TỈNH MẪU" báo chưa rõ loại, vì hai dòng cùng đậm. Báo Điều 4 đứng sau Điều 2 |
| [cong-van-dung-L24.docx](cong-van-dung-L24.docx) | Đúng nhưng khác giá trị mặc định | Không có lỗi định dạng, Chuẩn hóa không đổi gì |
| [bao-cao-dang-loi.docx](bao-cao-dang-loi.docx) | Lề phải, giãn dòng, kết thúc `./.` | 7 lỗi định dạng, 2 việc cần xem |
| [duong-ke-loi.docx](duong-ke-loi.docx) | L07: nét vẽ quá dài, viền quá ngắn, gạch chân cả dòng | 9 lỗi sửa được, trong đó có đường kẻ tên cơ quan 212%, tiêu ngữ 35%; 1 việc cần xem ở trích yếu |
| [ke-go-tay.docx](ke-go-tay.docx) | L04, L06: tiêu ngữ viết hoa hết, đường kẻ gõ bằng `----`, `____`, gạch chân | 5 lỗi định dạng về bố cục, 4 việc cần xem: tiêu ngữ viết sai và 3 đường kẻ sai kiểu |
| [dau-cach-L23.docx](dau-cach-L23.docx) | L23, hai cột căn bằng dấu cách | 5 đoạn báo chưa rõ loại, không đoán bừa |
| [chinh-ta-loi.docx](chinh-ta-loi.docx) | Lỗi chính tả, và một câu đúng dễ bị báo oan | Bấm Soát chính tả: 10 chữ nghi sai, 11 chỗ ("xử dụng" 2 chỗ). Câu cuối không bị báo |
| [phong-cu.docx](phong-cu.docx) | Phông TCVN3, một đoạn VNI, hai đoạn đánh số tự động | Chuyển phông cũ: đọc được hết, đậm giữ nguyên. Đổi số tự động: 2 số thành chữ |
| [hop-cong-cu.docx](hop-cong-cu.docx) | 21 công cụ của các nhóm Chữ, Bảng ảnh, Trang, File cũ | Mỗi chỗ có ghi chú bên lề chỉ công cụ cần bấm. Làm hết thì bảng nằm trên trang ngang, số trang ở giữa đầu trang, không còn trang trắng |
| [truoc-khi-gui.docx](truoc-khi-gui.docx) | Nhóm Hoàn tất: 2 sửa đổi, 2 ghi chú, chữ ẩn, chỗ tô sáng | Chấp nhận sửa đổi: "mời họp vào sáng thứ Ba", hết ghi chú. Hoàn tác thì trở lại đủ |
| [tua-lua.docx](tua-lua.docx) | Dồn mọi loại lỗi vào một công văn: khối đầu và khối ký gõ bằng tab, ba loại phông, bảng và ảnh tràn lề, chính tả, sửa đổi đang theo dõi | Dùng để thử nặng, chạy theo thứ tự: Chấp nhận sửa đổi, Chuyển phông cũ, Đổi số tự động, Nhận diện, Chuẩn hóa, Soát chính tả |

Hai file thử riêng cho bản 0.8.1 nằm trong [ban-0.8.1](ban-0.8.1/), có bảng việc cần xem.

Bộ thử Bộ chuẩn nằm trong [bo-chuan](bo-chuan/), tạo lại bằng `python thu-nghiem/bo_chuan.py`: bốn công văn chuẩn để tool học, và `5-can-xu-ly.docx` để xem quy tắc được áp.

Bộ thử trang bìa nằm trong [bia](bia/), tạo lại bằng `python thu-nghiem/bia/tao_bia.py`: cho Bộ chuẩn học `bia-1` đến `bia-5`, rồi mở `bia-6.docx` bấm Xử lý văn bản. Mong đợi: lề, cỡ chữ, chữ đậm, căn lề về đúng; còn báo thiếu một dòng trống trên "BÁO CÁO TỐT NGHIỆP"; phần bài ở trang 2 giữ nguyên.

Bộ thử Mẫu của tôi nằm trong [mau-cua-toi](mau-cua-toi/), tạo lại bằng `python thu-nghiem/mau_cua_toi.py`: giấy mời để tập lưu mẫu, một mẫu có sẵn 6 ô, và bảng Excel 5 khách.

Ngày 29/12/2026 đã chạy cả chín văn bản trong Microsoft Word thật (16.0), bản ND30 0.5.7, kết quả đúng như bảng và Chuẩn hóa không đổi chữ.

Cả 24 ca đều đã có trong các file này. Ba file có lỗi định dạng ở trên không có đường kẻ, nên cũng bị nhắc "chưa thấy đường kẻ".
