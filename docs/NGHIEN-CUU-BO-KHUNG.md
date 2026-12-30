# Nghiên cứu cho đợt 3 và chức năng scan

Đọc nguồn ngày 30/12/2026. Chỉ ghi số đo và nhận xét, không chép mẫu, logo của trường nào vào repo.

## 1. Trang bìa: các trường quy định khác nhau ra sao

| | ĐH Cần Thơ, Khoa Kỹ thuật điện | ĐH Tôn Đức Thắng (bậc đại học) | ĐH KHTN TP.HCM (chương trình tiên tiến) |
|---|---|---|---|
| Cơ quan, trường, khoa | Hoa, 14, đậm | Hoa, 14; cơ quan chủ quản không ghi đậm, trường và khoa đậm | Có tên trường và chương trình, không ghi cỡ |
| Loại tài liệu | Hoa, 18, đậm, **trên** tên đề tài | 16, đậm, **trên** tên đề tài | **Dưới** tên đề tài |
| Tên đề tài | Hoa, 24, đậm | 24, đậm, tên dài được chỉnh cỡ | Không ghi cỡ |
| Người hướng dẫn, người thực hiện | **Hai cột**. Nhãn hoa 12 đậm, tên 14 đậm, mã số và ngành 14 thường | Các dòng riêng, 14, đậm, hoa | Bìa chính chỉ có sinh viên, đứng trên tên đề tài. Bìa phụ thêm mã số và người hướng dẫn |
| Nơi, thời gian | "Tháng .../20...", 14, đậm | Thành phố và năm, 14, đậm | Thành phố và năm |
| Khoảng cách | Tính bằng **số dòng trống**: 1, 2, 3, 3, 4, 1 | Không ghi | Không ghi |
| Khung viền, logo | Có cả hai | Phần chữ không nhắc tới | Phần chữ không nhắc tới |
| Lề (cm: trên, dưới, trái, phải) | 3; 3; 3,5; 2 | 3,5; 3; 3,5; 2 (lề chung của quyển) | 3; 3,5; 3,5; 2 (lề chung của quyển) |

Nguồn: [ĐH Cần Thơ, 2023-2024](https://coe.ctu.edu.vn/ktd/images/upload/bieumau/2023/04_Quy-dinh-trinh-bay-LVTNTLTN_HKI_2023-2024.pdf), [ĐH Tôn Đức Thắng, ban hành năm 2013](https://fba.tdtu.edu.vn/sites/fba/files/upload-images/Programs/Final_Huong%20dan%20trinh%20bay%20KL%2CLV%2CLA.pdf), [ĐH KHTN TP.HCM](https://www.ctda.hcmus.edu.vn/wp-content/uploads/2022/06/CTTT_Quy-dinh-trinh-bay-KLTN-1.pdf). Hai bản sau chỉ đọc phần chữ, chưa xem hình trang mẫu. Quy định có thể đã được thay, nên người dùng phải đối chiếu với bản mới nhất của trường mình.

**Rút ra cho thiết kế**

1. Không có chuẩn chung, nên không làm bộ quy tắc trang bìa cố định cho mọi trường. Phải học theo từng trường.
2. Thứ tự thành phần khác nhau, nên thứ tự là một phần của bộ khung, không viết cứng trong mã.
3. Có trường quy định khoảng cách bằng số dòng trống. Vì vậy tool **không tự xóa dòng trống trên bìa**. Bộ khung ghi rõ đếm dòng trống hay đo khoảng cách đoạn.
4. Phần người hướng dẫn và người thực hiện có thể nằm hai cột, nên phải đọc được cả bảng và tab.
5. Trong một dòng có thể vừa đậm vừa thường (tên và mã số), nên không được ép cả dòng về một kiểu.
6. Tên đề tài dài được giảm cỡ, nên cần quy tắc dạng khoảng, không chỉ một số.
7. Bìa chính và bìa phụ có thể khác nhau, nên là hai mẫu trong cùng một bộ.

## 2. Scan: làm được tới đâu

| Đường đi | Đọc được tiếng Việt? | Nhận xét |
|---|---|---|
| Word mở PDF | PDF có sẵn chữ thì được | Microsoft ghi cách này hợp nhất với file chủ yếu là chữ; trang nhiều hình có thể thành một tấm ảnh. Trang này không nói tới bản scan ([nguồn](https://support.microsoft.com/en-us/word/opening-pdfs-in-word)) |
| Đọc chữ có sẵn trong Windows | Không thấy hỗ trợ | Bảng gói ngôn ngữ của Microsoft cho Windows 10 bản 1809 có gói đọc ảnh cho nhiều tiếng, riêng tiếng Việt không có. Bảng này cũ. Máy đang dùng Windows 11 cũng chỉ có tiếng Anh ([nguồn](https://learn.microsoft.com/en-us/windows-hardware/manufacture/desktop/features-on-demand-language-fod)) |
| Tesseract | Có | Mã nguồn mở, chạy offline. Kho dữ liệu ghi giấy phép Apache 2.0 ([nguồn](https://github.com/tesseract-ocr/tessdata_best)). Một khảo sát năm 2025 nhận xét dấu tiếng Việt và ảnh nhiễu vẫn là điểm yếu ([nguồn](https://arxiv.org/html/2506.05061v1)). Kết quả thử ở dưới |
| Dịch vụ trên mạng | Có | Loại, vì phải gửi văn bản ra ngoài |

Phụ lục I Nghị định 30, Phần II, có tiêu chuẩn cho văn bản số hóa: PDF 1.4 trở lên, ảnh màu, tối thiểu 200 dpi, tỷ lệ 100% ([nguồn](https://vanban.vcci.com.vn/hm_content/uploads/van-ban/ND_30-2020-ND-CP_Phu_luc.pdf)).

**Cách làm (từ 0.13.0):** một khung gắn bên phải trang trong Word, mã ở [doc-anh/](../doc-anh/).

1. `Nan.cs`: tìm tờ giấy trên mặt bàn, bỏ bóng, tách mực xanh và dấu đỏ, xoay thẳng. Mỗi dòng chữ in vốn thẳng, nên tìm một mặt cong trơn sao cho trừ đi thì mọi dòng nằm ngang; làm tương tự cho hai lề và nét kẻ dọc của bảng.
2. `BoCuc.cs`: tự tìm bảng, cột, dòng. Bản 0.12.0 để Tesseract tự chia, trên ảnh thật nó trộn hai cột tiêu đề và làm vỡ bảng.
3. `BoDoc.cs`: đưa từng dòng cho Tesseract. Chữ không ghép được thành âm tiết tiếng Việt mà nằm trên chỗ chấm chấm, hoặc liền nhau cả cụm, thì coi là viết tay và để “……”.
4. `Khung.cs`: khung trong Word, một add-in COM. Nút trên tab gọi nó, Word chỉ nạp từ lần bấm đầu tiên.

**Vì sao không chạy chương trình ngoài.** Bản thử đầu tiên dùng macro gọi công cụ hệ thống để chạy bộ đọc, phần mềm diệt virus trên máy phát triển coi cả `ND30.dotm` là mã độc. Bản 0.12.0 tách thành cửa sổ riêng nên bất tiện. Bản 0.13.0 nạp thẳng thư viện Tesseract trong tiến trình Word nên không phải chạy chương trình nào. Word 32 bit không nạp được thư viện 64 bit, chỉ khi đó khung mới gọi `tesseract.exe`; máy có quy tắc cấm Office tạo chương trình con thì đường này bị chặn ([nguồn](https://learn.microsoft.com/defender-endpoint/attack-surface-reduction-rules-reference#block-all-office-applications-from-creating-child-processes)).

**Ràng buộc**

- Chữ viết tay: Tesseract không đọc được, và dự án chưa tìm bộ đọc riêng cho chữ viết tay. Vì vậy chỉ tách ra và để người dùng gõ.
- PDF vẽ bằng thư viện có sẵn của Windows 10 trở lên, nhưng vẽ bằng CPU (`VePdf.cs`). Cách vẽ thường dùng card đồ họa: trên máy phát triển (Intel UHD), đọc PDF trong Word rồi để một lúc mới đóng thì tiến trình Word nằm lại, ngốn một nhân CPU và không tắt được. Đổi sang vẽ bằng CPU thì thử 4 lần không gặp lại.
- `ND30.DocAnh.dll` chưa ký số, máy cơ quan có thể chặn. Khi đó hỏi bộ phận CNTT.

**Đóng gói:** hai gói. `ND30-day-du.zip` có bộ đọc, `ND30.zip` là gói nhẹ. Bộ đọc là file riêng, bộ cài chép vào `%LOCALAPPDATA%\ND30-docanh`, không nhét vào `.dotm`. Gói đầy đủ do GitHub Actions dựng từ bộ cài Tesseract chính thức, có so mã SHA-256. Giấy phép: xem [doc-anh/GIAY-PHEP.txt](../doc-anh/GIAY-PHEP.txt). Bốn thư viện theo LGPL nằm ở file `.dll` riêng nên thay được.

**Kết quả thử ngày 30/12/2026:** Tesseract 5.5.6, dữ liệu `tessdata_best`, hai trang giả (một công văn, một quyết định, tổng 442 từ), phông Times New Roman, ảnh do máy tạo.

| Ảnh | Số từ sai hoặc thiếu |
|---|---|
| Rõ nét, 300 dpi | 15 (3,4%) |
| 200 dpi, hơi nghiêng, hơi nhiễu | 10 (2,3%) |
| Như chụp điện thoại: nghiêng, bóng tối, mờ | 385 (87%) |
| Vẫn ảnh đó, đã khử bóng, xoay thẳng và phóng to | 23 (5,2%) |

Bảng trên là bản thử đầu tiên bằng Python. Chương trình trong bản 0.12.0 đo lại cùng ngày: ảnh rõ sai 1,4 đến 1,7% số từ, ảnh scan 1,4 đến 2,2%, 24 ảnh giả chụp điện thoại nghiêng tới 9 độ sai 2,6 đến 6,1%. Khoảng 3 giây mỗi trang. Bài thử: `doc-anh/thu.py`.

- Phần lớn từ sai là nhầm dấu: "để" thành "đề", "TỈNH" thành "TÍNH", "ĐỐC" thành "ĐÓC". Một phần khác chỉ là dính dấu cách, như "VT,HC.".
- **Độ tin cậy do Tesseract báo không đủ để tìm chỗ sai.** Ở ảnh chụp đã làm sạch, trong 19 từ đọc ra không khớp chỉ có 7 từ dưới 80 điểm. "đề" đọc nhầm từ "để" vẫn được 95 đến 97 điểm. Vì vậy phải kèm luật ngữ cảnh, và hiện ảnh gốc cạnh chữ để người dùng đọc soát cả trang.
- Số và ngày tháng trong ảnh chụp đã làm sạch sai 1 trên 32 từ có số, nên vẫn phải soát.
- VBA không làm sạch ảnh được. Việc này do chương trình nhỏ đi kèm làm, rồi chương trình đó gọi Tesseract.
- Chưa thử ảnh chụp thật, phông khác, con dấu đè lên chữ, bảng, giấy nhăn. Ảnh thật có thể kém hơn số liệu trên.

**Không làm:** lấy cỡ chữ và lề từ bản scan để làm quy tắc. Ảnh có thể lệch hoặc bị co, nên số đo không đủ tin. Bộ khung vẫn học từ file Word.
