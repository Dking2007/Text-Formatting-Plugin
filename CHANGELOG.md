# Lịch sử thay đổi

## 0.15.4, thử nghiệm, 03/01/2027

- **Trích yếu:** sửa lỗi của 0.15.3 làm tên riêng thành chữ thường, như “xã an mẫu”, khi tên cơ quan ở đầu văn bản cũng gõ chữ thường.
- **Tên bảng căn giữa** cũng được sửa: “BẢNG 1: số liệu” thành “Bảng 1: Số liệu”.

## 0.15.3, thử nghiệm, 03/01/2027

- **Trích yếu viết hoa hết được đưa về chữ thường.** Tên riêng dò từ chính lời văn bên dưới, danh sách tên tỉnh, cơ quan nhà nước và chữ viết tắt. Còn tên nào không chắc thì công cụ không đoán mà nhắc bạn tự gõ.
- **Dấu đầu dòng về một kiểu:** “*”, “•”, “–” thành “-”. Dấu “+” giữ lại khi là cấp dưới.
- **Trong bảng:** “nội dung” thành “Nội dung”, “Stt” thành “STT”; “3000” đứng cạnh “3.200” thành “3.000”; số thứ tự lẫn “1”, “2.”, “04” về một kiểu. Cột năm, mã, số điện thoại và số hiệu thì không đụng tới.
- **Tên bảng:** “BẢNG 1: kết quả” thành “Bảng 1: Kết quả”.

## 0.15.2, thử nghiệm, 02/01/2027

- **Đoạn bị căn giữa không còn bị bỏ qua.** Trước đây lời văn căn giữa thì nút Xử lý văn bản không nhận ra, nên dấu cách thừa và cỡ chữ to nhỏ ở đó còn nguyên.
- **Đề mục gõ kiểu nào cũng nhận:** “I/”, “III:”, “1-”, “2)” được đưa về “I.”, “1.”; “a.”, “c/” được đưa về “a)”, “c)”.
- **Trích yếu viết hoa hết được nhận ra** dù không căn giữa. Công cụ nhắc chứ không tự đổi sang chữ thường, vì không biết chữ nào là tên riêng.
- **Tự bỏ tô sáng** khi bấm Xử lý văn bản, và kể lại đã bỏ ở chỗ nào. Văn bản đọc từ ảnh thì giữ chữ tô vàng, vì đó là chỗ cần dò lại.
- **Khối ký gõ sát lề trái** dưới “Nơi nhận” cũng được đưa về hai cột. Khối ký nằm sát một bảng khác không còn làm lệnh bị trả lại.
- **Bảng số liệu nằm sau chữ ký** không còn bị nhận nhầm là nơi nhận và người ký.
- **Dọn thêm:** dấu cách trong ngoặc “( tăng 12% )”, gạch chân cả đoạn, in đậm cả câu dài, xuống dòng giữa đoạn làm chữ bị kéo giãn, dấu cách thừa trước “Kính gửi”, “KT.GIÁM ĐỐC” thiếu dấu cách, “Lưu: vt” viết thường, đậm nghiêng lẫn lộn trong bảng.

## 0.15.1, thử nghiệm, 01/01/2027

- **Bản in nhạt, bản scan xám đọc đúng hơn hẳn.** Mực nhạt được làm đậm lại trước khi đọc. Trang mực đậm bình thường giữ nguyên như trước.
- **Bỏ thư viện tải mạng libcurl khỏi gói đọc ảnh,** cùng 7 thư viện chỉ nó cần. Bản cài đè tự dọn các file cũ này. Gói nhẹ hơn.

## 0.15.0, thử nghiệm, 01/01/2027

- **Đọc ảnh làm lại phần nhận bố cục.** Chỉ tách hai cột khi chắc là khối tiêu đề hoặc khối chữ ký. Trước đây dòng “Ví dụ 1:” đứng cạnh tên cơ quan ở giữa trang cũng bị ghép thành hai cột.
- **Giữ như bản giấy:** chữ đậm, chữ nghiêng, cỡ chữ, dòng ở giữa, dòng thụt lề và dấu “*” dưới tên cơ quan của Đảng.
- **Trang không phải văn bản trọn vẹn thì không ép vào khung.** Trang giữa, trang sách, trang hướng dẫn được đưa vào Word đúng như đã đọc. Khung đọc ảnh nói rõ vì sao.
- **Đọc đúng dấu hơn.** Mỗi dòng được đọc ba lần rồi chọn từng chữ, có đối chiếu với các cụm từ hay gặp trong văn bản hành chính.
- **Chữ in đọc chưa chắc thì được tô vàng** để xem lại, thay vì thành “……” như trước. Dấu “……” dành cho chỗ viết tay hoặc bỏ trống. Ảnh mờ vẫn có chữ sai mà không được tô, nên cần dò lại với bản gốc.
- **Trích yếu công văn xuống dòng ở “số 30/2020/NĐ-CP ngày …”** không còn bị coi là dòng số hiệu và viết hoa chữ “NGÀY”. Lỗi này có cả ở văn bản gõ tay.

## 0.14.1, thử nghiệm, 31/12/2026

- **Số trang gõ tay** như “Trang 1/3”, “- 2 -” ở đầu hoặc chân trang nay được thay bằng số tự động, đặt giữa đầu trang, từ trang 2. Trước đây trang nào cũng hiện “Trang 1/3”. Dòng có lẫn chữ khác thì giữ nguyên.
- **Giãn dòng đều nhau.** Đoạn thưa đoạn sít trong lời văn được đưa về một kiểu, theo kiểu có nhiều chữ nhất.

## 0.14.0, thử nghiệm, 31/12/2026

- **Nhận ra các thành phần kể cả khi gõ sai kiểu chữ.** Trước đây tên cơ quan, tên loại, thẩm quyền ban hành và chức vụ chỉ được nhận khi đã in hoa. Nay tool dựa vào chỗ đứng và từ mở đầu, nên “Ubnd tỉnh mẫu”, “Quyết định”, “giám đốc sở…”, “phó giám đốc” đều nhận đúng, rồi tự viết hoa.
- **Tự sửa thêm:** ký hiệu “05/qđ-svt”, trích yếu “V/v…” và dấu chấm cuối, “NƠI NHẬN”, nơi nhận thiếu gạch đầu dòng, căn cứ thừa gạch đầu dòng, “Điều 1 :”, “1)” và “b,” trong các điều, “Căn cứ luật…”, dấu cuối các dòng căn cứ, dấu cách thừa trước dấu phẩy sau số và sau ngoặc.
- Thẩm quyền ban hành và “QUYẾT ĐỊNH:” lệch sang trái nay được canh giữa. Bản trước không kiểm chỗ này.
- Bỏ gạch chân ở họ tên, chức vụ, tên loại, ngày tháng; “Điều 4.” đậm cả câu thì chỉ giữ đậm chữ Điều và số.
- **Soát số trong bảng**, nằm trong Chỉ kiểm tra: cộng lại dòng tổng và cột tổng, nhân lại số lượng với đơn giá, chỗ lệch thì ghi số đúng ra phải là bao nhiêu. Chỉ báo, không tự sửa.
- **Sửa lỗi sót file tạm** ở lệnh So hai bản của 0.13.1: so khi văn bản đang mở thì để lại trong thư mục tạm của máy một file chứa chữ của văn bản đó. Bản này không để lại nữa và tự xóa các file cũ còn sót.
- **Tên cơ quan dài không còn bị cắt đôi tên riêng khi xuống dòng.** Ví dụ “CÔNG TY BÁNH KẸO VĂN MẪU” nay xuống dòng ở trước “VĂN MẪU”, không để lẻ mỗi chữ “MẪU”. Áp dụng khi tạo văn bản mới và khi bấm Xử lý văn bản.
- Soát mâu thuẫn không còn báo oan “Dẫn tới Điều không có trong văn bản” khi tên Điều gõ thừa dấu cách, như “Điều 1 :”.

## 0.13.1, thử nghiệm, 31/12/2026

- Ảnh thành văn bản: dòng chữ in chỉ có ngày tháng, “- Lưu: VT, HC.”, “Số: …” và chức vụ như “TRƯỞNG PHÒNG” không còn bị coi nhầm là chữ viết tay rồi thành “……” khi ảnh hơi mờ hoặc cong. Chữ máy đọc chưa chắc vẫn được nhắc để bạn xem lại.
- **Soát cả thư mục.** Chọn một thư mục, tool kiểm thể thức, mâu thuẫn và chính tả của từng văn bản rồi ghi ra một bảng chung, bấm tên là mở file. Chỉ đọc, không sửa file nào. File hỏng hoặc có mật khẩu thì ghi rõ. Bấm Dừng lúc nào cũng được.
- **So hai bản.** Chọn bản dự thảo và bản trình ký, tool ghi ra bảng chữ, số, ngày nào đã đổi, đoạn nào thêm, bớt hoặc chuyển chỗ, kèm trang và Điều. Có xét bảng, chú thích, đầu trang, chân trang, số đánh tự động. Không xét định dạng, không sửa file nào.
- **Sửa một lỗi làm Word sập lúc đóng** sau khi tool đã nhận diện nhiều văn bản cũ. Dòng mã gây lỗi có từ các bản trước.
- **Gỡ sạch bằng một nút.** Vào Cài đặt của Windows, mục Ứng dụng, tìm ND30 rồi bấm Gỡ cài đặt, hoặc chạy `Go-cai-dat-ND30.cmd`. Mẫu của tôi, bộ chuẩn, từ điển và khung riêng được giữ lại, muốn xóa cả thì gõ `XOA`.
- **Bộ cài nói rõ khi bị từ chối:** ghi đúng mục bị chặn, cho biết phần nào vẫn dùng được và hỏi có thử lại không.

## 0.13.0, thử nghiệm, 31/12/2026

- **Ảnh thành văn bản nằm hẳn trong Word.** Bấm nút trên tab Thể thức, khung mở ngay bên phải trang. Chọn ảnh, dò lại, bấm Đưa vào Word là xong, tự xử lý thể thức luôn. Không còn cửa sổ và biểu tượng riêng.
- **Đọc được PDF scan** và TIFF nhiều trang, tối đa 50 trang một lần. Trang nằm ngang, lộn ngược tự xoay lại.
- **Nắn ảnh cong, méo.** Tự tìm tờ giấy trên mặt bàn, bỏ phần thừa, kéo phẳng trang bị cong và lề bị xiên do chụp chéo.
- **Tiêu đề hai cột không còn trộn dòng.** Tool tự chia cột, chia dòng rồi mới đọc.
- **Bảng kẻ khung** ra đúng bảng trong Word, kể cả ô gộp. Cột số thứ tự đọc sót thì điền theo thứ tự.
- **Chữ viết tay, chữ ký, dấu đỏ** được tách khỏi chữ in. Chỗ điền tay để “……” kèm ảnh để bạn gõ vào. Máy không đọc được chữ viết tay nên không ghi chữ đoán bừa vào văn bản.
- **Soát mâu thuẫn trong văn bản:** số tiền bằng số khác bằng chữ, ngày không có thật, thứ lệch ngày, ngày kết thúc trước ngày bắt đầu, dẫn tới Điều hoặc Phụ lục không có. Chỉ báo, không tự sửa.
- Sửa lỗi nhầm dấu ở các cụm quen thuộc như "TRƯỚNG PHÒNG", "GIÁM ĐÓC", và ghi rõ đã sửa từ chữ nào.

## 0.12.0, thử nghiệm, 30/12/2026

- **Ảnh thành văn bản.** Chọn ảnh chụp hoặc ảnh scan, tool đọc chữ ngay trên máy, không gửi ảnh đi đâu. Ảnh gốc nằm cạnh chữ để dò và sửa từng dòng, chỗ cần xem kỹ được tô vàng. Bấm Mở trong Word rồi Xử lý văn bản. Tự xoay thẳng, khử bóng, nhận nhiều trang một lần.
- Phần đọc ảnh là chương trình riêng, mở bằng biểu tượng trên màn hình nền. Add-in không tự chạy nó, vì macro chạy chương trình khác thì phần mềm diệt virus chặn cả add-in.
- Từ bản này có **hai gói tải**: `ND30-day-du.zip` có phần đọc ảnh, `ND30.zip` là gói nhẹ như trước. Phần đọc ảnh dùng Tesseract, phần mềm mã nguồn mở, kèm đủ giấy phép.
- **Trang bìa.** Bộ chuẩn học được trang bìa báo cáo, đồ án, là loại không theo Nghị định 30. Vào Bộ chuẩn, bấm Thêm trang bìa chuẩn, chọn vài bìa đã đúng. Tool đoán sẵn tên từng dòng, bạn xem lại ở bìa đầu, các bìa sau tự nhận.
- Xử lý văn bản, Chỉ kiểm tra và Gợi ý khi soạn dùng được với bìa. Chỉ trang bìa được sửa, phần bài phía sau giữ nguyên. Số dòng trống, khung viền, cỡ ảnh, phần bị thiếu thì chỉ báo.
- Cỡ chữ khác nhau giữa các bìa chuẩn thành một khoảng, ví dụ tên đề tài cỡ 20 đến 24.
- **Lời hướng dẫn riêng** cho từng phần của bìa, hiện trong Gợi ý khi soạn và đi theo file bộ khung.
- **Gộp bộ khung của nhiều người.** Nhập một bộ trùng loại, trùng cơ quan thì chọn được Gộp vào bộ cũ. Quy tắc tính lại như thể học tất cả trên một máy, văn bản đã có thì không tính hai lần.
- File xuất của trang bìa chỉ kèm những câu lặp lại ở các bìa. Tên người và tên đề tài không được gửi đi.
- **Kho bộ khung chung** `bo-khung/`, có bước kiểm tự động cho mỗi đóng góp.
- File bộ khung của trang bìa cần bản 0.12.0 trở lên. Bộ của văn bản hành chính và Đảng vẫn đọc được bằng bản 0.10.0.

## 0.11.0, thử nghiệm, 29/12/2026

- **Gợi ý khi soạn.** Con trỏ ở phần nào thì một hộp nhỏ nhắc cách soạn phần đó, kèm ví dụ. Gõ xong một đoạn rồi sang đoạn khác thì tool báo ngay chỗ sai định dạng và chính tả của đoạn vừa gõ.
- Bấm Sửa để sửa đúng đoạn đó, Hoàn tác để trả lại, Bỏ qua để không nhắc nữa cho tới khi đóng Word. Không bấm thì văn bản không bị đổi gì.
- Nút bật tắt nằm trên tab, có ba chế độ chung: tự động (chỉ bật với văn bản có khung), luôn bật, luôn tắt.
- Lời nhắc theo đúng Bộ chuẩn đang dùng, nếu có.
- Sửa lỗi: đường kẻ dưới trích yếu của quyết định, nghị quyết và các loại có tên bị coi là dòng trống. Bấm Xử lý lần nữa thì đường kẻ bị xóa rồi vẽ lại, bấm riêng Dọn khoảng trắng thì mất hẳn. Vì vậy câu "bấm lần hai không đổi gì" của bản 0.8.1 chưa đúng với các loại này.

## 0.10.0, thử nghiệm, 29/12/2026

- **Bộ chuẩn, tự học quy tắc** (trong Mẫu của tôi). Chọn vài văn bản đã đúng ý, tool tự xếp theo loại và cơ quan rồi đo cỡ chữ, đậm nghiêng, căn lề, thụt dòng, giãn dòng, cách đoạn, lề trang. Không dùng AI, không gửi gì ra ngoài.
- Xử lý văn bản và Tạo văn bản tự theo bộ chuẩn của đúng loại đó. Văn bản thiếu phần mà file chuẩn nào cũng có thì được nhắc.
- Quy tắc học được mà khác Nghị định 30 thì chưa dùng, chờ bạn bật. Quy tắc nào cũng tắt được, lề, cỡ chữ và thụt dòng đổi số được.
- Người ký và nơi nhận lặp lại trong các file chuẩn được điền sẵn khi tạo văn bản.
- Xuất và nhập bộ khung: gửi quy tắc của một Bộ chuẩn, kèm mẫu bạn chọn, sang máy khác bằng một file `.docx`. Vào Mẫu của tôi, Bộ chuẩn, bấm Xuất bộ khung hoặc Nhập bộ khung.
- File xuất không chứa tên file gốc, người ký, nơi nhận. Chữ còn nằm trong mẫu được hiện ra để đọc lại trước khi gửi.
- Khi nhập: từ chối file có macro và file hỏng, bỏ dòng lạ hoặc số vô lý, hỏi trước khi thay bộ cũ. Quy tắc khác Nghị định 30 luôn chờ bạn bật, kể cả khi người gửi đã bật.
- Bộ nhập về ghi rõ còn nguyên hay đã sửa khác bản gốc.

## 0.8.1, thử nghiệm, 29/12/2026

- Hết báo "Nội dung: cỡ chữ" mà bấm sửa không được: đoạn chỉ có ảnh, dấu cách hoặc dấu ghi chú không còn bị xét cỡ chữ.
- Dòng trống dưới ảnh được dọn. Dòng trống có gắn ghi chú bên lề thì giữ, trước đây cả bước dọn bị hủy vì dòng này.
- Tiêu đề khoản "1. ..." luôn đậm, đứng theo Phụ lục I. Trước đây có mục nghiêng, có mục đậm.
- Bấm Xử lý văn bản lần nữa thì không còn báo "Đưa cả văn bản về Times New Roman" khi văn bản đã đúng phông.
- Khi tool tự hoàn tác vì chữ bị lệch thì nói rõ lệch gần chỗ nào.

## 0.8.0, thử nghiệm, 29/12/2026

- **Xử lý văn bản, một nút làm hết.** Chuyển phông, nhận diện, dọn, sửa chính tả, sửa thể thức rồi kiểm lại trong một lần bấm. Xong thì liệt kê đã sửa gì, còn gì cần bạn quyết. Hoàn tác đưa về đúng như trước.
- **Những mục trước đây chỉ báo nay sửa được:** điểm nhảy cóc (a, b, d), mục nhảy số (1, 3), học vị trước tên người ký, "Như trên" trong quyết định, chỗ tô sáng, số Điều nhảy cóc. Điểm, mục chỉ đánh lại khi không có chỗ nào viện dẫn tới số cũ. Số Điều và chỗ tô sáng thì hỏi trước.
- **Phông chữ.** Thêm bảng mã VPS, VISCII và dấu rời. Nhận ra chữ vỡ theo nội dung, kể cả khi file đã bị đổi sang Arial. Mọi chữ về Times New Roman, kể cả phông ẩn của chữ có dấu.
- **Học vị** nhận đủ ThS, TS, PGS.TS, GS.TS, BS.CKII, Tiến sĩ, Thạc sĩ. Trường học, bệnh viện, viện, công an, quân đội được ghi học vị, quân hàm nên không báo.
- **Liên kết văn bản:** nhân bản để soạn số mới, soạn công văn trả lời, tạo văn bản có sẵn căn cứ, chèn câu viện dẫn đọc từ file khác.
- **Kiểm thêm:** thành phần bắt buộc còn thiếu, chữ "Điều ..." chưa đậm, khoảng trước sau quá rộng.
- Ribbon xếp lại theo ba bước Tạo, Xử lý, Hoàn tất. Nút Tự kiểm chuyển vào Trợ giúp, tên mới là Kiểm tra bộ cài khi tool lỗi.

## 0.7.2, thử nghiệm, 29/12/2026

- Kiểm tra báo trang trắng ở cuối văn bản và bỏ được dòng trống, ngắt trang thừa gây ra nó.
- Sửa chữ xong mà khối ký bị đẩy sang trang khác thì tool giữ lại luôn, không phải bấm Chuẩn hóa thêm lần nữa.
- Khối ký nằm ngay dưới bảng số liệu: hàng cuối của bảng đi cùng khối ký. Trước đây tool so nhầm với đoạn văn đứng trước bảng.

## 0.7.1, thử nghiệm, 29/12/2026

- **Viết hoa.** Soát chính tả báo và sửa tên riêng viết thường (hà nội, chính phủ, ủy ban nhân dân, tên tỉnh), "nghị định số 30", chữ đầu câu, chữ đầu điểm a), b), c). Tên tỉnh dễ lẫn với lời thường như Hòa Bình chỉ nhận khi có chữ "tỉnh" đứng trước.
- **Khối đầu và khối ký.** Kiểm tra báo và sửa: địa danh viết thường, KÍNH GỬI viết hoa, "Số:  7 / CV-STD", TL KT TM TUQ thiếu dấu chấm, nơi nhận thiếu dấu chấm phẩy. "Nơi nhận :" và "TL GIÁM ĐỐC" nay nhận diện được, trước đây cả khối bị bỏ qua.
- **Bảng.** Kiểm tra báo bảng lẫn phông, nhiều cỡ chữ, căn lề lệch nhau trong cột; Chuẩn hóa đưa về một kiểu. Bảng tràn lề được kéo về vừa phần chữ.
- **Cỡ chữ lời văn** lẫn 13 và 14 trong một văn bản thì báo, Chuẩn hóa đưa về cỡ có nhiều chữ hơn, theo yêu cầu thống nhất cỡ chữ của Phụ lục I.
- Kiểm tra thêm: chữ màu và nền màu, ảnh quá lề hoặc bị che, số mục nhảy cóc, thiếu dấu cách sau số mục, câu bị ngắt thành nhiều đoạn.
- **Biểu tượng** cho các nút trên tab Thể thức và 24 công cụ trong Hộp công cụ. Biểu tượng trong hộp cần Windows 10 trở lên.
- **Nhanh hơn với file dài.** File 32 trang có bảng 300 hàng: Nhận diện từ 10,8 còn 4,4 giây, Kiểm tra từ 7,5 còn 3,8 giây. Màn hình đứng yên trong lúc kiểm và sửa, không còn nhảy trang.

## 0.7.0, thử nghiệm, 29/12/2026

- **Mẫu của tôi.** Bấm Lưu thành mẫu, bôi đen chỗ hay thay đổi, đặt tên ô. Lần sau chọn mẫu, điền các ô là có văn bản mới, phần còn lại giữ nguyên định dạng của cơ quan bạn.
- Một ô thay được mọi chỗ có đúng chữ đó trong phần thân văn bản. Giá trị lần trước được điền sẵn, chỉ lưu trên máy, xóa được.
- Mẫu không giữ ghi chú (comment) của văn bản gốc.
- Tìm, ghim, xếp nhóm, sửa, xóa mẫu. Xuất một mẫu hoặc cả bộ ra một file để gửi người khác, nhập từ file .dotx hoặc .docx. File xuất không mang theo giá trị đã điền. File có macro không nhập được.
- **Tạo loạt từ Excel.** Hàng đầu của trang tính là tên các ô, mỗi hàng sau ra một văn bản. Số và ngày lấy đúng như Excel đang hiện.
- **Đoạn hay dùng.** Bôi đen chữ, đặt tên để lưu; lần sau chèn vào chỗ con trỏ, theo định dạng của chỗ đang gõ.
- Tự kiểm có thêm nhóm thử Mẫu của tôi.

## 0.6.5, thử nghiệm, 29/12/2026

- **Nhận diện dựng bảng cho khối ký và Nơi nhận gõ bằng tab hoặc dấu cách**, kể cả hai người ký ở biên bản. Nơi nhận nằm dưới khối ký được đưa lên ngang chức vụ. Không thấy đủ chức vụ và họ tên thì để nguyên.
- File đang bật theo dõi sửa đổi cũng dựng được bảng khối đầu và khối ký, xong bật theo dõi lại như cũ.
- **Hộp Kiểm tra sửa được thêm:** số tự động, phông cũ, số trang ở cuối trang hoặc ở trang đầu, bảng sang trang chưa lặp tiêu đề. Nút Hoàn tác lùi đủ các bước đã làm.
- Gạch đầu dòng tự động trong Nơi nhận, Kính gửi đổi được thành dấu gạch gõ tay.
- Cơ quan chủ quản bị tô đậm nay nhận ra được khi dòng dưới mở đầu bằng Sở, Phòng, Cục, Trường...
- Đoạn có chữ đậm xen chữ thường giữ nguyên kiểu chữ khi Nhận diện.
- Kiểm tra văn bản 454 đoạn còn khoảng 1,4 giây, trước là gần 6 giây.
- File gõ bằng phông cũ thì Nhận diện nhắc chuyển phông trước.

## 0.6.4, thử nghiệm, 29/12/2026

Thử trên chín kiểu trình bày hay gặp ở file cũ.

- **Nhận diện tự dựng bảng cho khối đầu gõ bằng tab hoặc dấu cách.** Trước đây khối này bị nhầm thành lời văn, làm sót cả dòng Kính gửi.
- **Quốc hiệu và Tiêu ngữ xuống dòng bằng Shift+Enter** được tách ra và nhận đúng.
- **Khối ký bị cắt sang hai trang:** Kiểm tra báo, Chuẩn hóa giữ chức vụ, họ tên và đoạn cuối của lời văn trên cùng một trang.
- **Thiếu số trang:** bấm sửa ngay trong hộp Kiểm tra, khi đầu trang và chân trang đang trống.
- Quốc hiệu rớt dòng trong bảng ba cột có cột đệm cũng tự nới được.
- Hướng dẫn dùng khung trong WPS Office. Add-in không chạy trong WPS.

## 0.6.3, thử nghiệm, 29/12/2026

Đối chiếu lại bố cục với mẫu trình bày trong bản ký số của Nghị định 30/2020/NĐ-CP.

- **Kiểm tra báo và Chuẩn hóa sửa vị trí các khối:** địa danh phải cùng dòng với số, "Nơi nhận" ngang hàng chức vụ, trích yếu công văn cách số 6pt, các gạch đầu dòng dưới Kính gửi thẳng nhau dưới dấu hai chấm.
- **Điều, khoản có tiêu đề, mục La Mã, căn cứ** cũng được xét thụt đầu dòng, cách đoạn và giãn dòng như lời văn.
- Báo khi Kính gửi, tên loại, khối ký sát dòng trên, hoặc chỗ ký quá hẹp. Nghị định không cho con số ở các chỗ này, tool lấy gần theo mẫu.
- Khung hành chính nới khoảng cách trên tên loại, Kính gửi, thẩm quyền và "QUYẾT ĐỊNH:" cho gần với mẫu.
- [Bộ quy tắc](docs/QUY-TAC.md) ghi rõ chỗ nào là quy định, chỗ nào là tool tự chọn.

## 0.6.2, thử nghiệm, 29/12/2026

- **Kiểm tra báo Quốc hiệu bị rớt xuống hai dòng.** Chuẩn hóa tự nới ô bên phải để câu nằm trọn một dòng, rồi chỉnh lại đường kẻ. Cột trái không đủ chỗ thì chỉ nhắc.
- **Kiểm tra báo dấu cách thừa ở giữa câu**, bấm vào là tới đúng chỗ và sửa được. Dấu cách dùng để thụt đầu dòng nay cũng sửa được ngay trong hộp Kiểm tra.
- Ô cuối của bảng số liệu không còn bị báo nhầm là "chưa rõ loại".

## 0.6.1, thử nghiệm, 29/12/2026

- **Sửa lỗi Word treo khi hoàn tác "Chấp nhận sửa đổi, xóa ghi chú".** Lỗi nằm ở lệnh chấp nhận hàng loạt của Word, nay tool chấp nhận từng sửa đổi một.
- **Bảng vừa khổ giấy** nay thu được cả bảng có cột đặt bề rộng cố định. Bản 0.6.0 báo đã sửa mà bảng vẫn tràn lề.
- Nút Hoàn tác không còn báo nhầm là bạn đã gõ thêm khi số trang ở đầu trang, chân trang tự đổi.
- Thêm hai file mẫu để thử Hộp công cụ, mỗi chỗ sai có ghi chú bên lề chỉ công cụ cần bấm.

## 0.6.0, thử nghiệm, 29/12/2026

- **Hộp công cụ mới, 24 công cụ** chia năm nhóm, mở cạnh văn bản. Chọn một công cụ, đọc ghi chú rồi bấm **Làm ngay**. Kết quả hiện ngay trong hộp, có nút **Hoàn tác**. Công cụ hay dùng còn có trong hai menu **Đổi chữ hoa** và **Làm nhanh** trên tab.
  - **Chữ:** bốn kiểu đổi chữ hoa, chữ thường, ngoặc kép cong, giữ số không rớt xuống dòng, đọc số ra chữ.
  - **Bảng, ảnh:** bảng vừa khổ giấy, lặp dòng tiêu đề, căn chỉnh chữ trong bảng, ảnh vừa lề.
  - **Trang:** quay ngang phần đang chọn, đánh số trang đúng quy định, chèn mục lục, giữ khối chữ ký liền một trang, xóa trang trắng ở cuối.
  - **File cũ:** bỏ màu và liên kết dán từ web, cùng bốn lệnh đã có là chuyển phông, đổi số tự động, nối dòng, dọn khoảng trắng.
  - **Hoàn tất:** kiểm trước khi gửi, chấp nhận sửa đổi và xóa ghi chú, xuất PDF.
- Công cụ nào không được đổi chữ thì tool so lại chữ sau khi chạy, lệch thì tự trả lại.
- Kiểm tra không còn áp quy tắc lời văn cho mục lục và cho dòng chỉ có một ảnh.
- Sửa lỗi: phép so chữ có thể báo nhầm khi Word tự thêm hoặc bớt đầu trang, chân trang rỗng.

## 0.5.8, thử nghiệm, 29/12/2026

- **Tự sửa chính tả.** Nút mới **Tự sửa chính tả** sửa ngay mọi chữ có gợi ý chắc rồi liệt kê từng chữ đã sửa. Trong hộp Soát chính tả có thêm **Sửa hết … chữ** và **Hoàn tác**. Chữ không có gợi ý chắc vẫn để bạn quyết. Ctrl+Z một lần là trả lại.
- **Giao diện mới cho mọi hộp thoại:** nền trắng, nút phẳng sáng lên khi rê chuột và đậm đi khi nhấn, danh sách có nhãn màu, bấm vào đâu trên hàng cũng chọn được. Danh sách dài thêm khi cửa sổ Word cao.
- Bấm nhanh nhiều lần không còn bị mất lần bấm. Trước đây lần bấm thứ hai hay bị bỏ qua.
- Hộp mở cạnh văn bản không còn tràn khỏi mép dưới của cửa sổ Word. Khi đang sửa hoặc kiểm tra, nút chính báo là đang chạy.
- Kiểm tra xong, hết lỗi thì nút chính chuyển sang **Soát chính tả**.

## 0.5.7, thử nghiệm, 29/12/2026

- **Sửa được nhiều mục "Xem lại" ngay trong hộp Kiểm tra.** Mục nào chỉ có một đáp án đúng thì nút **Sửa chỗ này** sáng lên và cho xem trước kết quả. Hết lỗi định dạng thì có nút **Sửa nốt … việc** để sửa một lượt, Ctrl+Z một lần là trả lại. Gồm: tiêu ngữ, quốc hiệu, số và ngày tháng thiếu số 0, chữ `CV` thừa, dấu phẩy sau địa danh, dòng Lưu, họ tên viết hoa hết, "điều" chưa viết hoa, dấu cuối câu, và vẽ đường kẻ còn thiếu hoặc gõ tay.
- Nút **Chuẩn hóa** vẫn chỉ sửa định dạng, không đổi chữ. Mục cần hiểu nội dung, như học vị hay thứ tự Điều, vẫn để bạn tự sửa.
- Sửa lỗi: sau Chuẩn hóa, đường kẻ vẽ rời đè lên dòng dưới khi chữ thu nhỏ lại.

## 0.5.6, thử nghiệm, 29/12/2026

- **Đường kẻ gõ bằng dãy `----`, `____` hoặc gạch chân chữ** nay được báo là sai kiểu, kèm cách sửa. Trước đây dãy gạch bị báo "chưa rõ loại", còn tiêu ngữ gạch chân thì không báo gì.
- Thêm file mẫu cho hai lỗi này và lỗi tiêu ngữ viết hoa toàn bộ. Cả 24 ca kiểm thử nay đều có trong file mẫu.

## 0.5.5, thử nghiệm, 29/12/2026

- **Kiểm độ dài đường kẻ** dưới tên cơ quan và trích yếu (1/3 đến 1/2 dòng chữ), dưới tiêu ngữ và tiêu đề Đảng (bằng dòng chữ). Nhận ba kiểu: nét vẽ rời, viền của đoạn trống ngay dưới, gạch chân cả dòng. Hai kiểu đầu sửa được, kiểu cuối và trường hợp không thấy đường kẻ thì báo để tự xem.
- **Sửa lỗi văn bản tạo mới có đường kẻ dưới tên cơ quan quá dài** (bản 0.5.4 kẻ "SỞ THÍ DỤ" dài khoảng 73% dòng chữ). Các bản trước đo sai bề rộng dòng chữ. Đường kẻ dưới trích yếu nay cũng dài theo chữ, không còn cố định 40 mm.
- Nhận diện không còn làm mất gạch chân có sẵn trong đoạn.
- Tự kiểm có thêm phần đường kẻ, so với bề rộng chữ tính từ file phông.

## 0.5.4, thử nghiệm, 29/12/2026

Bản đầu tiên được thử đầy đủ trong Microsoft Word thật (16.0, Windows 11). Tự kiểm: 10 nhóm chức năng và 64 khung đều đạt.

- **Sửa lỗi không tạo được văn bản từ khung** ("Could not open macro storage"). Word không tin thư mục con của Startup nên chặn khung tải từ mạng. Bộ cài nay chép khung vào thư mục Templates, nơi Word tin cậy sẵn. **Cần chạy lại `Cai-dat-ND30.cmd`**, không chỉ thay file `ND30.dotm`.
- **Nhận diện nhanh hơn nhiều:** văn bản thử 31 trang từ 43 giây còn 3,6 giây.
- Đổi số tự động: số không còn mang phông khác với chữ của đoạn.
- Công văn: gõ sẵn "V/v" hay "Về việc" trong trích yếu không còn bị lặp.
- Đọc số ra chữ: chỉ bôi đen con số mà ngay sau là "đồng" thì vẫn viết đúng thứ tự.
- Ô Người ký gõ thẳng được, kể cả chỉ có họ tên. Danh sách loại văn bản hết thanh cuộn ngang thừa.

## 0.5.3, thử nghiệm, 29/12/2026

- Hộp thoại đã nạp được trong Microsoft Word thật (bản 0.5.2).
- **Sửa lỗi "Subscript out of range"** khi máy chưa điền thông tin đơn vị. Hàm giải mã chữ không chịu được chuỗi rỗng, vì trong Word `Split` của chuỗi rỗng không trả về phần tử nào.
- Sửa lỗi nút Đóng của bảng thông báo có thể không ăn sau khi một lệnh hỏng giữa chừng.
- **Thêm nút Tự kiểm** ở nhóm Tiện ích: chạy thử mọi chức năng và mọi khung trên văn bản tạm trong Word của bạn, rồi ghi kết quả ra một văn bản mới. Không đụng tới văn bản đang mở, không ghi thông tin đơn vị hay từ điển.
- Bảng báo lỗi ghi thêm tên lệnh và phiên bản add-in.
- Bộ kiểm trước khi đóng gói có thêm `src/ra_vba.py`: rà các lỗi Word từ chối biên dịch mà LibreOffice bỏ qua.

## 0.5.2, thử nghiệm, 29/12/2026

- Lần đầu có người mở ND30 trong Microsoft Word thật. Tab **Thể thức** và các nút hiện đủ, nhưng hộp thoại không nạp được, Word báo "The ActiveX Designer's Type Information does not match what was saved".
- **Sửa phần khai báo hộp thoại:** hai trường tham chiếu tới thư viện Microsoft Forms bị ghi ngược so với đặc tả MS-OVBA và so với file do Word lưu. Bỏ số phiên bản kiểu ghi sẵn cho hộp thoại trống.
- **Chưa thử lại trong Word thật**, nên chưa chắc bản này đã hết lỗi. Phần xử lý văn bản và các khung không đổi.
- Đối chiếu nhờ số liệu đo trên Word thật của dự án mã nguồn mở [pyOpenVBA](https://github.com/WilliamSmithEdward/pyOpenVBA) (giấy phép MIT). Không chép mã của dự án này.

## 0.5.1, thử nghiệm, 29/12/2026

- Có người báo cài xong **không thấy tab Thể thức**. Đã soi lại file add-in và chưa thấy lỗi giải thích được việc này, nên **nguyên nhân chưa được xác nhận**. Bản này xử lý khâu cài.
- Thêm `Cai-dat-ND30.cmd`: tự chép vào đúng thư mục Startup của Word, và báo khi chưa giải nén, Word còn chạy, máy không có Microsoft Word, Word dùng thư mục Startup riêng hoặc Word đang tắt một add-in.
- Hướng dẫn có thêm mục "Không thấy tab Thể thức".
- `ND30.dotm` và các khung không đổi so với 0.5.

## 0.5, thử nghiệm, 29/12/2026

- **Chuyển phông cũ:** đổi TCVN3 và VNI sang Unicode, giữ đậm, nghiêng, cỡ chữ. Làm cả đầu trang, chân trang và bảng.
- **Đổi số tự động:** biến số do Word tự đánh thành số gõ tay để nhận diện được.
- Hai lệnh trên không chạy khi văn bản đang theo dõi thay đổi, và tự trả lại như cũ nếu kết quả không như dự tính.
- Trang GitHub có hình động cho từng tính năng, dựng bằng `giao-dien/dung_hinh.py`.

## 0.4, thử nghiệm, 29/12/2026

- Thêm **Soát chính tả**, chạy offline: chữ sai luật ghép âm tiết, đặt sai chỗ dấu thanh, cụm hay nhầm, chữ lặp, dấu cách quanh dấu phẩy và hai chấm.
- Duyệt từng chữ: sửa một chỗ, sửa mọi chỗ, bỏ qua, hoặc thêm vào từ điển riêng trên máy.
- Luật và danh sách cụm tự lập, không dùng bộ từ điển nào có sẵn.
- Nhóm "Soát thể thức" trên tab đổi tên thành "Soát văn bản".

## 0.3, thử nghiệm, 29/12/2026

- Thêm nhóm **File cũ**: Nhận diện, Gắn loại, Dọn khoảng trắng, Nối dòng bị ngắt.
- Kiểm tra thêm lỗi trong lời văn: thiếu điểm đ), số Điều nhảy cóc, "Như trên" thừa, số ký hiệu, địa danh, dòng Lưu, học vị, ký thừa lệnh, bảng không lặp tiêu đề, số trang ở cuối trang.
- Điền Nơi nhận khi tạo văn bản và lưu nơi nhận hay dùng.
- Đọc số ra chữ.
- Khung riêng của đơn vị trong `ND30-khung/rieng`.
- **Sửa lỗi nặng:** Chuẩn hóa không còn đổi phông của chữ TCVN3, VNI và phông ký hiệu. Bản 0.2 đổi thẳng sang Times New Roman làm chữ bị vỡ.
- **Sửa lỗi:** lệnh hỏng giữa chừng không còn hoàn tác nhầm việc người dùng vừa làm.
- Dựng lại trang GitHub, gom tài liệu vào `docs/`.

## 0.2, thử nghiệm, 28/12/2026

- Add-in đầu tiên: Tạo văn bản, Kiểm tra, Chuẩn hóa, Thông tin đơn vị.

## 0.1, 28/12/2026

- Bộ quy tắc, 64 khung `.dotx`, thiết kế giao diện.
