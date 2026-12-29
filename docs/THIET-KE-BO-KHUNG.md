# Thiết kế: bộ khung chia sẻ được

Bản nháp ngày 29/12/2026, chưa viết mã.

**Mục tiêu:** một người dạy tool cách trình bày của đơn vị mình một lần, xuất ra một file, người khác nhập vào là dùng được. Áp dụng cho cả giấy tờ ngoài Nghị định 30, bắt đầu từ trang bìa. Chạy offline, không dùng AI.

## 1. Đang có gì, thiếu gì

Phần "Bộ chuẩn" (0.9.0, đang làm) đã đo các văn bản đúng và rút ra quy tắc. Thiết kế này nối tiếp phần đó, không làm lại.

| Việc | Hiện tại | Cần thêm |
|---|---|---|
| Rút quy tắc từ nhiều file | Có, `HocLuat.bas` | Dùng lại |
| Bật, tắt, đổi số từng quy tắc | Có, bảng luật trong `HopBo.bas` | Dùng lại |
| Gửi quy tắc sang máy khác | Chưa, số đo nằm trong registry | Xuất và nhập (đợt 1) |
| Gửi file mẫu | Có, Xuất cả bộ trong Mẫu của tôi | Gói chung với quy tắc (đợt 1) |
| Giấy tờ ngoài hai hệ hành chính và Đảng | Chưa, `HocTep` bỏ qua file không rõ hệ hoặc loại | Hệ riêng, thành phần tự đặt tên (đợt 3) |
| Gợi ý ngay lúc đang soạn | Chưa, phải bấm nút mới kiểm | Theo dõi đoạn vừa gõ (đợt 2) |
| Gộp kết quả của nhiều người | Chưa | Đợt 4 |
| Kho bộ khung công khai | Chưa | Đợt 4 |

## 2. Người dùng làm gì

**Người tổng hợp**

1. Chọn các văn bản đã trình bày đúng. Nên có từ 5 file; ít hơn thì tool vẫn đo nhưng báo là ít căn cứ.
2. Với giấy tờ mới như trang bìa: mở một file, bấm vào từng dòng và đặt tên thành phần. Chỉ làm một lần.
3. Xem bảng quy tắc, quyết những chỗ các file không giống nhau.
4. Bấm **Xuất bộ khung**, xem danh sách những gì sẽ nằm trong file, rồi lưu.

**Người nhận**

1. Bấm **Nhập bộ khung**, chọn file.
2. Xem tóm tắt: tên bộ, đơn vị, phiên bản, số mẫu, số quy tắc, chỗ nào khác Nghị định 30.
3. Bấm **Thêm**. Từ đó tạo, kiểm tra, xử lý và gợi ý khi soạn đúng loại đó thì theo bộ khung.

## 3. File bộ khung

Một file `.docx`, cùng cách với Xuất cả bộ đang có: dữ liệu nằm trong phần XML ẩn, trang giấy chỉ ghi cách dùng. Gửi qua email, Zalo hay USB đều được, và add-in không cần thư viện ngoài để đọc.

| Phần | Nội dung |
|---|---|
| Thông tin | Tên bộ, đơn vị, phiên bản của bộ, ngày, phiên bản định dạng, nguồn quy định nếu có |
| Mẫu | Các file mẫu có ô điền |
| Thành phần | Tên hiện, thứ tự, bắt buộc hay không, dấu hiệu nhận ra, lời hướng dẫn và ví dụ |
| Quy tắc | Các dòng `khóa=giá trị` như Bộ chuẩn đang dùng, kèm trạng thái bật hoặc tắt |

Ví dụ quy tắc: `le.trai=35`, `TenDeTai.co=20`, `TenDeTai.dam=1`.

**Không tự đưa vào file:** tên file gốc, tên người ký, nơi nhận, nội dung văn bản. Bộ chuẩn trên máy có giữ tên file, người ký và nơi nhận, nên lúc xuất phải lọc bỏ. Người tổng hợp muốn kèm người ký hoặc nơi nhận thì tự đánh dấu.

File mẫu thì khác: chữ không chọn thành ô điền vẫn còn trong mẫu. Trước khi lưu, tool hiện lại phần chữ này để người tổng hợp đọc.

**Khi nhập, tool phải:**

- từ chối file có macro, như Mẫu của tôi đang làm;
- chỉ nhận những khóa nó biết và số nằm trong khoảng hợp lý, bỏ phần còn lại và báo đã bỏ gì;
- báo cần cập nhật add-in nếu định dạng file mới hơn;
- hỏi thay hay giữ cả hai nếu trùng tên bộ, không tự ghi đè;
- giữ quy tắc khác Nghị định 30 ở trạng thái chờ bật, kể cả khi người gửi đã bật.

## 4. Giấy tờ ngoài Nghị định 30

Thêm hệ thứ ba, mã `KHAC`. Mã dài bốn chữ như `ND30` và `DANG`, vì mã nguồn đang tách tên style theo độ dài này. Thành phần do người dùng đặt tên, ví dụ style `KHAC TenDeTai`.

Hệ `KHAC` không bị xét theo Nghị định 30. Quy tắc duy nhất là quy tắc của bộ khung.

**Nhận ra thành phần trong file mới, theo thứ tự:**

1. Đã có style của bộ khung: lấy luôn.
2. Chữ cố định giống mẫu, ví dụ "BÁO CÁO TỐT NGHIỆP" hoặc "Giảng viên hướng dẫn:".
3. Nằm giữa hai dòng đã nhận ra, đúng thứ tự và cùng cách căn.
4. Vẫn không chắc: để người dùng chọn, không đoán.

**Chọn đúng bộ:** tool chỉ đề xuất khi khớp đủ các thành phần bắt buộc. Có từ hai bộ cùng khớp thì hỏi.

## 5. Mẫu đầu tiên: trang bìa

| Thành phần | Bắt buộc | Đo gì |
|---|---|---|
| Cơ quan chủ quản | Không | Cỡ, đậm, căn |
| Đơn vị | Có | Cỡ, đậm, căn |
| Logo | Không | Rộng, cao, căn |
| Loại tài liệu | Có | Cỡ, đậm, căn, khoảng cách trên |
| Tên đề tài | Có | Cỡ, đậm, căn, khoảng cách trên |
| Người thực hiện, người hướng dẫn | Không | Cỡ, căn, thụt |
| Nơi và năm | Có | Cỡ, căn, vị trí so với đáy trang |
| Khung viền trang | Không | Kiểu, độ dày, khoảng cách |

Thứ tự thành phần khác nhau giữa các trường, nên thứ tự nằm trong bộ khung, không viết cứng trong mã. Số liệu ở [NGHIEN-CUU-BO-KHUNG.md](NGHIEN-CUU-BO-KHUNG.md).

Các điểm khó cần xử lý:

- **Dòng trống:** nhiều bìa đẩy chữ xuống bằng phím Enter. Có trường quy định hẳn bằng số dòng trống, nên tool giữ nguyên cách của bộ khung: đếm dòng trống hoặc đo khoảng cách đoạn, không tự đổi cách này sang cách kia.
- **Hai cột:** người hướng dẫn và người thực hiện có thể nằm cạnh nhau bằng bảng hoặc tab.
- **Một dòng nhiều kiểu chữ:** tên đậm, mã số thường. Không ép cả dòng về một kiểu.
- **Tên đề tài dài:** quy tắc cỡ chữ cho phép một khoảng, không chỉ một số.
- **Bìa chính và bìa phụ:** là hai mẫu trong cùng một bộ.
- **Hộp chữ:** bìa làm bằng hộp chữ thì đợt 3 chỉ báo là chưa hỗ trợ, không sửa.
- **Trang bìa nằm chung file với bài:** chỉ xét trang đầu, và chỉ đổi lề khi bìa nằm ở một phần (section) riêng.

## 6. Gợi ý khi đang soạn

Người dùng mở khung có sẵn và soạn như bình thường. Con trỏ nằm ở đâu thì tool nhắc cách soạn chỗ đó, làm sai thì báo ngay. Văn bản hành chính, văn bản Đảng và bộ khung riêng của đơn vị dùng chung cơ chế này, chỉ khác bộ quy tắc.

**Người dùng thấy gì:** một hộp nhỏ nổi cạnh trang giấy, bật tắt bằng nút **Gợi ý khi soạn** trên tab Thể thức. Hộp có ba phần (cách bật tắt ở cuối mục này):

| Phần | Ví dụ khi con trỏ ở dòng trích yếu |
|---|---|
| Đang ở đâu | Trích yếu nội dung |
| Cách soạn | Tóm tắt ngắn nội dung chính. Chữ đứng, đậm, cỡ 13 đến 14, căn giữa. Kèm một ví dụ |
| Chỗ sai | "Cỡ chữ đang là 12, cần 13 đến 14", với nút **Sửa** và **Bỏ qua** |

**Lời hướng dẫn lấy từ đâu**

- Phần số (cỡ, đậm, căn, lề): tự viết ra từ quy tắc đang áp dụng, nên đổi quy tắc thì lời nhắc đổi theo.
- Phần cách viết và ví dụ: hệ hành chính và Đảng có sẵn, soạn từ `QUY-TAC.md` và `QUY-TAC-DANG.md`. Bộ khung riêng thì người tổng hợp gõ cho từng thành phần, không gõ thì chỉ hiện phần số. Lời này nằm trong file bộ khung, nên gửi đi là người nhận có luôn.

**Khi nào báo**

- Chỉ xét đoạn vừa soạn xong, tức là lúc con trỏ rời sang đoạn khác. Đang gõ dở thì không báo.
- Cả văn bản, như thiếu thành phần hay thứ tự khối, vẫn để nút Chỉ kiểm tra làm.
- Chỗ chắc chắn sai thì ghi "Sai". Chỗ tùy trường hợp thì ghi "Gợi ý".
- Bấm Bỏ qua thì không nhắc lại lỗi đó ở đoạn đó cho tới khi đóng văn bản.
- Không tự sửa. Bấm Sửa thì đi qua đúng đường sửa đang có: so chữ, lệch thì hoàn tác, Ctrl+Z một lần là về như cũ.
- Không tô màu hay gắn ghi chú vào văn bản, để dấu của tool không lọt vào bản gửi đi.

**Cách làm và giới hạn của Word**

- Bắt sự kiện [`WindowSelectionChange`](https://learn.microsoft.com/office/vba/api/word.application.windowselectionchange), xảy ra khi vùng chọn thay đổi. Tài liệu không nói rõ sự kiện này có xảy ra sau mỗi chữ gõ hay không, nên phải thử trong Word trước khi viết phần còn lại.
- Vì vậy đây là nhắc theo đoạn, không phải gạch chân từng chữ như soát lỗi của Word.
- Hộp là cửa sổ nổi. VBA không tạo được khung gắn cố định bên cạnh trang như các add-in viết bằng công nghệ khác.
- Phải tách phần kiểm một đoạn ra khỏi `KiemTraVanBan`, vì hiện hàm này xét cả văn bản. Hai nơi dùng chung một hàm để không báo khác nhau.
- Mức cần đạt: xét một đoạn dưới 0,1 giây, đo trên file 32 trang. Không đạt thì tự giảm số lần xét, không để người dùng gõ bị khựng.
- Tạm ngừng khi add-in đang chạy lệnh khác. Word mà ngắt macro vì lỗi thì phần theo dõi mất, nên mỗi lần bấm nút trên tab phải nối lại.

**Nút bật tắt linh hoạt**

Bấm thẳng vào nút là bật hoặc tắt cho văn bản đang mở, nút sáng khi đang bật. Mũi tên bên cạnh mở ba chế độ chung:

| Chế độ | Tool làm gì |
|---|---|
| Tự động (mặc định) | Bật với văn bản tạo từ khung hoặc khớp một bộ khung, tắt với file khác |
| Luôn bật | Bật với mọi văn bản tool nhận ra được loại |
| Luôn tắt | Chỉ bật khi người dùng tự bấm |

- Chế độ chung được nhớ cho lần mở Word sau. Lựa chọn cho từng văn bản được ưu tiên hơn, và chỉ giữ tới khi đóng văn bản, để không ghi gì vào file.
- Đóng hộp bằng dấu X cũng là tắt cho văn bản đó, hộp không tự hiện lại.
- Đang tắt thì không xét đoạn nào, nên không làm chậm Word.

## 7. Văn bản nội bộ và văn bản mật

- Tool không gửi gì qua mạng. Việc chuyển file là do người dùng.
- Không dùng văn bản mật để lấy mẫu trên máy không được phép xử lý loại đó. Nên dựng văn bản giả có cùng cách trình bày.
- Cách trình bày nội bộ cũng có thể là thông tin hạn chế. Đơn vị quân đội, công an cần hỏi người phụ trách trước khi xuất hoặc gửi bộ khung.
- Tool không phát hiện được văn bản mật, nên màn hình xuất phải nhắc điều này.

## 8. Đóng góp lên repo

Thư mục `bo-khung/`, mỗi bộ gồm file bộ khung và một trang giới thiệu. Chỉ nhận bộ khung:

- dựa trên quy định công khai, có đường dẫn tới nguồn;
- dùng dữ liệu giả, không có tên người thật;
- không kèm logo, con dấu hay mẫu có bản quyền của bên khác;
- qua được bước kiểm tự động: đúng định dạng, không macro, không khóa lạ.

Đóng góp qua Pull Request để có người xem trước. Repo không nhận bộ khung nội bộ của cơ quan.

## 9. Thứ tự làm

| Đợt | Làm gì | Xong khi |
|---|---|---|
| 1 | Xuất và nhập Bộ chuẩn kèm mẫu | Xuất, xóa trên máy, nhập lại thì ra đúng quy tắc cũ. File xuất không chứa tên file gốc, người ký, nơi nhận. File hỏng, file có macro và khóa lạ đều bị chặn |
| 2 | Gợi ý khi soạn, cho hệ hành chính, Đảng và Bộ chuẩn | Lỗi báo khi soạn trùng với lỗi của nút Chỉ kiểm tra trên cùng đoạn. Đạt mức 0,1 giây. Bật rồi soạn mà không bấm Sửa thì văn bản không bị đổi gì |
| 3 | Hệ `KHAC`, đặt tên thành phần, trang bìa, lời hướng dẫn riêng | Học từ 5 bìa giả, nhận đúng thành phần ở bìa thứ 6, sửa xong không mất chữ nào. Văn bản hành chính và Đảng vẫn cho kết quả như trước. Gợi ý khi soạn chạy được với bìa |
| 4 | Gộp số đo từ nhiều người, thư mục `bo-khung/` | Gộp hai file đo ra cùng quy tắc như khi học tất cả trên một máy |

Đợt 1 đã có trong bản 0.10.0, đợt 2 trong bản 0.11.0. Đợt 3 và 4 đã làm xong mã, phát hành trong bản 0.12.0.

Khác với thiết kế ban đầu:

- Không so vị trí của dòng với đáy trang, vì phụ thuộc phông và máy in. Thay bằng số dòng trống phía trên, và chỉ báo chứ không sửa.
- Bìa chính và bìa phụ dùng chung một bộ. Phần chỉ có ở bìa phụ thì không bắt buộc.
- Không học màu chữ. Màu, chữ hoa kiểu Word và giãn chữ trên bìa được giữ nguyên.

**Chưa làm:** đồng bộ qua mạng, tài khoản, chữ ký số cho bộ khung, học từ PDF hoặc ảnh chụp.

## 10. Đã chốt ngày 29/12/2026

1. **Trang bìa đầu tiên:** báo cáo, đồ án của sinh viên, vì dễ có mẫu công khai để thử.
2. **Người nhận sửa được bộ khung**, nhưng tool ghi rõ là đã khác bản gốc.
3. **Gợi ý khi soạn:** nút linh hoạt, mặc định là Tự động.
