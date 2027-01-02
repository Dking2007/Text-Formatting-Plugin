<p align="center">
  <a href="https://cdn.jsdelivr.net/gh/Dking2007/Text-Formatting-Plugin@b4adc6a/docs/video/nd30-gioi-thieu.mp4"><img src="docs/images/video.jpg" width="100%" alt="Bấm để xem video 46 giây: xử lý một công văn sai thể thức, gợi ý khi soạn, bộ chuẩn tự học và 64 khung"></a>
</p>
<p align="center"><sub>Bấm vào hình để xem video 46 giây, không có tiếng (hoặc <a href="docs/video/nd30-gioi-thieu.mp4">tải file</a>). Văn bản và hộp thoại chụp từ Word thật, dữ liệu là giả. Phần dựng có phóng to, ghép hộp thoại và đổi nền giấy sang trắng.</sub></p>

<h1 align="center">ND30</h1>

<p align="center">
  <b>Add-in Word mã nguồn mở để tạo, soát và chuẩn hóa văn bản hành chính, văn bản Đảng.</b><br>
  Theo Phụ lục I Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW. Chạy offline, không dùng AI, miễn phí.
</p>

<p align="center">
  <a href="LICENSE"><img alt="Giấy phép MIT" src="https://img.shields.io/github/license/Dking2007/Text-Formatting-Plugin?label=gi%E1%BA%A5y%20ph%C3%A9p"></a>
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/actions/workflows/ci.yml?query=branch%3Amain"><img alt="CI" src="https://github.com/Dking2007/Text-Formatting-Plugin/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="CHANGELOG.md"><img alt="Phiên bản 0.15.3 thử nghiệm" src="https://img.shields.io/badge/phi%C3%AAn%20b%E1%BA%A3n-0.15.3%20th%E1%BB%AD%20nghi%E1%BB%87m-B7791F"></a>
  <img alt="Word trên Windows" src="https://img.shields.io/badge/Word-Windows-1D4B8F">
</p>

<p align="center">
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/releases"><b>Tải về</b></a> ·
  <a href="src/README.md"><b>Cài và dùng</b></a> ·
  <a href="#tài-liệu"><b>Tài liệu</b></a> ·
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/issues"><b>Báo lỗi</b></a>
</p>

<table>
  <tr>
    <td align="center" width="25%"><b>1 nút</b><br><sub>xử lý trọn một văn bản, hoàn tác được cả lượt</sub></td>
    <td align="center" width="25%"><b>64 khung</b><br><sub>31 hành chính, 33 của Đảng</sub></td>
    <td align="center" width="25%"><b>0 dữ liệu gửi đi</b><br><sub>chạy hẳn trên máy, không dùng AI</sub></td>
    <td align="center" width="25%"><b>0 đồng</b><br><sub>mã nguồn mở, giấy phép MIT</sub></td>
  </tr>
</table>

> **Bản thử nghiệm.** Đã chạy đúng các bài thử trong Word thật, nhưng mới trên một máy và với văn bản giả. Hãy thử trên bản sao của văn bản, đừng dùng ngay cho văn bản sắp phát hành.

[Xem nhanh](#xem-nhanh) · [Bài toán](#bài-toán) · [Người dùng](#người-dùng) · [Tính năng](#tính-năng-chính) · [Cách làm việc](#cách-làm-việc) · [Công nghệ](#công-nghệ) ·
[Nguyên tắc](#nguyên-tắc-giữ-an-toàn) · [Cài đặt](#cài-đặt) · [Kiến trúc](#kiến-trúc) · [Kiểm thử](#kiểm-thử) ·
[Giới hạn](#giới-hạn) · [Tài liệu](#tài-liệu) · [Đóng góp](#đóng-góp) · [Giấy phép](#giấy-phép)

## Xem nhanh

### Một nút, xử lý xong cả văn bản

Bấm **Xử lý văn bản**: tool chuyển phông cũ, nhận diện từng thành phần, sửa chính tả, sửa thể thức rồi kiểm lại. Xong thì kể đã sửa gì và còn gì cần bạn quyết.

<img src="docs/images/xu-ly.gif" width="100%" alt="Hình động: công văn sai phông, sai trích yếu, điểm a rồi tới d; bấm Xử lý văn bản thì về đúng thể thức, hộp kết quả liệt kê các việc đã sửa">

### Soạn tới đâu, nhắc tới đó

Con trỏ ở phần nào thì hộp **Gợi ý khi soạn** nhắc cách soạn phần đó, kèm ví dụ. Gõ xong một đoạn, bấm Enter là thấy ngay chỗ sai của đoạn vừa gõ. Không bấm **Sửa** thì văn bản không bị đổi gì.

<img src="docs/images/goi-y.gif" width="100%" alt="Hình động: gõ một câu có chữ nghành và bổ xung cỡ 11, hộp Gợi ý khi soạn báo ba chỗ cần xem, bấm Sửa thì cả ba được sửa">

*Có từ bản 0.11.0.*

### Tự học quy tắc từ văn bản đúng

Chọn vài văn bản của cơ quan đã đúng ý. **Bộ chuẩn** đo cỡ chữ, lề, giãn dòng, người ký, nơi nhận rồi tự áp khi xử lý và khi tạo văn bản. Chỗ nào khác Nghị định 30 thì chờ bạn bật.

<img src="docs/images/bo-chuan.png" width="100%" alt="Bộ chuẩn học từ bốn công văn, bảng quy tắc cho biết quy tắc nào đang dùng, quy tắc nào khác luật">

Dùng được cả với **trang bìa báo cáo, đồ án**, là loại không theo Nghị định 30. Học từ vài bìa đúng, rồi bấm Xử lý văn bản ở bìa đang làm. Bộ học được gửi cho người khác bằng một file, hoặc lấy sẵn ở [kho bộ khung chung](bo-khung/README.md).

<img src="docs/images/trang-bia.png" width="100%" alt="Trang bìa sai cỡ chữ, căn lề và lề trang ở bên trái, sau khi bấm Xử lý văn bản ở bên phải">

*Trang bìa có từ bản 0.12.0.*

### Ảnh chụp thành văn bản

Bấm **Ảnh thành văn bản** trên tab Thể thức, khung mở bên phải trang. Chọn ảnh hoặc PDF scan. Tool đọc ngay trên máy, tự nắn ảnh cong, méo, giữ đúng bảng và tiêu đề hai cột. Dò lại từng dòng cạnh ảnh gốc, gõ vào chỗ viết tay, rồi bấm **Đưa vào Word**.

<img src="docs/images/anh-thanh-van-ban.png" width="70%" alt="Khung Ảnh thành văn bản trong Word: cột trái là ảnh từng dòng, cột giữa là chữ đọc được sửa ngay trong ô, cột phải nêu chữ và số cần xem kỹ">

*Nằm trong Word từ bản 0.13.0, có trong gói `ND30-day-du.zip`. Máy đọc vẫn nhầm vài từ mỗi trang, nên phải dò lại.*

### Cứu công văn cũ bị vỡ chữ

File gõ bằng `.VnTime` hay `VNI-Times` mở trên máy mới thành ký tự lạ. Chữ được đưa về Unicode, giữ đậm, nghiêng và cỡ chữ.

<img src="docs/images/phong-cu.gif" width="100%" alt="Hình động: công văn phông .VnTime bị vỡ chữ, bấm Chuyển phông cũ thì từng đoạn hiện lại đúng tiếng Việt">

<sub>Hình mô phỏng, dựng bằng <a href="giao-dien/dung_hinh.py">script</a> từ bảng mã của add-in.</sub>

### Soát chính tả và hộp công cụ

Soát chính tả không cần mạng. Hộp công cụ có 24 việc lặt vặt cho chữ, bảng, ảnh, trang. Lệnh nào cũng hoàn tác được.

<table>
  <tr>
    <td width="50%"><img src="docs/images/hop-moi.png" alt="Ảnh chụp trong Word: hộp Soát chính tả có 7 chữ nghi sai, hộp đó sau khi sửa hết, và hộp Kiểm tra với 24 lỗi định dạng"></td>
    <td width="50%"><img src="docs/images/hop-cong-cu.png" alt="Ảnh chụp trong Word: Hộp công cụ ở nhóm Chữ, nhóm Trang sau khi đánh số trang, và nhóm Bảng, ảnh"></td>
  </tr>
</table>

### Tạo văn bản từ 64 khung

<img src="giao-dien/tao-van-ban.jpg" width="100%" alt="Cửa sổ Tạo văn bản: chọn loại bên trái, điền thông tin ở giữa, xem vị trí trên trang ở bên phải">

## Bài toán

1. **Nhiều con số phải nhớ.** Lề trái 30 đến 35 mm, Quốc hiệu cỡ 12 đến 13, Nơi nhận cỡ 12 rồi 11. Sai một chỗ là bị trả lại.
2. **File cũ mỗi nơi một kiểu.** Thụt dòng bằng dấu cách, tách đoạn bằng dòng trống, chữ chép từ PDF bị ngắt dòng.
3. **Công cụ tự động dễ sửa quá tay.** Văn bản đã đúng vẫn bị đổi, hoặc mất chữ mà không ai biết.

## Người dùng

| Đối tượng | Nhu cầu | ND30 đáp ứng bằng |
|---|---|---|
| Văn thư, chuyên viên | Soạn nhanh, đúng ngay từ đầu | 64 khung có ô điền sẵn, thông tin đơn vị chỉ nhập một lần |
| Người soát văn bản | Biết sai ở đâu và quy định là bao nhiêu | Danh sách lỗi kèm số đang có và số quy định, bấm là tới chỗ sai |
| Người xử lý file cũ | Đưa về đúng thể thức mà không mất chữ | Chuyển phông cũ, nhận diện, dọn khoảng trắng, chuẩn hóa, so chữ sau mỗi lệnh |
| Đơn vị có mẫu riêng | Dùng mẫu của mình | Thả file `.dotx` vào [thư mục khung riêng](src/README.md#dùng) |

## Tính năng chính

| Nhóm trên tab | Nút | Làm gì |
|---|---|---|
| **1. Tạo** | Tạo văn bản | 31 khung hành chính và 33 khung của Đảng. Gõ "to trinh" vẫn ra "Tờ trình" |
| | Từ văn bản này | Nhân bản để soạn số mới, soạn công văn trả lời, soạn văn bản mới có sẵn căn cứ tới văn bản đang mở |
| | Từ văn bản này, Chèn viện dẫn từ file khác | Chọn file văn bản khác, tool đọc số, ngày, cơ quan, trích yếu rồi viết thành câu viện dẫn hoặc dòng Căn cứ |
| | Mẫu của tôi | Biến văn bản của cơ quan thành mẫu có ô điền, tạo hàng loạt từ Excel, lưu đoạn hay dùng |
| | Bộ chuẩn | Chọn vài văn bản đã đúng ý, tool đo và rút ra quy tắc cho loại văn bản đó, rồi tự áp khi Xử lý và khi Tạo văn bản. Chỗ khác Nghị định 30 thì chờ bạn bật |
| | Bộ chuẩn, Thêm trang bìa chuẩn | Học trang bìa từ vài file đúng, đặt tên và viết lời hướng dẫn cho từng phần (từ bản 0.12.0) |
| | Gợi ý khi soạn | Nhắc cách soạn theo vị trí con trỏ và báo lỗi của đoạn vừa gõ. Có ba chế độ: tự động, luôn bật, luôn tắt (từ bản 0.11.0) |
| **2. Xử lý** | **Xử lý văn bản** | Một nút làm hết: chấp nhận sửa đổi, chuyển phông cũ và chữ vỡ, nhận diện, về một phông, dọn khoảng trắng, sửa chính tả, sửa thể thức, kiểm lại. Xong thì kể đã sửa gì và còn gì cần bạn quyết. Hoàn tác được cả lượt |
| | Chỉ kiểm tra | Liệt kê lỗi mà không sửa, bấm từng mục để tới đúng chỗ |
| | Soát mâu thuẫn, nằm trong Chỉ kiểm tra | Báo số tiền lệch phần bằng chữ, ngày không có thật, thứ lệch ngày, dẫn tới Điều hoặc Phụ lục không có. Không tự sửa |
| | Soát số trong bảng, nằm trong Chỉ kiểm tra | Cộng lại dòng tổng, cột tổng, nhân lại số lượng với đơn giá, báo chỗ lệch |
| | Soát chính tả | Duyệt từng chữ nghi sai, chữ tool không chắc thì không tự sửa |
| | Soát cả thư mục | Kiểm mọi văn bản trong một thư mục, ghi ra một bảng lỗi chung, không sửa file nào |
| | So hai bản | Chỉ ra chữ, số, ngày nào đã đổi giữa bản dự thảo và bản trình ký, không sửa file nào |
| | Làm từng bước, Gắn loại | Chạy riêng từng bước, hoặc tự chọn loại cho đoạn tool không chắc |
| **3. Hoàn tất** | Kiểm trước khi gửi | Ghi chú, chữ ẩn, thông tin người soạn, chỗ tô sáng còn sót. Có nút chấp nhận sửa đổi và xuất PDF |
| **Công cụ** | Hộp công cụ | Chữ hoa, chữ thường, bảng, ảnh, trang ngang, mục lục, đọc số ra chữ |
| **Thiết lập** | Thông tin đơn vị | Hai bộ riêng cho hành chính và Đảng, chỉ lưu trên máy |
| | Trợ giúp | Hướng dẫn, và Kiểm tra bộ cài khi nghi tool bị lỗi |

Phần kiểm lời văn gồm: thiếu điểm đ), số Điều nhảy cóc, "Như trên" mà không có Kính gửi, thiếu số 0 ở ngày tháng,
ký hiệu công văn thừa `CV`, dòng Lưu, học vị trước tên người ký, ký thừa lệnh thiếu chức vụ, dấu kết thúc `./.`

## Cách làm việc

<img src="docs/images/quy-trinh.svg" width="100%" alt="Sơ đồ ba bước: Tạo văn bản, từ khung hoặc từ văn bản khác, có gợi ý khi soạn; Xử lý văn bản một nút gồm sáu bước; Hoàn tất gồm mục cần bạn quyết, kiểm trước khi gửi, xuất PDF. File cũ thì vào thẳng bước Xử lý">

Tờ giấy thu nhỏ trong cửa sổ Kiểm tra cho biết lỗi nằm ở đâu: đỏ là sai và sửa được, vàng là cần bạn quyết, phần lớn bấm một lần là sửa được.

## Công nghệ

ND30 không dùng AI và không gửi gì ra ngoài. Mỗi kết luận đều truy được về một luật cụ thể.

<img src="docs/images/luat-am-tiet.gif" width="100%" alt="Hình động: chữ nghành tách thành ngh, anh, huyền; ngh chỉ đứng trước e, ê, i nên sai và gợi ý ngành; đựơc sai chỗ đặt dấu; giám sát nhập khẩu được bỏ qua">

| Phần | Cách làm |
|---|---|
| Soát chính tả | Tách mỗi chữ thành phụ âm đầu, vần, thanh rồi tra bảng ghép âm. Thêm danh sách cụm hay nhầm, có xét chữ đứng sau |
| Chuyển phông cũ | Bảng TCVN3 khớp chuẩn TCVN 5712 trong `iconv`, bảng VNI khớp dữ liệu của bộ gõ Unikey. Chữ đã là Unicode thì chỉ đổi tên phông |
| Chữ vỡ | File đã bị đổi phông thì tên phông không còn nói gì, tool thử đọc theo từng bảng TCVN3, VNI, VPS, VISCII và lấy bảng ra nhiều tiếng Việt đúng luật nhất, ưu tiên bảng chính của cả văn bản. Dấu rời chép từ máy Mac hay Zalo được ghép lại |
| Nhận diện | Xét vị trí, cách viết và thứ tự các phần của văn bản hành chính. Không chắc thì hỏi |
| Kiểm tra | So từng con số với khoảng cho phép của Nghị định 30 hoặc Hướng dẫn 05, tùy loại văn bản |
| Đóng gói | File `.dotm` được tạo từ mã nguồn bằng Python, không cần Word |

## Nguyên tắc giữ an toàn

| Nguyên tắc | Cơ chế |
|---|---|
| Không làm mất chữ | Chép chữ trước mỗi lệnh sửa, so lại sau khi xong. Lệch thì tự hoàn tác và báo |
| Không sửa văn bản đã đúng | Chỉ sửa giá trị nằm ngoài khoảng cho phép. Lề trái 35 mm, cỡ 13 vẫn là đúng |
| Không đoán bừa | Không chắc thì để nguyên và đưa vào danh sách cần xem |
| Không kết luận thay người ký | Không bao giờ ghi "Đúng thể thức", chỉ ghi "Không thấy chỗ sai" |
| Không gửi dữ liệu đi đâu | Không có mã kết nối mạng. Nút Hướng dẫn chỉ mở trang này bằng trình duyệt |

## Cài đặt

Cần Word trên Windows.

1. Vào mục [Releases](https://github.com/Dking2007/Text-Formatting-Plugin/releases), tải một trong hai gói rồi giải nén hết ra một thư mục:
   - `ND30-day-du.zip`, khoảng 21 MB, có thêm phần đọc ảnh.
   - `ND30.zip`, khoảng 2 MB, không đọc được ảnh, các nút khác giống hệt.
2. Đóng Word, chạy `Cai-dat-ND30.cmd` trong thư mục đó và đọc các dòng nó báo.
3. Mở Microsoft Word. Tab **Thể thức** nằm sau tab Xem lại. [Không thấy tab?](src/README.md#không-thấy-tab-thể-thức)

Muốn gỡ: vào Cài đặt của Windows, mục Ứng dụng, tìm **ND30** rồi bấm Gỡ cài đặt. Mẫu bạn tự lưu được giữ lại. Chi tiết và việc nên thử lần đầu: [hướng dẫn cài và dùng](src/README.md). Không cần tắt phần mềm diệt virus hay hạ mức bảo mật của Word.

### Dùng với WPS

Add-in viết bằng VBA. Bản WPS Office 12.1.0.30319 đã thử không có bộ chạy VBA nên các nút bấm không dùng được. Bản WPS trả phí chưa thử.

Các khung thì mở được: giải nén `ND30.zip`, vào thư mục `ND30-khung`, mở khung cần dùng rồi điền vào các ô. Đã thử năm khung, vị trí các dòng khớp với Word ở ba khung có bản để so. Muốn kiểm tra hay sửa lỗi thì mở file đó bằng Word.

## Kiến trúc

<img src="docs/images/kien-truc.svg" width="100%" alt="Sơ đồ kiến trúc: quy tắc, mã add-in và giao diện là file chữ, script Python đóng gói thành ND30.zip gồm add-in, 64 khung và bộ cài, chạy hẳn trên máy người dùng">

Mỗi con số chỉ có một chỗ để sửa: bảng quy tắc trong add-in được sinh từ `khung/`. File `.dotm` đóng gói bằng Python,
không cần Word, mã nguồn là file chữ nên xem được từng thay đổi. Chi tiết: [thiết kế tool](docs/THIET-KE.md).

## Kiểm thử

```
pip install python-docx
python khung/kiem_tra.py       # 64 khung theo bộ quy tắc
python src/thu.py              # bộ đóng gói và luật chính tả
python thu-nghiem/tao.py       # sinh 7 văn bản giả có sẵn lỗi
```

| Đã kiểm ngày 30/12/2026 | Kết quả |
|---|---|
| 64 khung theo khoảng cho phép | Đạt |
| Nạp và biên dịch mã VBA bằng LibreOffice | Đạt |
| Nhận diện, dọn, kiểm tra, chuẩn hóa trên [5 văn bản giả](thu-nghiem/README.md), chạy với mô hình Word giả lập | Đạt |
| Soát chính tả: mã VBA cho kết quả giống bản Python trên hơn 1.200 dòng, có 4.000 chữ bị làm hỏng ngẫu nhiên | Đạt |
| Chuyển phông cũ: 252 dòng ở cả hai mã, và một văn bản có chữ đậm xen kẽ trên mô hình Word giả lập | Đạt |
| Báo oan trên tài liệu của dự án này, khoảng 13.000 chữ | 0, sau khi đã bỏ các cụm từng báo oan |
| Bộ cài: 5 tình huống trong môi trường giả | Đạt |
| Tab hiện trong Word thật | Đạt, bản 0.5.1 |
| Hộp thoại trong Word thật | Đạt, bản 0.5.4 |
| Tự kiểm trong Word thật, mã 0.15.3 | Đạt 24 nhóm chức năng và 64 khung |
| Khung đọc ảnh trong Word 64 bit: mở từ tab, đọc PDF 2 trang, đưa vào Word, xử lý thể thức, đóng Word | Đạt |
| 64 văn bản bị làm hỏng ngẫu nhiên phông, bảng mã, cỡ chữ, lề | Cả 64 về đúng từng chữ, bấm Xử lý lần hai không đổi gì thêm |
| Gợi ý khi soạn: gõ phím thật, bấm Sửa, đóng văn bản | Đạt. Xét một đoạn trong văn bản 32 trang mất trung bình 0,02 giây |
| Ảnh thành văn bản: 21 ảnh giả gồm công văn, quyết định, danh sách có bảng, đơn điền tay; chụp nghiêng, cong, méo trên mặt bàn, có dấu đỏ và chữ ký. PDF, TIFF nhiều trang, trang nằm ngang, file hỏng | Đạt |
| Bộ chuẩn: học từ văn bản mẫu, xuất, xóa rồi nhập lại | Đạt, bản 0.10.0. Chưa thử giữa hai máy |
| Trang bìa: học 5 bìa giả, xử lý bìa thứ sáu bị sai | Nhận đúng các dòng, chữ và màu chữ giữ nguyên. Chưa thử với bìa thật của trường nào |
| Gộp hai bộ khung học riêng | Ra đúng quy tắc như học tất cả một chỗ: 86 quy tắc của bìa, 72 của công văn |
| 15 kiểu trình bày của file cũ, 8 file lỗi, tạo hàng loạt từ Excel | Đạt, chi tiết từng bản ở [lịch sử thay đổi](CHANGELOG.md) |

## Giới hạn

- Ảnh thành văn bản: chỉ đọc chữ in. **Chữ viết tay không đọc được**, chỗ đó để “……” cho bạn gõ. Bảng không kẻ khung và sơ đồ chưa giữ được bố cục. Trên ảnh giả, từ sai chiếm khoảng 0 đến 5% với chữ in; chưa đo trên ảnh chụp thật. Hay nhầm dấu ở chữ in hoa, và có chỗ sai mà không được tô
- Bộ chuẩn: chỉ học những gì đo được (cỡ chữ, lề, thụt, giãn, cách đoạn, các phần có mặt, người ký và nơi nhận lặp lại), không hiểu nội dung. File chuẩn sai thì quy tắc cũng sai theo, nên xem lại bảng quy tắc. Số đo nằm trong registry của máy, muốn đưa sang máy khác thì bấm Xuất bộ khung. File bộ khung có tên cơ quan và địa danh; mẫu gửi kèm còn nguyên chữ cố định trong mẫu.
- Trang bìa: chỉ sửa phông, cỡ, đậm, nghiêng, căn, thụt và lề trang. Dòng trống, khung viền, cỡ ảnh, phần bị thiếu, tràn sang trang 2 thì chỉ báo. Không so vị trí dòng với đáy trang. Bìa làm bằng hộp chữ chưa đọc được.
- Gợi ý khi soạn: chỉ xét khi rời đoạn (Enter, mũi tên, bấm chuột), không xét từng chữ đang gõ.
- Mẫu của tôi: ô điền chỉ đặt được trong phần thân, chưa đặt được ở đầu trang, chân trang và hộp chữ. Chữ không chọn thành ô vẫn nằm trong mẫu, đọc lại trước khi gửi mẫu cho người khác. Tạo hàng loạt cần Excel cài trên máy, mỗi lần tối đa 1000 hàng.
- Mới thử trên một máy, Word 16.0 và Windows 11. Add-in không chạy trong WPS, chưa hỗ trợ Word trên Mac và Word trên web.
- Không kiểm được thẩm quyền ký, căn cứ pháp lý và nội dung. Người soạn tự chịu trách nhiệm.
- Đoạn đánh số tự động phải đổi thành số gõ tay thì mới kiểm được, bấm sửa trong hộp Kiểm tra. Mục lục và tham chiếu chéo trỏ tới số đó cần cập nhật lại.
- Chuyển phông cũ hỗ trợ TCVN3, VNI, VPS, VISCII và dấu rời, chưa hỗ trợ các mã khác.
- Soát chính tả chỉ thấy chữ viết sai luật và các cụm có trong danh sách. Chữ đúng luật nhưng dùng sai nghĩa ("bàn bạc" thành "bàn bạt") thì không thấy. Chữ không dấu và phần lớn tên riêng được bỏ qua.
- Khối đầu, khối ký xếp khác các kiểu đã thử thì tool để nguyên và báo, không đoán.

## Tài liệu

| Tài liệu | Dành cho |
|---|---|
| [Cài và dùng add-in](src/README.md) · [Khung văn bản](khung/README.md) | Người dùng |
| [Quy tắc chung](docs/QUY-TAC.md) · [29 loại hành chính](docs/QUY-TAC-TUNG-LOAI.md) · [Văn bản Đảng](docs/QUY-TAC-DANG.md) · [Nguồn](docs/NGUON.md) | Người cần tra quy định |
| [Thiết kế tool](docs/THIET-KE.md) · [Thiết kế giao diện](giao-dien/README.md) · [Văn bản giả để thử](thu-nghiem/README.md) | Người phát triển |
| [Khảo sát công cụ](docs/KHAO-SAT.md) · [Kênh video và 24 ca kiểm thử](docs/NGHIEN-CUU-VIDEO.md) | Người nghiên cứu |
| [Lịch sử thay đổi](CHANGELOG.md) · [Kế hoạch](docs/KE-HOACH.md) | Mọi người |

## Đóng góp

Cách giúp dễ nhất: cài thử, rồi [báo kết quả](https://github.com/Dking2007/Text-Formatting-Plugin/issues/new/choose) kèm phiên bản Word.
Muốn gửi mã hay sửa quy tắc: [CONTRIBUTING.md](CONTRIBUTING.md) · [SECURITY.md](SECURITY.md).

**Không gửi công văn thật hay dữ liệu nhạy cảm**, kể cả trong ảnh chụp.

## Giấy phép

[MIT](LICENSE): được dùng, sửa và chia sẻ tự do, miễn là giữ ghi chú bản quyền. Mã, luật chính tả, khung và hình đều tự làm. ND30 không chứa mã, mẫu hay hình ảnh của phần mềm khác, và không liên quan tới sản phẩm thương mại nào.
