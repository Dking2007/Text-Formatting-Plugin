<p align="center">
  <img src="docs/images/banner.svg" width="100%" alt="ND30, add-in Word soạn và soát văn bản hành chính theo Nghị định 30 và văn bản Đảng">
</p>

<h1 align="center">ND30</h1>

<p align="center">
  <b>Add-in Word mã nguồn mở để tạo, kiểm tra và chuẩn hóa thể thức văn bản hành chính.</b><br>
  Theo Phụ lục I Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW. Chạy offline, không dùng AI, miễn phí.
</p>

<p align="center">
  <a href="LICENSE"><img alt="Giấy phép MIT" src="https://img.shields.io/github/license/Dking2007/Text-Formatting-Plugin?label=gi%E1%BA%A5y%20ph%C3%A9p"></a>
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/actions/workflows/ci.yml?query=branch%3Amain"><img alt="CI" src="https://github.com/Dking2007/Text-Formatting-Plugin/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="CHANGELOG.md"><img alt="Phiên bản 0.10.0 thử nghiệm" src="https://img.shields.io/badge/phi%C3%AAn%20b%E1%BA%A3n-0.10.0%20th%E1%BB%AD%20nghi%E1%BB%87m-B7791F"></a>
  <img alt="Word trên Windows" src="https://img.shields.io/badge/Word-Windows-1D4B8F">
</p>

<p align="center">
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/releases"><b>Tải về</b></a> ·
  <a href="src/README.md"><b>Cài và dùng</b></a> ·
  <a href="#tài-liệu"><b>Tài liệu</b></a> ·
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/issues"><b>Báo lỗi</b></a>
</p>

<p align="center"><img src="docs/images/kiem-tra.gif" width="100%" alt="Hình động: bấm Nhận diện, tool gọi tên từng thành phần của công văn; bấm Kiểm tra thấy 3 chỗ sai và 1 chỗ cần xem; bấm sửa thì định dạng về đúng, chữ không đổi"></p>
<p align="center"><sub>Hình trên trang này là <b>mô phỏng</b>, dựng bằng <a href="giao-dien/dung_hinh.py">script</a> từ luật và bảng mã của add-in, chưa quay từ Word.</sub></p>

> **Bản thử nghiệm.** Đã chạy đúng các bài thử trong Word thật, nhưng mới trên một máy và với văn bản giả. Hãy thử trên bản sao của văn bản, đừng dùng ngay cho văn bản sắp phát hành.

[Xem nhanh](#xem-nhanh) · [Bài toán](#bài-toán) · [Người dùng](#người-dùng) · [Tính năng](#tính-năng-chính) · [Cách làm việc](#cách-làm-việc) · [Công nghệ](#công-nghệ) ·
[Nguyên tắc](#nguyên-tắc-giữ-an-toàn) · [Cài đặt](#cài-đặt) · [Kiến trúc](#kiến-trúc) · [Kiểm thử](#kiểm-thử) ·
[Giới hạn](#giới-hạn) · [Tài liệu](#tài-liệu) · [Đóng góp](#đóng-góp) · [Giấy phép](#giấy-phép)

## Xem nhanh

### Cứu công văn cũ bị vỡ chữ

File gõ bằng `.VnTime` hay `VNI-Times` mở trên máy mới thành ký tự lạ. Bấm **Chuyển phông cũ**: chữ về Unicode, giữ đậm, nghiêng và cỡ chữ.

<img src="docs/images/phong-cu.gif" width="100%" alt="Hình động: công văn phông .VnTime bị vỡ chữ, bấm Chuyển phông cũ thì từng đoạn hiện lại đúng tiếng Việt">

### Hộp công cụ cho việc lặt vặt

24 công cụ cho chữ, bảng, ảnh, trang và file cũ. Bấm một công cụ để đọc ghi chú, bấm **Làm ngay** để chạy, **Hoàn tác** để trả lại.

<img src="docs/images/hop-cong-cu.png" width="100%" alt="Ảnh chụp trong Word: Hộp công cụ ở nhóm Chữ, nhóm Trang sau khi đánh số trang, và nhóm Bảng, ảnh">

### Soát chính tả không cần mạng

Bấm **Tự sửa chính tả** để sửa một lượt mọi chữ có gợi ý chắc, hoặc mở **Soát chính tả** để duyệt từng chữ. Ctrl+Z một lần là trả lại.

<img src="docs/images/hop-moi.png" width="100%" alt="Ảnh chụp trong Word: hộp Soát chính tả có 7 chữ nghi sai, hộp đó sau khi sửa hết, và hộp Kiểm tra với 24 lỗi định dạng">

Hình động dưới đây mô phỏng cách duyệt từng chữ, giao diện là của bản cũ.

<img src="docs/images/chinh-ta.gif" width="100%" alt="Hình động: cửa sổ Soát chính tả liệt kê 7 chữ nghi sai, lần lượt sửa nghành, đựơc, xử dụng tới khi không còn chữ nào">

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
| **2. Xử lý** | **Xử lý văn bản** | Một nút làm hết: chấp nhận sửa đổi, chuyển phông cũ và chữ vỡ, nhận diện, về một phông, dọn khoảng trắng, sửa chính tả, sửa thể thức, kiểm lại. Xong thì kể đã sửa gì và còn gì cần bạn quyết. Hoàn tác được cả lượt |
| | Chỉ kiểm tra | Liệt kê lỗi mà không sửa, bấm từng mục để tới đúng chỗ |
| | Soát chính tả | Duyệt từng chữ nghi sai, chữ tool không chắc thì không tự sửa |
| | Làm từng bước, Gắn loại | Chạy riêng từng bước, hoặc tự chọn loại cho đoạn tool không chắc |
| **3. Hoàn tất** | Kiểm trước khi gửi | Ghi chú, chữ ẩn, thông tin người soạn, chỗ tô sáng còn sót. Có nút chấp nhận sửa đổi và xuất PDF |
| **Công cụ** | Hộp công cụ | Chữ hoa, chữ thường, bảng, ảnh, trang ngang, mục lục, đọc số ra chữ |
| **Thiết lập** | Thông tin đơn vị | Hai bộ riêng cho hành chính và Đảng, chỉ lưu trên máy |
| | Trợ giúp | Hướng dẫn, và Kiểm tra bộ cài khi nghi tool bị lỗi |

Phần kiểm lời văn gồm: thiếu điểm đ), số Điều nhảy cóc, "Như trên" mà không có Kính gửi, thiếu số 0 ở ngày tháng,
ký hiệu công văn thừa `CV`, dòng Lưu, học vị trước tên người ký, ký thừa lệnh thiếu chức vụ, dấu kết thúc `./.`

## Cách làm việc

```mermaid
flowchart LR
    A[Văn bản mới] --> T[Tạo văn bản] --> S[Điền nội dung] --> X
    C[Văn bản khác] -->|nhân bản, trả lời, căn cứ| S
    B[File cũ, file lỗi] --> X[Xử lý văn bản]
    X -->|còn mục cần quyết| Q[Người soạn chọn trong danh sách] --> G
    X -->|sạch| G[Kiểm trước khi gửi] --> P[Xuất PDF]
```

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

1. Tải `ND30.zip` ở mục [Releases](https://github.com/Dking2007/Text-Formatting-Plugin/releases) rồi giải nén hết ra một thư mục.
2. Đóng Word, chạy `Cai-dat-ND30.cmd` trong thư mục đó và đọc các dòng nó báo.
3. Mở Microsoft Word. Tab **Thể thức** nằm sau tab Xem lại. [Không thấy tab?](src/README.md#không-thấy-tab-thể-thức)

Cách gỡ và việc nên thử lần đầu: [hướng dẫn cài và dùng](src/README.md). Không cần tắt phần mềm diệt virus hay hạ mức bảo mật của Word.

### Dùng với WPS

Add-in viết bằng VBA. Bản WPS Office 12.1.0.30319 đã thử không có bộ chạy VBA nên các nút bấm không dùng được. Bản WPS trả phí chưa thử.

Các khung thì mở được: giải nén `ND30.zip`, vào thư mục `ND30-khung`, mở khung cần dùng rồi điền vào các ô. Đã thử năm khung, vị trí các dòng khớp với Word ở ba khung có bản để so. Muốn kiểm tra hay sửa lỗi thì mở file đó bằng Word.

## Kiến trúc

```mermaid
flowchart TB
    Q[Bộ quy tắc<br>docs/QUY-TAC] --> K1[khung/kiem_tra.py<br>khoảng cho phép]
    K2[khung/tao_khung.py<br>giá trị mặc định] --> X[64 khung .dotx]
    K1 --> G[src/dong_goi.py]
    K2 --> G
    V[src/*.bas<br>mã VBA] --> G
    G --> Z[ND30.zip]
    X --> Z
```

Mỗi con số chỉ có một chỗ để sửa: bảng quy tắc trong add-in được sinh từ `khung/`. File `.dotm` đóng gói bằng Python,
không cần Word, mã nguồn là file chữ nên xem được từng thay đổi. Chi tiết: [thiết kế tool](docs/THIET-KE.md).

## Kiểm thử

```
pip install python-docx
python khung/kiem_tra.py       # 64 khung theo bộ quy tắc
python src/thu.py              # bộ đóng gói và luật chính tả
python thu-nghiem/tao.py       # sinh 7 văn bản giả có sẵn lỗi
```

| Đã kiểm ngày 29/12/2026 | Kết quả |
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
| Tạo, sửa văn bản và Ctrl+Z trong Word thật | Đạt. Bản 0.10.0: chạy lại đủ các bài của bản 0.8.1, thêm phép thử học quy tắc từ văn bản chuẩn và xuất, xóa, nhập lại bộ khung. Bản 0.8.1: chạy lại đủ các bài của bản 0.8.0, thêm phép thử bấm Xử lý hai lần trên 64 văn bản hỏng, lần hai không đổi gì. Bản 0.8.0: tự kiểm 17 nhóm và 64 khung, 64 văn bản bị làm hỏng ngẫu nhiên phông, bảng mã, cỡ chữ, lề đều về đúng từng chữ, văn bản 32 trang xử lý trong 37 giây. Bản 0.7.2: tự kiểm 14 nhóm và 64 khung, 15 kiểu trình bày của file cũ, 8 file lỗi. Bản 0.7.1: tự kiểm 14 nhóm và 64 khung, 15 kiểu trình bày của file cũ, file dồn đủ lỗi, văn bản 32 trang. Bản 0.7.0: tự kiểm 14 nhóm và 64 khung, 27 văn bản lưu thành mẫu rồi tạo lại đúng từng chữ, tạo loạt từ Excel. Bản 0.6.5: 15 kiểu trình bày của file cũ. Bản 0.6.4: chín kiểu trình bày của file cũ, có văn bản dài 454 đoạn. Bản 0.6.3: 13 nhóm chức năng, 64 khung, sửa lỗi trên 7 file mẫu, so ảnh với mẫu của Nghị định 30. Bản 0.6.1: 24 công cụ trên hai file mẫu của Hộp công cụ. Bản 0.5.8: sửa chính tả trên file mẫu. Bản 0.5.7: chuẩn hóa các file mẫu |

## Giới hạn

- Bộ chuẩn: chỉ học những gì đo được (cỡ chữ, lề, thụt, giãn, cách đoạn, các phần có mặt, người ký và nơi nhận lặp lại), không hiểu nội dung. File chuẩn sai thì quy tắc cũng sai theo, nên xem lại bảng quy tắc. Số đo nằm trong registry của máy, muốn đưa sang máy khác thì bấm Xuất bộ khung. File bộ khung có tên cơ quan và địa danh; mẫu gửi kèm còn nguyên chữ cố định trong mẫu.
- Mẫu của tôi: ô điền chỉ đặt được trong phần thân, chưa đặt được ở đầu trang, chân trang và hộp chữ. Chữ không chọn thành ô vẫn nằm trong mẫu, đọc lại trước khi gửi mẫu cho người khác. Tạo hàng loạt cần Excel cài trên máy, mỗi lần tối đa 1000 hàng.
- Mới thử trên một máy, Word 16.0 và Windows 11. Add-in không chạy trong WPS, chưa hỗ trợ Word trên Mac và Word trên web.
- Không kiểm được thẩm quyền ký, căn cứ pháp lý và nội dung. Người soạn tự chịu trách nhiệm.
- Đoạn đánh số tự động phải đổi thành số gõ tay thì mới kiểm được, bấm sửa trong hộp Kiểm tra. Mục lục và tham chiếu chéo trỏ tới số đó cần cập nhật lại.
- Chuyển phông cũ chỉ hỗ trợ TCVN3 (`.Vn...`) và VNI (`VNI-...`), chưa hỗ trợ VPS, VISCII và các mã khác.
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
