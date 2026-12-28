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
  <a href="CHANGELOG.md"><img alt="Phiên bản 0.4 thử nghiệm" src="https://img.shields.io/badge/phi%C3%AAn%20b%E1%BA%A3n-0.4%20th%E1%BB%AD%20nghi%E1%BB%87m-B7791F"></a>
  <img alt="Word trên Windows" src="https://img.shields.io/badge/Word-Windows-1D4B8F">
</p>

<p align="center">
  <a href="phat-hanh/ND30.zip"><b>Tải về</b></a> ·
  <a href="src/README.md"><b>Cài và dùng</b></a> ·
  <a href="#tài-liệu"><b>Tài liệu</b></a> ·
  <a href="https://github.com/Dking2007/Text-Formatting-Plugin/issues"><b>Báo lỗi</b></a>
</p>

<table>
  <tr>
    <td width="50%"><img src="giao-dien/kiem-tra.jpg" alt="Cửa sổ Kiểm tra: tờ giấy thu nhỏ có ô đỏ và vàng, danh sách lỗi bên dưới"></td>
    <td width="50%"><img src="giao-dien/tao-van-ban.jpg" alt="Cửa sổ Tạo văn bản: chọn loại, điền thông tin, xem vị trí trên trang"></td>
  </tr>
</table>
<p align="center"><sub>Ảnh chụp từ <a href="giao-dien/README.md">bản mẫu giao diện</a>, chưa phải từ Word.</sub></p>

> **Bản thử nghiệm, chưa được mở bằng Word thật.** Hãy thử trên bản sao của văn bản, đừng dùng ngay cho văn bản sắp phát hành.

[Bài toán](#bài-toán) · [Người dùng](#người-dùng) · [Tính năng](#tính-năng-chính) · [Cách làm việc](#cách-làm-việc) ·
[Nguyên tắc](#nguyên-tắc-giữ-an-toàn) · [Cài đặt](#cài-đặt) · [Kiến trúc](#kiến-trúc) · [Kiểm thử](#kiểm-thử) ·
[Giới hạn](#giới-hạn) · [Tài liệu](#tài-liệu) · [Đóng góp](#đóng-góp) · [Giấy phép](#giấy-phép)

## Bài toán

1. **Nhiều con số phải nhớ.** Lề trái 30 đến 35 mm, Quốc hiệu cỡ 12 đến 13, Nơi nhận cỡ 12 rồi 11. Sai một chỗ là bị trả lại.
2. **File cũ mỗi nơi một kiểu.** Thụt dòng bằng dấu cách, tách đoạn bằng dòng trống, chữ chép từ PDF bị ngắt dòng.
3. **Công cụ tự động dễ sửa quá tay.** Văn bản đã đúng vẫn bị đổi, hoặc mất chữ mà không ai biết.

## Người dùng

| Đối tượng | Nhu cầu | ND30 đáp ứng bằng |
|---|---|---|
| Văn thư, chuyên viên | Soạn nhanh, đúng ngay từ đầu | 64 khung có ô điền sẵn, thông tin đơn vị chỉ nhập một lần |
| Người soát văn bản | Biết sai ở đâu và quy định là bao nhiêu | Danh sách lỗi kèm số đang có và số quy định, bấm là tới chỗ sai |
| Người xử lý file cũ | Đưa về đúng thể thức mà không mất chữ | Nhận diện, dọn khoảng trắng, chuẩn hóa, so chữ sau mỗi lệnh |
| Đơn vị có mẫu riêng | Dùng mẫu của mình | Thả file `.dotx` vào thư mục `ND30-khung/rieng` |

## Tính năng chính

| Nhóm trên tab | Nút | Làm gì |
|---|---|---|
| **1. Tạo mới** | Tạo văn bản | 31 khung hành chính và 33 khung của Đảng. Gõ "to trinh" vẫn ra "Tờ trình". Có 6 nút tắt |
| **1. File cũ** | Nhận diện | Tìm Quốc hiệu, số ký hiệu, Điều, khối ký, nơi nhận. Chỗ không chắc thì báo, không đoán |
| | Gắn loại | Tự chọn loại cho đoạn mà tool không chắc |
| | Dọn khoảng trắng | Xóa dấu cách thụt dòng, dấu cách đôi, dòng trống thừa |
| | Nối dòng bị ngắt | Ghép các dòng chép từ PDF thành một đoạn |
| **2. Soát văn bản** | Kiểm tra | Khổ giấy, lề, phông, cỡ, căn lề, giãn dòng và lỗi trong lời văn. Chỉ đọc, không sửa |
| | Chuẩn hóa | Sửa lỗi định dạng, giữ nguyên chữ. Một lần Ctrl+Z là hoàn tác |
| | Soát chính tả | Chữ sai luật tiếng Việt, cụm hay nhầm, chữ lặp, dấu cách quanh dấu câu. Bạn duyệt từng chữ |
| **Tiện ích** | Đọc số ra chữ | `1.250.000 đồng` thêm `(Bằng chữ: Một triệu hai trăm năm mươi nghìn đồng)` |
| | Thông tin đơn vị | Hai bộ riêng cho hành chính và Đảng, chỉ lưu trên máy |

Phần kiểm lời văn gồm: thiếu điểm đ), số Điều nhảy cóc, "Như trên" mà không có Kính gửi, thiếu số 0 ở ngày tháng,
ký hiệu công văn thừa `CV`, dòng Lưu, học vị trước tên người ký, ký thừa lệnh thiếu chức vụ, dấu kết thúc `./.`

## Cách làm việc

```mermaid
flowchart LR
    A[Văn bản mới] --> T[Tạo văn bản] --> S[Điền nội dung] --> K
    B[File cũ] --> N[Nhận diện] --> D[Dọn khoảng trắng] --> K[Kiểm tra]
    K -->|sai định dạng| C[Chuẩn hóa] --> K
    K -->|hết lỗi định dạng| CT[Soát chính tả]
    K -->|cần xem lại| X[Người soạn tự sửa] --> K
```

Tờ giấy thu nhỏ trong cửa sổ Kiểm tra cho biết lỗi nằm ở đâu: đỏ là sai và sửa được, vàng là cần người xem.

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

1. Tải [ND30.zip](phat-hanh/ND30.zip), giải nén và đóng Word.
2. Nhấn `Windows + R`, dán `%APPDATA%\Microsoft\Word\Startup` rồi Enter.
3. Chép `ND30.dotm` và thư mục `ND30-khung` vào đó, mở lại Word. Tab **Thể thức** nằm sau tab Xem lại.

Cách gỡ và việc nên thử lần đầu: [hướng dẫn cài và dùng](src/README.md). Không cần tắt phần mềm diệt virus hay hạ mức bảo mật của Word.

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
python thu-nghiem/tao.py       # sinh 6 văn bản giả có sẵn lỗi
```

| Đã kiểm ngày 29/12/2026 | Kết quả |
|---|---|
| 64 khung theo khoảng cho phép | Đạt |
| Nạp và biên dịch mã VBA bằng LibreOffice | Đạt |
| Nhận diện, dọn, kiểm tra, chuẩn hóa trên [5 văn bản giả](thu-nghiem/README.md), chạy với mô hình Word giả lập | Đạt |
| Soát chính tả: mã VBA cho kết quả giống bản Python trên hơn 1.200 dòng, có 4.000 chữ bị làm hỏng ngẫu nhiên | Đạt |
| Báo oan trên tài liệu của dự án này, khoảng 13.000 chữ | 0, sau khi đã bỏ các cụm từng báo oan |
| Mở bằng Word, hộp thoại, Ctrl+Z | **Chưa thử** |

## Giới hạn

- Chưa được mở bằng Word thật. Chưa hỗ trợ WPS, Word trên Mac và Word trên web.
- Không kiểm được thẩm quyền ký, căn cứ pháp lý và nội dung. Người soạn tự chịu trách nhiệm.
- Đoạn đánh số tự động của Word chưa được nhận diện, vì đổi style sẽ làm mất số. Tool chỉ báo.
- Phông cũ TCVN3, VNI chỉ được cảnh báo, chưa chuyển mã.
- Soát chính tả chỉ thấy chữ viết sai luật và các cụm có trong danh sách. Chữ đúng luật nhưng dùng sai nghĩa ("bàn bạc" thành "bàn bạt") thì không thấy. Chữ không dấu và phần lớn tên riêng được bỏ qua.
- Chưa đo tốc độ trên văn bản dài.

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

[MIT](LICENSE): được dùng, sửa và chia sẻ tự do, miễn là giữ ghi chú bản quyền. Mã tự viết từ đầu, không chép từ công cụ khác.
