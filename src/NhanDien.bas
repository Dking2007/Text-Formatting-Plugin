Option Explicit
' Đoán loại của từng đoạn trong file cũ rồi gắn style của khung. Không chắc thì để nguyên và báo.
' Gắn loại giữ lại phông, cỡ, căn lề, giãn dòng đang có: sai chỗ nào thì để Kiểm tra chỉ ra.
Private Const TRON As Long = 9999999
Private pha As Long          ' 0 phần đầu, 1 lời văn, 2 khối ký và nơi nhận, 3 phía sau
Private truoc As String      ' loại của đoạn có chữ ngay trước
Private coLenh As Boolean    ' có dòng QUYẾT ĐỊNH: hoặc QUYẾT NGHỊ:
Private trongKy As Boolean   ' vừa qua dòng trống trong khối ký
Private coQH As Boolean      ' văn bản có Quốc hiệu hoặc tiêu đề Đảng, nên có khối đầu
Private cotNhan As Long      ' cột đang chứa Nơi nhận

Private Function Gon(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(s, vbCr, ""), Chr$(7), ""), vbTab, " "), ChrW(160), " ")
    s = Trim$(Replace(s, Chr$(11), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Gon = s
End Function

' Khóa so mẫu: "Nơi nhận :" cũng là Nơi nhận:, "TL GIÁM ĐỐC" cũng là TL. GIÁM ĐỐC
Private Function KhoaDong(ByVal t As String) As String
    Dim k As String, x As Variant
    k = Replace(Replace(KhongDau(t), " /", "/"), "/ ", "/")
    For Each x In Array(":", ";", ",", ".")
        k = Replace(k, " " & x, x)
    Next
    For Each x In Array("tl", "tm", "kt", "tuq")
        If Left$(k, Len(x) + 1) = x & " " And LaHoa(t) Then k = x & "." & Mid$(k, Len(x) + 1)
    Next
    KhoaDong = k
End Function

Private Function LaHoa(ByVal t As String) As Boolean
    LaHoa = (UCase$(t) = t) And (LCase$(t) <> t)
End Function

' Một trong các từ mở đầu, cách nhau bằng dấu |
Private Function MoDauLa(ByVal l As String, ByVal ds As String) As Boolean
    Dim x As Variant
    For Each x In Split(ds, "|")
        If l = x Or Left$(l, Len(x) + 1) = x & " " Then MoDauLa = True
    Next
End Function

' Tên cơ quan nhận theo từ mở đầu, viết hoa hay thường đều được. So có dấu, vì "bộ" khác "bổ nhiệm", "sở" khác "số".
Public Function LaTenCoQuan(ByVal t As String) As Boolean
    Dim l As String
    l = LCase$(Gon(t))
    If l = "" Or Len(l) > 120 Or InStr(1, l, ":", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, ".;,", Right$(l, 1), vbBinaryCompare) > 0 Then Exit Function
    If MoDauLa(l, "ban hành|hội nghị|hội thảo|hội thi|phòng chống|phòng, chống|phòng cháy|trường hợp|vụ việc|vụ án|đoàn viên|viện trợ|viện dẫn|văn phòng phẩm|trạm thu phí|khoa học|khoa mục") Then Exit Function
    LaTenCoQuan = MoDauLa(l, "ubnd|ủy ban|uỷ ban|hđnd|hội đồng|chính phủ|bộ|sở|phòng|ban|cục|chi cục|tổng cục|vụ|thanh tra|văn phòng|công an|quân khu|sư đoàn|trung đoàn|tòa án|toà án|viện|kho bạc|bảo hiểm|chi nhánh|ngân hàng") _
        Or MoDauLa(l, "trường|đại học|học viện|khoa|trung tâm|bệnh viện|trạm|công ty|tổng công ty|tập đoàn|xí nghiệp|nhà máy|doanh nghiệp|hợp tác xã|quỹ|báo|tạp chí|đài") _
        Or MoDauLa(l, "tỉnh ủy|tỉnh uỷ|thành ủy|thành uỷ|huyện ủy|huyện uỷ|quận ủy|quận uỷ|đảng ủy|đảng uỷ|đảng bộ|chi bộ|đoàn|hội|hiệp hội|liên hiệp|liên đoàn|công đoàn|mặt trận")
End Function

' Dòng quyền hạn, chức vụ của người ký. So có dấu, vì "trưởng phòng" khác tên người "Trương Phong".
Public Function LaChucVu(ByVal t As String) As Boolean
    Dim l As String, k As String
    l = LCase$(Gon(t))
    k = KhongDau(l)
    If l = "" Or Len(l) > 120 Then Exit Function
    If k Like "tm.*" Or k Like "kt.*" Or k Like "tl.*" Or k Like "tuq.*" Or k Like "q. *" Or k Like "t/m*" Or k Like "k/t*" Or k Like "t/l*" Or MoDauLa(k, "tm|kt|tl|tuq") Then
        LaChucVu = True
        Exit Function
    End If
    If Left$(l, 4) = "phó " Then l = Mid$(l, 5)
    LaChucVu = MoDauLa(l, "giám đốc|tổng giám đốc|chủ tịch|chủ nhiệm|hiệu trưởng|viện trưởng|bộ trưởng|thứ trưởng|cục trưởng|tổng cục trưởng|chi cục trưởng|vụ trưởng|thủ trưởng|thủ tướng|thống đốc|chánh án|chánh văn phòng|chánh thanh tra|tổng thanh tra") _
        Or MoDauLa(l, "trưởng phòng|trưởng ban|trưởng khoa|trưởng trạm|trưởng đoàn|trưởng bộ môn|trưởng công an|tổ trưởng|đội trưởng|tổng biên tập|kế toán trưởng|bí thư|tổng thư ký|thư ký|chủ tọa|chủ toạ|chủ trì|người ghi biên bản|người lập|đại diện bên")
End Function

Private Function LaChuKy(ByVal t As String) As Boolean
    LaChuKy = LaHoa(t) Or LaChucVu(t)
End Function

Public Function ChiGom(ByVal s As String, ByVal cho As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If InStr(1, cho, Mid$(s, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next
    ChiGom = (s <> "")
End Function

' Số đứng đầu đề mục: "1. Mục đích" -> "1", "III: Phương hướng" -> "III". Người gõ hay dùng 1- 2) I/ thay cho dấu chấm.
Public Function DauMuc(ByVal t As String) As String
    Dim i As Long, c As String
    i = 1
    Do While InStr(1, "0123456789IVXL", Mid$(t & "*", i, 1), vbBinaryCompare) > 0
        i = i + 1
    Loop
    If i < 2 Or i > 6 Then Exit Function
    c = Mid$(t & "  ", i, 1)
    If c = "." Then
        DauMuc = Left$(t, i - 1)
    ElseIf InStr(1, ")/:-" & ChrW(8211), c, vbBinaryCompare) > 0 And Mid$(t & "  ", i + 1, 1) = " " And Not (t Like "###*") Then
        DauMuc = Left$(t, i - 1)
    End If
End Function

Public Sub BatDauDoan(ByVal lenh As Boolean)
    pha = 0: truoc = "": coLenh = lenh: cotNhan = 0: trongKy = False
End Sub

Public Sub GhiNhan(ByVal loai As String, ByVal cot As Long)
    Select Case loai
        Case "", "-": Exit Sub
        Case "NoiNhan": pha = 2: cotNhan = cot
        Case "ChucVu", "QuyenHan": pha = 2
        Case "NoiDung", "Dieu", "Chuong", "MucLaMa", "KhoanTieuDe", "LenhBanHanh": If pha = 0 Then pha = 1
    End Select
    truoc = loai
End Sub

' Trả về tên loại, "" là không chắc, "-" là bỏ qua (dòng trống, bảng số liệu). cot = 0 là ngoài bảng.
Public Function DoanLoai(ByVal chu As String, ByVal he As String, ByVal cot As Long, ByVal giua As Boolean, ByVal dam As Boolean) As String
    Dim t As String, k As String
    t = Gon(chu)
    k = KhoaDong(t)
    If k = "" Then
        DoanLoai = "-"
        trongKy = True
        Exit Function
    ElseIf cot = 0 And InStr(Trim$(Replace(Replace(chu, vbCr, ""), vbTab, "   ")), "    ") > 0 Then
        ' Khoảng trắng dài ở giữa dòng là hai cột căn bằng dấu cách: không đoán
        If k Like "noi nhan*" Then pha = 3
    ElseIf ChiGom(k, "-_=*. " & ChrW(8211) & ChrW(8212)) Then
        DoanLoai = "-"
        If he = "DANG" And pha = 0 Then
            If k = "*" Then DoanLoai = "DauSao"
            If truoc = "TrichYeu" Or truoc = "TenLoai" Then DoanLoai = "NamGach"
        End If
    ElseIf pha = 0 Then
        DoanLoai = PhanDau(t, k, he, cot, giua, dam)
    ElseIf pha = 1 Then
        DoanLoai = PhanThan(t, k, he, cot, giua, dam)
    ElseIf pha = 2 Then
        DoanLoai = PhanCuoi(t, k, he, cot)
    End If
    trongKy = False
End Function

Private Function PhanDau(ByVal t As String, ByVal k As String, ByVal he As String, ByVal cot As Long, _
        ByVal giua As Boolean, ByVal dam As Boolean) As String
    Dim kq As String
    If k = "cong hoa xa hoi chu nghia viet nam" Or (he = "DANG" And k = "dang cong san viet nam") Then
        kq = "QuocHieu"
    ElseIf k = "noi nhan:" Or k = "noi nhan" Then
        kq = "NoiNhan"       ' thân văn bản căn giữa hết thì chưa thấy lời văn đã tới khối ký
    ElseIf InStr(k, "cong hoa xa hoi chu nghia viet nam") > 0 Then
        kq = ""       ' hai cột căn bằng dấu cách
    ElseIf cot = 0 And (k Like "?*doc lap*tu do*hanh phuc*" Or (k Like "so*/*ngay*thang*nam*" And Len(k) < 120)) Then
        kq = ""       ' hai cột căn bằng tab
    ElseIf k Like "doc lap*tu do*hanh phuc*" And Len(k) < 45 Then
        kq = IIf(he = "ND30", "TieuNgu", "")
    ElseIf (k Like "so:*/*" Or k Like "so #*/*" Or k Like "so -*/*" Or k Like "so.*/*") And Len(k) < 45 _
            And (truoc <> "TrichYeuCongVan" Or k Like "so:*") Then       ' trich yeu xuong dong o "so 30/2020/ND-CP ngay ..."
        kq = "SoKyHieu"
    ElseIf k Like "v/v*" And Len(k) < 300 Then
        kq = IIf(truoc = "TenLoai", "TrichYeu", "TrichYeuCongVan")
    ElseIf k Like "*ngay*thang*nam*" And Len(k) < 60 And Not (k Like "can cu*") And Not (k Like "so[: ]*") And Not (k Like "*:*") _
            And truoc <> "TenLoai" And truoc <> "TrichYeu" And truoc <> "NamGach" Then       ' "Hôm nay, ngày ..." của biên bản là lời văn
        kq = "DiaDanh"
    ElseIf k Like "kinh gui*" Then
        kq = "KinhGui"
    ElseIf k Like "kinh trinh*" And he = "DANG" Then
        kq = "KinhTrinh"
    ElseIf cot > 0 Then
        If truoc = "TrichYeuCongVan" And cot = 1 Then
            kq = "TrichYeuCongVan"
        ElseIf truoc = "SoKyHieu" And cot = 1 And k Like "ve viec *" Then       ' công văn của Đảng
            kq = "TrichYeuCongVan"
        ElseIf cot = 1 And (LaHoa(t) Or (coQH And (truoc = "" Or truoc = "CoQuanBanHanh") And (LaTenCoQuan(t) Or (truoc = "CoQuanBanHanh" And Len(k) < 60 And Not (k Like "*[:;.()]*"))))) Then
            kq = "CoQuanBanHanh"       ' gõ chữ thường vẫn là tên cơ quan, nhờ chỗ đứng và từ mở đầu
        End If
    ElseIf (truoc = "KinhGui" Or truoc = "KinhTrinh" Or truoc = "KinhGuiMuc") And k Like "[-+] *" Then
        kq = "KinhGuiMuc"
    ElseIf coLenh And (k = "quyet dinh:" Or k = "quyet nghi:" Or (k = "quyet dinh" And truoc = "CanCu")) Then
        kq = "LenhBanHanh"
    ElseIf (LaHoa(t) Or (coQH And InStr(1, ",QuocHieu,TieuNgu,DiaDanh,SoKyHieu,CoQuanBanHanh,", "," & truoc & ",", vbBinaryCompare) > 0)) _
            And InStr(1, TenCacLoai(), "," & k & ",", vbBinaryCompare) > 0 Then
        kq = "TenLoai"
    ElseIf k Like "chuong *" And Len(k) < 13 Then       ' căn giữa ngay dưới trích yếu
        kq = "Chuong"
    ElseIf k Like "(kem theo*" Then
        kq = "KemTheo"
    ElseIf coLenh And (k Like "can cu *" Or k Like "theo de nghi *" Or k Like "xet de nghi *" Or k Like "[-+] can cu *" Or k Like "[-+] theo de nghi *" Or k Like "[-+] xet de nghi *") Then
        kq = "CanCu"
    ElseIf (k Like "can cu *;" Or k Like "- can cu *;" Or (truoc = "CanCu" And k Like "can cu *.")) And InStr(1, ",TenLoai,TrichYeu,CanCu,", "," & truoc & ",", vbBinaryCompare) > 0 Then
        kq = "CanCu"       ' hợp đồng, kế hoạch không có dòng QUYẾT ĐỊNH: nhưng căn cứ vẫn mỗi dòng một dấu chấm phẩy
    ElseIf giua And LaHoa(t) And coLenh And truoc = "TrichYeu" And he = "ND30" Then
        kq = "ThamQuyen"
    ElseIf coLenh And he = "ND30" And (truoc = "TrichYeu" Or truoc = "TenLoai" Or truoc = "ThamQuyen") And (LaChucVu(t) Or LaTenCoQuan(t)) And Not (k Like "*[.;:]") Then
        kq = "ThamQuyen"       ' dòng cuối của trích yếu cũng có thể mở đầu bằng tên cơ quan: TimTieuDe xét lại theo dòng sau
    ElseIf truoc = "TenLoai" And Not LaHoa(t) And Len(k) < 300 And MoDauLa(k, "ve|ve viec|ban hanh|phe duyet|quy dinh|bo nhiem|thanh lap|sua doi|bai bo|cong nhan|ket qua|tong ket|so ket|cong tac|to chuc|trien khai|kiem tra|tinh hinh|thuc hien") Then
        kq = "TrichYeu"
    ElseIf truoc = "TenLoai" And LaHoa(t) And Len(k) > 15 And Len(k) < 300 And DauMuc(t) = "" And Not (k Like "*[:;]") And Not (k Like "phan *") And Not (k Like "muc *") Then
        kq = "TrichYeu"       ' trích yếu viết hoa hết, căn lề nào cũng vậy
    ElseIf giua And Not LaHoa(t) And (truoc = "TenLoai" Or truoc = "TrichYeu") Then
        kq = "TrichYeu"
    Else
        kq = PhanThan(t, k, he, cot, giua, dam)
        ' Dòng ngắn lạ ở khối đầu: để người dùng gắn, chứ coi là lời văn thì mọi thành phần phía sau bị nhận sai theo
        If kq = "NoiDung" And coQH And Len(k) < 80 And Not (k Like "*[.;:]") And Not (k Like "#*") And Not (k Like "dieu #*") Then
            If InStr(1, ",,QuocHieu,TieuNgu,DiaDanh,SoKyHieu,CoQuanBanHanh," & IIf(coLenh, "TenLoai,TrichYeu,ThamQuyen,", ""), "," & truoc & ",", vbBinaryCompare) > 0 Then kq = ""
        End If
    End If
    PhanDau = kq
End Function

Private Function PhanThan(ByVal t As String, ByVal k As String, ByVal he As String, ByVal cot As Long, _
        ByVal giua As Boolean, ByVal dam As Boolean) As String
    Dim m As String, kq As String
    m = DauMuc(t)
    If k = "noi nhan:" Or k = "noi nhan" Then
        kq = "NoiNhan"
    ElseIf k Like "noi nhan:*" Then
        pha = 3       ' Nơi nhận và chức vụ chung một dòng: hai cột căn bằng dấu cách, không đoán tiếp
    ElseIf cot > 0 Then
        kq = "-"
        If (LaHoa(t) Or k Like "tm.*" Or k Like "kt.*" Or k Like "tl.*" Or k Like "tuq.*" Or k Like "nguoi ghi bien ban*" Or k = "dai dien ben a" Or k = "dai dien ben b") And (k Like "tm.*" Or k Like "kt.*" Or k Like "tl.*" Or k Like "tuq.*" Or k Like "t/m*" Or k Like "k/t*" Or k Like "t/l*" Or k = "thu ky" Or k = "chu toa" Or k = "chu tri" _
                Or k Like "nguoi ghi bien ban*" Or k Like "chu tri hoi *" Or k Like "chu tri cuoc hop*" Or k Like "dai dien ben *") Then
            pha = 2
            kq = PhanCuoi(t, k, he, cot)
        End If
    ElseIf coLenh And (k = "quyet dinh:" Or k = "quyet nghi:") Then
        kq = "LenhBanHanh"
    ElseIf k Like "phu luc*" And giua Then
        pha = 3
    ElseIf k Like "chuong *" And Len(k) < 13 Then
        kq = "Chuong"
    ElseIf truoc = "Chuong" Then
        kq = IIf(LaHoa(t), "TenChuong", "")
    ElseIf k Like "dieu #*" And Not (k Like "*[.;:]") And Len(k) < 200 Then
        kq = IIf(dam, "Dieu", "NoiDung")   ' chưa đậm thì TimTieuDe xét tiếp theo dòng bên dưới
    ElseIf ChiGom(m, "IVXL") And m <> "" Then
        kq = IIf(LaHoa(t) Or (Len(k) < 150 And Not (k Like "*[.;:]")), "MucLaMa", "")       ' gõ chữ thường thì Kiểm tra viết hoa
    ElseIf ChiGom(m, "0123456789") And (dam Or giua) And Len(k) < 200 And (Mid$(t, Len(m) + 1, 1) = "." Or Not (k Like "*[.;:]")) Then
        kq = IIf(giua And k Like "*[.;:]", "NoiDung", "KhoanTieuDe")
    ElseIf giua And InStr(1, "-+*" & ChrW(8226) & ChrW(8211), Left$(k, 1), vbBinaryCompare) > 0 And Mid$(k, 2, 2) Like " [a-z]" Then
        kq = "NoiDung"         ' dòng liệt kê bị căn giữa
    ElseIf giua Then
        kq = IIf(Not LaHoa(t) And ((Len(k) > 60 And k Like "*[.;:]") Or k Like "?* nhu sau:"), "NoiDung", "")       ' câu dài có dấu cuối câu là lời văn bị căn giữa
    Else
        kq = "NoiDung"
    End If
    PhanThan = kq
End Function

Private Function PhanCuoi(ByVal t As String, ByVal k As String, ByVal he As String, ByVal cot As Long) As String
    Dim kq As String
    If k = "noi nhan:" Or k = "noi nhan" Then
        kq = "NoiNhan"
    ElseIf cot = 0 Then
        If cotNhan = 0 And (truoc = "NoiNhan" Or truoc = "NoiNhanMuc") And k Like "- *" Then kq = "NoiNhanMuc" Else pha = 3
    ElseIf cot = cotNhan Then
        kq = "NoiNhanMuc"
    ElseIf k Like "(*" Then
        kq = "-"
    ElseIf LaHoa(t) And trongKy And truoc = "ChucVu" And Not LaChucVu(t) Then
        kq = "HoTen"       ' tên viết hoa toàn bộ, nằm dưới khoảng trống để ký
    ElseIf LaChuKy(t) Then
        kq = "ChucVu"
        If he = "DANG" And (k Like "t/m*" Or k Like "k/t*" Or k Like "t/l*" Or k Like "thua lenh*") Then kq = "QuyenHan"
    Else
        kq = "HoTen"
    End If
    PhanCuoi = kq
End Function

' ---------- Áp vào văn bản ----------
Public Function HeTheoChu(doc As Document) As String
    Dim x As Variant, k As String
    HeTheoChu = HeCua(doc)
    If HeTheoChu <> "" Then Exit Function
    HeTheoChu = "ND30"
    For Each x In Split(Replace(doc.Content.Text, Chr$(7), ""), vbCr)
        k = KhongDau(Gon(x))
        If InStr(k, "cong hoa xa hoi chu nghia viet nam") > 0 Then Exit Function
        If k = "dang cong san viet nam" Then
            HeTheoChu = "DANG"
            Exit Function
        End If
    Next
End Function

Private Function CoLenhBanHanh(doc As Document) As Boolean
    Dim x As Variant, k As String
    k = KhongDau(Left$(Gon(doc.Content.Text), 1500))
    coQH = InStr(1, k, "cong hoa xa hoi chu nghia viet nam", vbBinaryCompare) > 0 Or InStr(1, k, "dang cong san viet nam", vbBinaryCompare) > 0
    For Each x In Split(Replace(doc.Content.Text, Chr$(7), ""), vbCr)
        If Len(x) < 20 Then
            k = KhoaDong(Gon(x))
            If k = "quyet dinh:" Or k = "quyet nghi:" Then CoLenhBanHanh = True
        End If
    Next
End Function

' Trả về lý do nếu không làm được. n là số đoạn đã gắn.
Public Function NhanDienVanBan(doc As Document, n As Long) As String
    Dim p As Paragraph, he As String, loai As String, cot As Long, s As String, loi As String, dai As Long, ma As Double, theo As Boolean, hetKy As Long, soLieu As Boolean
    Dim dsDoan As New Collection, dsLoai As New Collection, coQuan As New Collection
    If LaBia(doc) Then
        NhanDienVanBan = NhanDienBia(doc, n)
        Exit Function
    End If
    MoDau doc, "Nhận diện file cũ"
    On Error GoTo Hong
    s = ChiChu(TatCaChu(doc))
    ' tắt theo dõi trong lúc dựng bảng, để nguyên thì chữ cũ còn lại thành bản xóa nằm lẫn trong bảng
    theo = doc.TrackRevisions
    If theo Then doc.TrackRevisions = False
    DungBangDau doc
    TachDongDau doc
    DungBangKy doc
    If theo Then doc.TrackRevisions = True
    If daDoi Then
        loi = ChiChu(TatCaChu(doc))
        If Len(loi) <> Len(s) Or TongMa(loi) <> TongMa(s) Then Err.Raise 1000, , "Khối đầu văn bản có trường hoặc ký tự ẩn."
        loi = ""
    End If
    s = TatCaChu(doc)
    dai = Len(s)
    ma = TongMa(s)
    he = HeTheoChu(doc)
    BatDauDoan CoLenhBanHanh(doc)
    For Each p In DoanVan(doc)
        cot = 0
        If p.Range.Information(wdWithInTable) Then cot = p.Range.Information(wdStartOfRangeColumnNumber)
        s = CStr(p.Style)
        soLieu = False                 ' bảng kẻ khung nằm sau bảng chữ ký là bảng kèm theo, không phải nơi nhận hay người ký
        If hetKy > 0 And cot > 0 Then
            If p.Range.Start >= hetKy Then soLieu = (p.Range.Tables(1).Borders.Enable <> 0)
        End If
        If Left$(s, 5) = he & " " Then
            GhiNhan Mid$(s, 6), cot
            If cot = 0 And Mid$(s, 6) = "NoiDung" Then      ' lần trước chưa nhận ra tiêu đề khoản thì lần này xét lại
                dsDoan.Add p
                dsLoai.Add "NoiDung"
            End If
        ElseIf p.Range.ListFormat.ListType = 0 And Not (UCase$(s) Like "TOC*") And Not soLieu Then
            ' Đoạn đánh số tự động: đổi style làm mất số, nên để người dùng tự gắn
            loai = DoanLoai(p.Range.Text, he, cot, p.Alignment = wdAlignParagraphCenter, p.Range.Font.Bold = True)
            GhiNhan loai, cot
            If loai = "CoQuanBanHanh" Then
                coQuan.Add p
            ElseIf loai <> "" And loai <> "-" Then
                dsDoan.Add p
                dsLoai.Add loai
            End If
        End If
        If hetKy = 0 And cot > 0 And pha = 2 Then hetKy = p.Range.Tables(1).Range.End
    Next
    XepCoQuan coQuan, dsDoan, dsLoai
    TimTieuDe he, dsDoan, dsLoai
    n = dsDoan.Count
    GanDanhSach doc, he, dsDoan, dsLoai
    NhanDienVanBan = KetThucThay(doc, "", dai, ma)
    Exit Function
Hong:
    loi = Err.Description
    If theo Then doc.TrackRevisions = True
    NhanDienVanBan = KetThucThay(doc, loi, -1)
End Function

' "1. Rà soát hồ sơ" không đậm vẫn là tiêu đề khoản: đứng riêng một dòng, không có dấu cuối câu, dưới nó là điểm hoặc lời văn
' Xong thì bỏ khỏi danh sách những đoạn đã mang đúng loại.
Private Sub TimTieuDe(ByVal he As String, dsDoan As Collection, dsLoai As Collection)
    Dim p As Paragraph, x As Variant, loai() As String, s As String, i As Long, tren As Boolean, cho As Boolean, dieu As Boolean, coChuong As Boolean, kqDoan As New Collection, kqLoai As New Collection
    If dsDoan.Count = 0 Then Exit Sub
    ReDim loai(1 To dsDoan.Count)
    For Each x In dsLoai
        i = i + 1
        loai(i) = x
    Next
    i = 0
    For Each p In dsDoan
        i = i + 1
        s = ChuTrong(p.Range.Text)
        If loai(i) = "Chuong" Then coChuong = True
        If i > 1 Then
            If loai(i) = "ThamQuyen" And loai(i - 1) = "ThamQuyen" And Not tren Then loai(i - 1) = "TrichYeu"
        End If
        tren = LaHoa(s)
        If dieu And i > 1 Then
            If Not KhongDau(Left$(s, 9)) Like "dieu #*" And loai(i) <> "NoiNhan" Then loai(i - 1) = "Dieu"
        End If
        dieu = loai(i) = "NoiDung" And (coChuong Or Not coLenh) And KhongDau(Left$(s, 9)) Like "dieu #*" And Len(s) < 200 And Not s Like "*[.;:,/!?]"
        If cho And loai(i) = "NoiDung" And Not s Like "#*" Then loai(i - 1) = "KhoanTieuDe"
        cho = he = "ND30" And loai(i) = "NoiDung" And (s Like "#.[!0-9]*" Or s Like "##.[!0-9]*" Or s Like "#[-)/:] *" Or s Like "##[-)/:] *") And Len(s) < 120 And Not s Like "*[.;:,/!?]"
    Next
    i = 0
    For Each p In dsDoan
        i = i + 1
        If CStr(p.Style) <> he & " " & loai(i) Then
            kqDoan.Add p
            kqLoai.Add loai(i)
        End If
    Next
    Set dsDoan = kqDoan
    Set dsLoai = kqLoai
End Sub

Private Function ChiChu(ByVal s As String) As String
    ChiChu = Replace(Replace(Replace(Replace(Replace(Replace(s, " ", ""), vbTab, ""), ChrW(160), ""), vbCr, ""), Chr$(11), ""), Chr$(7), "")
End Function

' Khoảng trắng chia dòng thành hai cột: có tab, hoặc từ ba dấu cách, có chữ ở cả hai bên. n là số khoảng như vậy.
Private Sub KheGiua(ByVal s As String, a As Long, b As Long, n As Long)
    Dim i As Long, dau As Long
    n = 0
    For i = 1 To Len(s)
        If InStr(1, " " & vbTab & ChrW(160), Mid$(s, i, 1), vbBinaryCompare) > 0 Then
            If dau = 0 Then dau = i
        Else
            If dau > 1 And (i - dau > 2 Or InStr(1, Mid$(Left$(s, i - 1), IIf(dau > 0, dau, 1)), vbTab, vbBinaryCompare) > 0) Then
                n = n + 1
                a = dau
                b = i
            End If
            dau = 0
        End If
    Next
End Sub

' Khối đầu gõ bằng tab, dấu cách thì đưa vào bảng hai cột như khung, vì không bảng thì không căn giữa từng cột được.
' Gặp dòng không chắc thì dừng ở dòng trước nó.
Private Sub DungBangDau(doc As Document)
    Dim p As Paragraph, dau As Paragraph, cuoi As Paragraph
    Dim i As Long, a As Long, b As Long, n As Long, s As String, k As String
    For Each p In doc.Paragraphs
        i = i + 1
        If i > 10 Then Exit Sub
        If KhongDau(Gon(p.Range.Text)) Like "?* cong hoa xa hoi chu nghia viet nam" Then
            Set dau = p
            Exit For
        End If
    Next
    If dau Is Nothing Then Exit Sub
    Set p = dau
    For i = 1 To 9
        If Not DongThuong(p) Then Exit For
        s = Loi1(p.Range)
        KheGiua s, a, b, n
        k = KhongDau(Gon(s))
        If n > 1 Or (i = 1 And n = 0) Then Exit For
        If k <> "" And Not ChiGom(k, "-_= " & ChrW(8211) & ChrW(8212)) Then
            If Not (i = 1 Or k Like "*doc lap*tu do*hanh phuc*" Or (k Like "v/v*" And Len(k) < 200) Or _
                (k Like "so*/*" And Len(k) < 45) Or (k Like "*ngay*thang*nam*" And Len(k) < 120)) Then Exit For
            Set cuoi = p
        End If
        Set p = p.Next
    Next
    If Not cuoi Is Nothing Then VaoBang doc, dau, cuoi, False, 0.36
End Sub

' Đoạn chữ thường, ngoài bảng, không đánh số tự động, không có trường hay ký tự ẩn
Private Function DongThuong(p As Paragraph) As Boolean
    If p Is Nothing Then Exit Function
    If p.Range.Tables.Count > 0 Or p.Range.ListFormat.ListType <> 0 Then Exit Function
    If InStr(1, p.Range.Text, Chr$(12), vbBinaryCompare) > 0 Then Exit Function
    DongThuong = (Len(p.Range.Text) = p.Range.End - p.Range.Start)
End Function

' Khối ký và nơi nhận gõ bằng tab, dấu cách
Private Sub DungBangKy(doc As Document)
    Dim r As Range, x As Variant, k As String
    For Each x In Array("Nơi nhận", "THƯ KÝ")
        Set r = doc.Content
        r.Find.ClearFormatting
        Do While r.Find.Execute(FindText:=CStr(x), MatchCase:=(x <> "Nơi nhận"), MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop)
            k = KhongDau(Gon(r.Paragraphs(1).Range.Text))
            If k Like "noi nhan*" Or k Like "thu ky ?*" Then
                If XetBangKy(doc, r.Paragraphs(1)) Then Exit Sub
                If k Like "noi nhan*" Then
                    If DuaNoiNhanLen(doc, r.Paragraphs(1)) Then Exit Sub
                End If
            End If
            r.Collapse wdCollapseEnd
        Loop
    Next
End Sub

' Chỉ dựng bảng khi thấy đủ chức vụ và họ tên ở bên phải. Không đủ thì trả False và để nguyên.
Private Function XetBangKy(doc As Document, p As Paragraph) As Boolean
    Dim q As Paragraph, dau As Paragraph, cuoi As Paragraph
    Dim i As Long, a As Long, b As Long, n As Long, soPhai As Long, s As String, k As String, phai As String, trong As Boolean, coTen As Boolean
    If Not DongThuong(p) Then Exit Function
    Set dau = p
    Set q = p.Previous
    For i = 1 To 4                       ' chức vụ gõ cao hơn dòng Nơi nhận
        If Not DongThuong(q) Then Exit For
        s = Loi1(q.Range)
        KheGiua s, a, b, n
        If n > 0 Or Not LaChuKy(Gon(s)) Or Right$(Gon(s), 1) = ":" Or Not LechPhai(q, s) Then Exit For
        Set dau = q
        soPhai = soPhai + 1
        Set q = q.Previous
    Next
    Set q = p
    For i = 1 To 40
        If Not DongThuong(q) Then Exit For
        s = Loi1(q.Range)
        k = KhongDau(Gon(s))
        KheGiua s, a, b, n
        phai = ""
        If k = "" Then
            trong = True
        ElseIf n > 1 Or k Like "phu luc*" Then
            Exit For
        Else
            If n = 1 Then
                phai = Gon(Mid$(s, b))
            ElseIf Not (k Like "noi nhan*" Or k Like "[-+] *" Or k Like "-[a-z]*") Then
                ' chức vụ viết hoa gõ sát lề trái ngay dưới Nơi nhận vẫn là khối ký
                If Len(k) > 60 Or Not (LechPhai(q, s) Or soPhai > 0 Or (LaHoa(Gon(s)) And LaChucVu(Gon(s)))) Then Exit For
                phai = Gon(s)
            End If
            If phai <> "" Then
                If coTen Then Exit For
                If soPhai > 0 And Left$(phai, 1) <> "(" And (trong Or Not LaHoa(phai)) And Not LaChucVu(phai) Then coTen = True
                soPhai = soPhai + 1
                trong = False
            End If
            Set cuoi = q
        End If
        Set q = q.Next
    Next
    If Not coTen Then Exit Function
    If doc.Range(dau.Range.Start, cuoi.Range.End).Revisions.Count > 0 Then Exit Function
    VaoBang doc, dau, cuoi, True, 0.5
    XetBangKy = True
End Function

' Khối ký đặt trước, Nơi nhận nằm dưới: đưa Nơi nhận lên ngang chức vụ rồi dựng bảng
Private Function DuaNoiNhanLen(doc As Document, p As Paragraph) As Boolean
    Dim q As Paragraph, dau As Paragraph, cuoi As Paragraph, r As Range, s As String, k As String, i As Long, a As Long, coTen As Boolean
    If Not DongThuong(p) Then Exit Function
    Set q = p.Previous
    For i = 1 To 15
        If Not DongThuong(q) Then Exit For
        s = Loi1(q.Range)
        k = Gon(s)
        If k <> "" Then
            If Len(k) > 60 Or Right$(k, 1) = ":" Or Not LechPhai(q, s) Then Exit For
            If Not coTen Then
                coTen = True                 ' dòng đầu tiên gặp khi đi ngược lên là họ tên
            ElseIf LaChuKy(k) Then
                Set dau = q
            ElseIf Left$(k, 1) <> "(" Then
                Exit For
            End If
        ElseIf Not dau Is Nothing Then
            Exit For                         ' dòng trống phía trên chức vụ
        End If
        Set q = q.Previous
    Next
    If dau Is Nothing Then Exit Function
    Set cuoi = p
    For i = 1 To 30
        Set q = cuoi.Next
        If Not DongThuong(q) Then Exit For
        If Not KhongDau(Gon(q.Range.Text)) Like "[-+]*" Then Exit For
        Set cuoi = q
    Next
    Set r = doc.Range(p.Range.Start, cuoi.Range.End)
    If r.Start = p.Range.Start And cuoi.Range.Start = p.Range.Start Then Exit Function      ' Nơi nhận không có dòng nào
    If doc.Range(dau.Range.Start, r.End).Revisions.Count > 0 Then Exit Function
    a = dau.Range.Start
    daDoi = True
    doc.Range(a, a).FormattedText = r.FormattedText
    r.Delete                                 ' r tự dời theo chữ vừa chèn phía trên
    DuaNoiNhanLen = XetBangKy(doc, doc.Range(a, a).Paragraphs(1))
    If Not DuaNoiNhanLen Then Err.Raise 1000, , "Khối ký và Nơi nhận xếp kiểu lạ."
End Function

Private Function LechPhai(p As Paragraph, ByVal s As String) As Boolean
    s = Left$(s, Len(s) - Len(BoDau(s)))
    LechPhai = Len(s) > 2 Or InStr(1, s, vbTab, vbBinaryCompare) > 0 Or p.Format.LeftIndent + p.Format.FirstLineIndent > 100 Or _
        p.Format.Alignment = wdAlignParagraphCenter Or p.Format.Alignment = wdAlignParagraphRight
End Function

' Đổi các dòng từ dau đến cuoi thành bảng hai cột không viền. ky: khối ký, cột trái là nơi nhận.
Private Sub VaoBang(doc As Document, dau As Paragraph, cuoi As Paragraph, ByVal ky As Boolean, ByVal tyLe As Double)
    Dim r As Range, t As Table, p As Paragraph, i As Long, a As Long, b As Long, n As Long, l As Long
    Dim s As String, k As String, phai As Boolean, rong As Double
    Set r = doc.Range(dau.Range.Start, cuoi.Range.End)
    If r.Revisions.Count > 0 Then Exit Sub
    daDoi = True
    a = r.Start: b = r.End               ' sát một bảng khác thì Word gộp hai bảng làm một, phải chen dòng trống
    If TrongBang(cuoi.Next) Then
        doc.Range(b - 1, b - 1).InsertBefore vbCr
        Set cuoi = doc.Range(b - 1, b - 1).Paragraphs(1)
    End If
    If TrongBang(dau.Previous) Then
        doc.Range(a, a).InsertBefore vbCr
        Set dau = doc.Range(a + 1, a + 1).Paragraphs(1)
        Set cuoi = doc.Range(b, b).Paragraphs(1)
    End If
    Set r = doc.Range(dau.Range.Start, cuoi.Range.End)
    For i = r.Paragraphs.Count To 1 Step -1
        Set p = r.Paragraphs(i)
        s = Loi1(p.Range)
        l = p.Range.Start
        k = KhongDau(Gon(s))
        KheGiua s, a, b, n
        If n = 1 Then doc.Range(l + a - 1, l + b - 1).Text = vbTab
        b = Len(s) - Len(BoDau(s))
        If ky Then
            phai = Not (k Like "noi nhan*" Or k Like "-*" Or k Like "+*")
        Else
            phai = b > 0 Or k Like "doc lap*" Or k Like "*, ngay*"
        End If
        If n = 0 And k <> "" And Not phai Then doc.Range(l + Len(s), l + Len(s)).InsertAfter vbTab
        If b > 0 Then doc.Range(l, l + b).Delete
        If k = "" Or (n = 0 And phai) Then doc.Range(l, l).InsertBefore IIf(ky And k = "", " " & vbTab & " ", vbTab)
    Next
    Set r = doc.Range(dau.Range.Start, cuoi.Range.End)
    With r.ParagraphFormat
        .TabStops.ClearAll
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphCenter
    End With
    With r.Sections(1).PageSetup
        rong = .PageWidth - .LeftMargin - .RightMargin
    End With
    Set t = r.ConvertToTable(Separator:=wdSeparateByTabs, NumColumns:=2)
    t.Borders.Enable = False
    t.AllowAutoFit = False
    t.Columns(1).Width = rong * tyLe
    t.Columns(2).Width = rong * (1 - tyLe)
    If t.Rows.Count > 1 Then
        t.Cell(1, 2).Merge t.Cell(t.Rows.Count, 2)
        t.Cell(1, 1).Merge t.Cell(t.Rows.Count, 1)
    End If
    If ky Then                           ' gộp ô thì Word bỏ dòng trống, nên chỗ để ký phải giữ bằng một dấu cách rồi mới xóa đi
        For Each p In t.Range.Paragraphs
            If Loi1(p.Range) = " " Then doc.Range(p.Range.Start, p.Range.Start + 1).Delete
        Next
    End If
    If ky And KhongDau(Gon(t.Cell(1, 1).Range.Text)) Like "noi nhan*" Then t.Cell(1, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
End Sub

Private Function TrongBang(p As Paragraph) As Boolean
    If Not p Is Nothing Then TrongBang = p.Range.Information(wdWithInTable)
End Function

' Bỏ khoảng trắng ở đầu
Private Function BoDau(ByVal s As String) As String
    Do While Len(s) > 0
        If InStr(1, " " & vbTab & ChrW(160), Left$(s, 1), vbBinaryCompare) = 0 Then Exit Do
        s = Mid$(s, 2)
    Loop
    BoDau = s
End Function

' Khối đầu xuống dòng bằng Shift+Enter: tách thành đoạn riêng ở chỗ chắc chắn là sang thành phần khác
Private Sub TachDongDau(doc As Document)
    Dim t As Table, p As Paragraph, i As Long, j As Long, a As Long, l As Long, m() As String, k As String, tach As Boolean
    If doc.Tables.Count = 0 Then Exit Sub
    Set t = doc.Tables(1)
    If t.Range.Revisions.Count > 0 Then Exit Sub
    k = KhongDau(Gon(t.Range.Text))
    If InStr(k, "cong hoa xa hoi chu nghia viet nam") = 0 And InStr(k, "dang cong san viet nam") = 0 Then Exit Sub
    For i = t.Range.Paragraphs.Count To 1 Step -1
        Set p = t.Range.Paragraphs(i)
        If InStr(1, p.Range.Text, Chr$(11), vbBinaryCompare) > 0 And Len(Loi1(p.Range)) = p.Range.End - p.Range.Start - 1 Then
            m = Split(Loi1(p.Range), Chr$(11))
            l = p.Range.Start
            a = l + Len(Loi1(p.Range))
            For j = UBound(m) To 1 Step -1
                a = a - Len(m(j))            ' đầu dòng thứ j
                k = KhongDau(Gon(m(j)))
                tach = k Like "doc lap*tu do*hanh phuc*" Or k Like "v/v*" Or k Like "so*/*" Or (k Like "*, ngay*thang*nam*" And Len(k) < 60)
                If Not tach And ((LaHoa(m(j)) And LaHoa(m(j - 1))) Or (LaTenCoQuan(m(j)) And LaTenCoQuan(m(j - 1)))) Then       ' cơ quan chủ quản không đậm, cơ quan ban hành đậm
                    tach = TenDonVi(m(j - 1), m(j)) Or doc.Range(a, a + Len(m(j))).Font.Bold = True And doc.Range(a - 1 - Len(m(j - 1)), a - 1).Font.Bold = 0
                End If
                a = a - 1
                If tach Then
                    daDoi = True
                    doc.Range(a, a + 1).Text = vbCr
                End If
            Next
        End If
    Next
End Sub

Private Sub GanDanhSach(doc As Document, ByVal he As String, dsDoan As Collection, dsLoai As Collection)
    Dim p As Paragraph, i As Long
    For Each p In dsDoan
        i = i + 1
        GanStyle doc, p, he & " " & dsLoai(i)
    Next
End Sub

' Dòng dưới mở đầu bằng tên một loại đơn vị thì dòng trên là cơ quan chủ quản, không phải tên dài hai dòng
Private Function TenDonVi(ByVal tren As String, ByVal duoi As String) As Boolean
    Dim x As Variant
    tren = KhongDau(Gon(tren))
    duoi = KhongDau(Gon(duoi))
    If tren Like "*van phong" Or tren Like "*chi nhanh" Or tren Like "* va" Then Exit Function
    For Each x In Array("so", "phong", "cuc", "chi cuc", "tong cuc", "vu", "truong", "trung tam", "vien", "benh vien", "cong ty", "thanh tra", _
            "hoc vien", "khoa", "nha may", "xi nghiep", "tong cong ty", "chi nhanh", "ubnd", "uy ban nhan dan", "ban quan ly")
        If duoi Like x & " *" Then TenDonVi = True
    Next
End Function

' Dòng cuối là cơ quan ban hành. Dòng trên không đậm là chủ quản, còn cùng đậm mà dòng dưới
' không mở đầu bằng loại đơn vị thì có thể là tên dài hai dòng: không đoán.
Private Sub XepCoQuan(coQuan As Collection, dsDoan As Collection, dsLoai As Collection)
    Dim p As Paragraph, i As Long
    For Each p In coQuan
        i = i + 1
        If i = coQuan.Count Then
            dsDoan.Add p
            dsLoai.Add "CoQuanBanHanh"
        ElseIf p.Range.Font.Bold = 0 Or TenDonVi(p.Range.Text, coQuan(i + 1).Range.Text) Then
            dsDoan.Add p
            dsLoai.Add "CoQuanChuQuan"
        End If
    Next
End Sub

Public Function GanTay(doc As Document, ds As Paragraphs, ByVal ngan As String) As String
    Dim p As Paragraph, he As String, loi As String
    he = HeTheoChu(doc)
    If he = "KHAC" Then
        GanTay = "Đây là trang bìa. Bấm Gắn loại, chọn Các phần của trang bìa."
        Exit Function
    End If
    If QuyTacCua(he & " " & ngan) = "" Then
        GanTay = "Văn bản " & IIf(he = "DANG", "Đảng", "hành chính") & " không có loại này."
        Exit Function
    End If
    MoDau doc, "Gắn loại"
    On Error GoTo Hong
    For Each p In ds
        If p.Range.ListFormat.ListType <> 0 Then
            loi = "Đoạn này đánh số tự động. Bấm Đổi số tự động rồi gắn lại."
        Else
            GanStyle doc, p, he & " " & ngan
        End If
    Next
    GanTay = KetThuc(doc, "", False)
    If GanTay = "" Then GanTay = loi
    Exit Function
Hong:
    loi = Err.Description
    GanTay = KetThuc(doc, loi, False)
End Function

Public Sub GanStyle(doc As Document, p As Paragraph, ByVal ten As String)
    Dim f As Font, can As Long, thut As Double, tr As Double, sa As Double, kieu As Long, dong As Double
    Dim phong As String, co As Double, dam As Long, ng As Long, gach As Long, cum As Collection, x As Variant, trai As Double, phai As Double, bia As Boolean, giu As Collection, thuong As Boolean
    bia = (Left$(ten, 5) = "KHAC ")
    TaoStyle doc, ten, CStr(p.Style)
    If bia Then Set giu = GiuKieuChu(p.Range)
    Set f = p.Range.Font
    thuong = (f.AllCaps = 0) And UCase$(p.Range.Text) <> p.Range.Text
    phong = f.Name: co = f.Size: dam = f.Bold: ng = f.Italic: gach = f.Underline
    If phong = "" Or co = TRON Or dam = TRON Or ng = TRON Or gach = TRON Then Set cum = GhiCum(p.Range)
    can = p.Alignment: thut = p.FirstLineIndent: tr = p.SpaceBefore: sa = p.SpaceAfter
    kieu = p.LineSpacingRule: dong = p.LineSpacing
    trai = p.LeftIndent: phai = p.RightIndent
    p.Style = ten
    daDoi = True
    If bia Then
        p.LeftIndent = trai: p.RightIndent = phai
    End If
    p.Alignment = can: p.FirstLineIndent = thut: p.SpaceBefore = tr: p.SpaceAfter = sa
    p.LineSpacingRule = kieu
    If kieu > 2 Then p.LineSpacing = dong
    Set f = p.Range.Font
    If phong <> "" Then f.Name = phong
    If co <> TRON Then f.Size = co
    If dam <> TRON Then f.Bold = dam
    If ng <> TRON Then f.Italic = ng
    If gach <> TRON Then f.Underline = gach
    ' Style in hoa làm Word trả về chữ đã đổi hoa, bước so chữ tưởng nội dung bị thay. Chữ thường thì để Kiểm tra viết hoa thật.
    If thuong Then
        If f.AllCaps <> 0 Then f.AllCaps = False
    End If
    If bia Then
        For Each x In giu
            Set f = doc.Range(x(0), x(1)).Font
            If f.Color <> x(2) Then f.Color = x(2)
            If f.AllCaps <> x(3) Then f.AllCaps = x(3)
            If f.SmallCaps <> x(4) Then f.SmallCaps = x(4)
            If f.Spacing <> x(5) Then f.Spacing = x(5)
        Next
    End If
    If cum Is Nothing Then Exit Sub
    For Each x In cum                    ' gắn style xong Word tự bỏ kiểu chữ chiếm quá nửa đoạn, nên trả lại từng cụm
        Set f = doc.Range(x(0), x(1)).Font
        If f.Name <> x(2) Then f.Name = x(2)
        If f.Size <> x(3) Then f.Size = x(3)
        If f.Bold <> x(4) Then f.Bold = x(4)
        If f.Italic <> x(5) Then f.Italic = x(5)
        If f.Underline <> x(6) Then f.Underline = x(6)
    Next
End Sub

' Kiểu chữ của từng từ, từ nào lẫn kiểu thì ghi từng chữ
Private Function GhiCum(r As Range) As Collection
    Dim w As Range, c As Range
    Set GhiCum = New Collection
    For Each w In r.Words
        With w.Font
            If .Name = "" Or .Size = TRON Or .Bold = TRON Or .Italic = TRON Or .Underline = TRON Then
                For Each c In w.Characters
                    GhiCum.Add Array(c.Start, c.End, c.Font.Name, c.Font.Size, c.Font.Bold, c.Font.Italic, c.Font.Underline)
                Next
            Else
                GhiCum.Add Array(w.Start, w.End, .Name, .Size, .Bold, .Italic, .Underline)
            End If
        End With
    Next
End Function

' Số liệu style sinh từ khung/tao_khung.py: cỡ|đậm|nghiêng|gạch|hoa|căn|thụt|trái|trước|sau|dòng chính xác|đi liền
' Bộ chuẩn trang bìa không học màu, chữ hoa kiểu Word và giãn chữ, nên gắn style xong phải trả lại đúng như cũ
Private Function GiuKieuChu(r As Range) As Collection
    Dim c As Range, f As Font
    Set GiuKieuChu = New Collection
    Set f = r.Font
    If f.Color <> TRON And f.AllCaps <> TRON And f.SmallCaps <> TRON And f.Spacing <> TRON Then
        GiuKieuChu.Add Array(r.Start, r.End, f.Color, f.AllCaps, f.SmallCaps, f.Spacing)
        Exit Function
    End If
    For Each c In r.Characters
        Set f = c.Font
        GiuKieuChu.Add Array(c.Start, c.End, f.Color, f.AllCaps, f.SmallCaps, f.Spacing)
    Next
End Function

Private Sub TaoStyle(doc As Document, ByVal ten As String, ByVal goc As String)
    Dim s As Style, m() As String
    On Error Resume Next         ' tra thẳng theo tên: duyệt hết style cho từng đoạn làm văn bản dài mất cả phút
    Set s = doc.Styles(ten)
    On Error GoTo 0
    If Not s Is Nothing Then Exit Sub
    Set s = doc.Styles.Add(ten, wdStyleTypeParagraph)
    daDoi = True
    If Left$(ten, 5) = "KHAC " Then          ' dựa trên style cũ của dòng nên không mất định dạng nào
        s.BaseStyle = goc
        Exit Sub
    End If
    m = Split(DinhDangCua(ten), "|")
    ' Không gán BaseStyle = "": Word sập trong VBE7.DLL lúc đóng văn bản cuối cùng. Để dựa trên Normal và đặt rõ những gì Normal có thể kéo lệch.
    s.QuickStyle = True
    With s.Font
        .Name = "Times New Roman"
        .Size = Val(m(0))
        .Bold = (m(1) = "1")
        .Italic = (m(2) = "1")
        .Underline = IIf(m(3) = "1", wdUnderlineSingle, wdUnderlineNone)
        .AllCaps = (m(4) = "1")
    End With
    With s.ParagraphFormat
        .Alignment = Val(m(5))
        .LeftIndent = MillimetersToPoints(Val(m(7)))
        .RightIndent = 0
        .SpaceBeforeAuto = False: .SpaceAfterAuto = False
        .FirstLineIndent = MillimetersToPoints(Val(m(6)))
        .SpaceBefore = Val(m(8))
        .SpaceAfter = Val(m(9))
        If Val(m(10)) > 0 Then
            .LineSpacingRule = wdLineSpaceExactly
            .LineSpacing = Val(m(10))
        Else
            .LineSpacingRule = wdLineSpaceSingle
        End If
        .KeepWithNext = (m(11) = "1")
    End With
End Sub
