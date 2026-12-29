Option Explicit
' Đoán loại của từng đoạn trong file cũ rồi gắn style của khung. Không chắc thì để nguyên và báo.
' Gắn loại giữ lại phông, cỡ, căn lề, giãn dòng đang có: sai chỗ nào thì để Kiểm tra chỉ ra.
Private Const TRON As Long = 9999999
Private pha As Long          ' 0 phần đầu, 1 lời văn, 2 khối ký và nơi nhận, 3 phía sau
Private truoc As String      ' loại của đoạn có chữ ngay trước
Private coLenh As Boolean    ' có dòng QUYẾT ĐỊNH: hoặc QUYẾT NGHỊ:
Private trongKy As Boolean   ' vừa qua dòng trống trong khối ký
Private cotNhan As Long      ' cột đang chứa Nơi nhận

Private Function Gon(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(s, vbCr, ""), Chr$(7), ""), vbTab, " "), ChrW(160), " ")
    s = Trim$(Replace(s, Chr$(11), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Gon = s
End Function

Private Function LaHoa(ByVal t As String) As Boolean
    LaHoa = (UCase$(t) = t) And (LCase$(t) <> t)
End Function

Private Function ChiGom(ByVal s As String, ByVal cho As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If InStr(1, cho, Mid$(s, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next
    ChiGom = (s <> "")
End Function

' Phần đứng trước dấu chấm đầu tiên: "1. Mục đích" -> "1"
Private Function DauMuc(ByVal t As String) As String
    Dim i As Long
    i = InStr(t, ".")
    If i > 1 And i < 7 Then DauMuc = Left$(t, i - 1)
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
    k = KhongDau(t)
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
            If truoc = "TrichYeu" Then DoanLoai = "NamGach"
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
    ElseIf InStr(k, "cong hoa xa hoi chu nghia viet nam") > 0 Then
        kq = ""       ' hai cột căn bằng dấu cách
    ElseIf k Like "doc lap*tu do*hanh phuc*" And Len(k) < 45 Then
        kq = IIf(he = "ND30", "TieuNgu", "")
    ElseIf (k Like "so:*/*" Or k Like "so #*/*" Or k Like "so -*/*") And Len(k) < 45 Then
        kq = "SoKyHieu"
    ElseIf k Like "v/v*" And Len(k) < 300 Then
        kq = "TrichYeuCongVan"
    ElseIf k Like "*ngay*thang*nam*" And Len(k) < 60 And Not (k Like "can cu*") And Not (k Like "so[: ]*") Then
        kq = "DiaDanh"
    ElseIf k Like "kinh gui*" Then
        kq = "KinhGui"
    ElseIf k Like "kinh trinh*" And he = "DANG" Then
        kq = "KinhTrinh"
    ElseIf cot > 0 Then
        If truoc = "TrichYeuCongVan" And cot = 1 Then
            kq = "TrichYeuCongVan"
        ElseIf cot = 1 And LaHoa(t) Then
            kq = "CoQuanBanHanh"
        End If
    ElseIf (truoc = "KinhGui" Or truoc = "KinhTrinh" Or truoc = "KinhGuiMuc") And k Like "[-+] *" Then
        kq = "KinhGuiMuc"
    ElseIf coLenh And (k = "quyet dinh:" Or k = "quyet nghi:" Or (k = "quyet dinh" And truoc = "CanCu")) Then
        kq = "LenhBanHanh"
    ElseIf LaHoa(t) And InStr(1, TenCacLoai(), "," & k & ",", vbBinaryCompare) > 0 Then
        kq = "TenLoai"
    ElseIf k Like "(kem theo*" Then
        kq = "KemTheo"
    ElseIf coLenh And (k Like "can cu *" Or k Like "theo de nghi *" Or k Like "xet de nghi *") Then
        kq = "CanCu"
    ElseIf giua And LaHoa(t) And coLenh And truoc = "TrichYeu" And he = "ND30" Then
        kq = "ThamQuyen"
    ElseIf giua And Not LaHoa(t) And (truoc = "TenLoai" Or truoc = "TrichYeu") Then
        kq = "TrichYeu"
    Else
        kq = PhanThan(t, k, he, cot, giua, dam)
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
        If LaHoa(t) And (k Like "tm.*" Or k Like "kt.*" Or k Like "tl.*" Or k Like "tuq.*" Or k Like "t/m*" Or k Like "k/t*" Or k Like "t/l*") Then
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
        kq = IIf(dam, "Dieu", "")          ' tên điều phải đậm, không đậm thì có thể là lời văn
    ElseIf giua Then
        kq = ""
    ElseIf ChiGom(m, "IVXL") And m <> "" Then
        kq = IIf(LaHoa(t), "MucLaMa", "")
    ElseIf ChiGom(m, "0123456789") And dam And Len(k) < 200 Then
        kq = "KhoanTieuDe"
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
    ElseIf LaHoa(t) And trongKy And truoc = "ChucVu" Then
        kq = "HoTen"       ' tên viết hoa toàn bộ, nằm dưới khoảng trống để ký
    ElseIf LaHoa(t) Then
        kq = "ChucVu"
        If he = "DANG" And (k Like "t/m*" Or k Like "k/t*" Or k Like "t/l*" Or k Like "thua lenh*") Then kq = "QuyenHan"
    Else
        kq = "HoTen"
    End If
    PhanCuoi = kq
End Function

' ---------- Áp vào văn bản ----------
Public Function HeTheoChu(doc As Document) As String
    Dim p As Paragraph, k As String
    HeTheoChu = HeCua(doc)
    If HeTheoChu <> "" Then Exit Function
    HeTheoChu = "ND30"
    For Each p In doc.Paragraphs
        k = KhongDau(Gon(p.Range.Text))
        If InStr(k, "cong hoa xa hoi chu nghia viet nam") > 0 Then Exit Function
        If k = "dang cong san viet nam" Then
            HeTheoChu = "DANG"
            Exit Function
        End If
    Next
End Function

Private Function CoLenhBanHanh(doc As Document) As Boolean
    Dim p As Paragraph, k As String
    For Each p In doc.Paragraphs
        If Len(p.Range.Text) < 20 Then
            k = KhongDau(Gon(p.Range.Text))
            If k = "quyet dinh:" Or k = "quyet nghi:" Then CoLenhBanHanh = True
        End If
    Next
End Function

' Trả về lý do nếu không làm được. n là số đoạn đã gắn.
Public Function NhanDienVanBan(doc As Document, n As Long) As String
    Dim p As Paragraph, he As String, loai As String, cot As Long, s As String, loi As String
    Dim dsDoan As New Collection, dsLoai As New Collection, coQuan As New Collection
    he = HeTheoChu(doc)
    BatDauDoan CoLenhBanHanh(doc)
    For Each p In doc.Paragraphs
        cot = 0
        If p.Range.Information(wdWithInTable) Then cot = p.Range.Information(wdStartOfRangeColumnNumber)
        s = CStr(p.Style)
        If Left$(s, 5) = he & " " Then
            GhiNhan Mid$(s, 6), cot
        ElseIf p.Range.ListFormat.ListType = 0 And Not (UCase$(s) Like "TOC*") Then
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
    Next
    XepCoQuan coQuan, dsDoan, dsLoai
    n = dsDoan.Count
    If n = 0 Then Exit Function
    MoDau doc, "Nhận diện file cũ"
    On Error GoTo Hong
    GanDanhSach doc, he, dsDoan, dsLoai
    NhanDienVanBan = KetThuc(doc, "", False)
    Exit Function
Hong:
    loi = Err.Description
    NhanDienVanBan = KetThuc(doc, loi, False)
End Function

Private Sub GanDanhSach(doc As Document, ByVal he As String, dsDoan As Collection, dsLoai As Collection)
    Dim p As Paragraph, i As Long
    For Each p In dsDoan
        i = i + 1
        GanStyle doc, p, he & " " & dsLoai(i)
    Next
End Sub

' Dòng cuối là cơ quan ban hành. Dòng trên không đậm là chủ quản, còn cùng đậm thì
' có thể là tên dài hai dòng hoặc chủ quản bị tô đậm: không đoán.
Private Sub XepCoQuan(coQuan As Collection, dsDoan As Collection, dsLoai As Collection)
    Dim p As Paragraph, i As Long
    For Each p In coQuan
        i = i + 1
        If i = coQuan.Count Then
            dsDoan.Add p
            dsLoai.Add "CoQuanBanHanh"
        ElseIf p.Range.Font.Bold = 0 Then
            dsDoan.Add p
            dsLoai.Add "CoQuanChuQuan"
        End If
    Next
End Sub

Public Function GanTay(doc As Document, ds As Paragraphs, ByVal ngan As String) As String
    Dim p As Paragraph, he As String, loi As String
    he = HeTheoChu(doc)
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

Private Sub GanStyle(doc As Document, p As Paragraph, ByVal ten As String)
    Dim f As Font, can As Long, thut As Double, tr As Double, sa As Double, kieu As Long, dong As Double
    Dim phong As String, co As Double, dam As Long, ng As Long, gach As Long
    TaoStyle doc, ten
    Set f = p.Range.Font
    phong = f.Name: co = f.Size: dam = f.Bold: ng = f.Italic: gach = f.Underline
    can = p.Alignment: thut = p.FirstLineIndent: tr = p.SpaceBefore: sa = p.SpaceAfter
    kieu = p.LineSpacingRule: dong = p.LineSpacing
    p.Style = ten
    daDoi = True
    p.Alignment = can: p.FirstLineIndent = thut: p.SpaceBefore = tr: p.SpaceAfter = sa
    p.LineSpacingRule = kieu
    If kieu > 2 Then p.LineSpacing = dong
    Set f = p.Range.Font
    ' shortcut: đoạn có nhiều cỡ hoặc phông lẫn lộn thì Word tự quyết giữ phần nào, cần giữ từng chữ thì phải đi theo từng cụm
    If phong <> "" Then f.Name = phong
    If co <> TRON Then f.Size = co
    If dam <> TRON Then f.Bold = dam
    If ng <> TRON Then f.Italic = ng
    If gach <> TRON Then f.Underline = gach
End Sub

' Số liệu style sinh từ khung/tao_khung.py: cỡ|đậm|nghiêng|gạch|hoa|căn|thụt|trái|trước|sau|dòng chính xác|đi liền
Private Sub TaoStyle(doc As Document, ByVal ten As String)
    Dim s As Style, m() As String
    On Error Resume Next         ' tra thẳng theo tên: duyệt hết style cho từng đoạn làm văn bản dài mất cả phút
    Set s = doc.Styles(ten)
    On Error GoTo 0
    If Not s Is Nothing Then Exit Sub
    m = Split(DinhDangCua(ten), "|")
    Set s = doc.Styles.Add(ten, wdStyleTypeParagraph)
    daDoi = True
    s.BaseStyle = ""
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
