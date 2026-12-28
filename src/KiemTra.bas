Option Explicit
' Chỉ đọc văn bản, không sửa gì. Khoảng cho phép nằm trong DuLieu (sinh từ khung/kiem_tra.py).
Private Const TRON As Long = 9999999   ' Word trả số này khi một vùng có nhiều giá trị
Private Const PHONG As String = "Times New Roman"

Public Function HeCua(doc As Document) As String
    Dim p As Paragraph, s As String
    For Each p In doc.Paragraphs
        s = Left$(CStr(p.Style), 5)
        If s = "ND30 " Or s = "DANG " Then
            HeCua = Left$(s, 4)
            Exit Function
        End If
    Next
End Function

Public Function KiemTraVanBan(doc As Document) As Collection
    Dim kq As New Collection, he As String
    he = HeCua(doc)
    KiemTrang doc, IIf(he = "", "ND30", he), kq
    If he <> "" Then
        KiemDoan doc, he, kq
        KiemNoiDung doc, he, kq
    End If
    Set KiemTraVanBan = kq
End Function

Private Sub ThemLoi(kq As Collection, ByVal loai As String, ByVal ma As String, ByVal ten As String, _
        ByVal dang As String, ByVal dung As String, ByVal giaTri As Double, ByVal o As String, r As Range)
    Dim l As clsLoi, khoa As String
    khoa = ma & "|" & ten
    If CoMuc(kq, khoa) Then
        Set l = kq(khoa)
    Else
        Set l = New clsLoi
        l.Loai = loai: l.Ma = ma: l.Ten = ten: l.Dang = dang: l.Dung = dung: l.GiaTri = giaTri: l.O = o
        kq.Add l, khoa
    End If
    l.Vung.Add r
End Sub

Private Function Mm(ByVal pt As Double) As Double
    Mm = pt / 72 * 25.4
End Function

Private Function So(ByVal x As Double) As String
    So = CStr(Round(x, 1))
End Function

Private Function Khoang(ByVal a As Double, ByVal b As Double, ByVal donVi As String) As String
    If a = b Then Khoang = So(a) & donVi Else Khoang = So(a) & " đến " & So(b) & donVi
End Function

' ---------- Khổ giấy, lề, số trang ----------
Private Sub KiemTrang(doc As Document, ByVal he As String, kq As Collection)
    Dim s As Section, ps As PageSetup, ngang As Boolean
    For Each s In doc.Sections
        Set ps = s.PageSetup
        ngang = ps.PageWidth > ps.PageHeight
        If Abs(IIf(ngang, ps.PageHeight, ps.PageWidth) - 595.3) > 1.5 Or _
           Abs(IIf(ngang, ps.PageWidth, ps.PageHeight) - 841.9) > 1.5 Then
            ThemLoi kq, "sai", "kho", "Khổ giấy", So(Mm(ps.PageWidth)) & " x " & So(Mm(ps.PageHeight)) & " mm", _
                "A4, 210 x 297 mm", 0, "than", s.Range
        End If
        If Not ngang Then
            KiemLe kq, he, "tren", "Lề trên", ps.TopMargin, s.Range
            KiemLe kq, he, "duoi", "Lề dưới", ps.BottomMargin, s.Range
            KiemLe kq, he, "trai", "Lề trái", ps.LeftMargin, s.Range
            KiemLe kq, he, "phai", "Lề phải", ps.RightMargin, s.Range
        End If
    Next
    If doc.Content.Information(wdNumberOfPagesInDocument) > 1 Then KiemSoTrang doc, kq
End Sub

Private Sub KiemLe(kq As Collection, ByVal he As String, ByVal ma As String, ByVal ten As String, ByVal pt As Double, r As Range)
    Dim m() As String
    m = Split(LeCuaHe(he, ma), "|")
    If Mm(pt) < Val(m(0)) - 0.2 Or Mm(pt) > Val(m(1)) + 0.2 Then
        ThemLoi kq, "sai", "le_" & ma, ten, So(Mm(pt)) & " mm", Khoang(Val(m(0)), Val(m(1)), " mm"), Val(m(2)), "than", r
    End If
End Sub

Private Sub KiemSoTrang(doc As Document, kq As Collection)
    Dim f As Field, h As HeaderFooter
    Set h = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    For Each f In h.Range.Fields
        If f.Type = wdFieldPage Then
            If doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = 0 Then
                ThemLoi kq, "xem", "so_trang", "Số trang hiện ở trang đầu", "Có", _
                    "Trang đầu không ghi số. Bật “Trang đầu khác” ở phần Đầu trang", 0, "qh", doc.Paragraphs(1).Range
            End If
            Exit Sub
        End If
    Next
    ' Khung số trang có thể nằm trong hộp chữ, nên chỉ nhắc chứ không kết luận sai
    ThemLoi kq, "xem", "so_trang", "Chưa thấy số trang", "Không có ở đầu trang", "Đầu trang, căn giữa, từ trang 2", 0, "qh", _
        doc.Paragraphs(1).Range
End Sub

' ---------- Từng đoạn theo style của khung ----------
' Một dòng quy tắc: cỡ từ|cỡ đến|đậm|nghiêng|căn lề|cỡ mặc định|tên|ô. Số -1 là không xét.
Private Sub KiemDoan(doc As Document, ByVal he As String, kq As Collection)
    Dim p As Paragraph, r As Range, tenStyle As String, truoc As String, q As String, m() As String
    For Each p In doc.Paragraphs
        tenStyle = CStr(p.Style)
        If tenStyle <> truoc Then
            q = QuyTacCua(tenStyle)
            If q <> "" Then m = Split(q, "|")
            truoc = tenStyle
        End If
        If q <> "" And p.Range.End - p.Range.Start > 1 Then
            Set r = p.Range
            r.MoveEnd wdCharacter, -1
            KiemChu kq, m, r
            If Val(m(4)) >= 0 And p.Alignment <> Val(m(4)) Then
                ThemLoi kq, "sai", "can", m(6) & ": căn lề", TenCan(p.Alignment), TenCan(Val(m(4))), Val(m(4)), m(7), r
            End If
            If Right$(tenStyle, 8) = " NoiDung" Then KiemDangDoan kq, he, m, p, r
        End If
    Next
End Sub

Private Sub KiemChu(kq As Collection, m() As String, r As Range)
    Dim x As Double, f As Font
    Set f = r.Font
    If f.Name <> PHONG Then
        ThemLoi kq, "sai", "phong", m(6) & ": phông chữ", IIf(f.Name = "", "Nhiều phông", f.Name), PHONG, 0, m(7), r
    End If
    x = f.Size
    If x < Val(m(0)) Or x > Val(m(1)) Then
        ThemLoi kq, "sai", "co", m(6) & ": cỡ chữ", IIf(x = TRON, "Nhiều cỡ", "Cỡ " & So(x)), "Cỡ " & Khoang(Val(m(0)), Val(m(1)), ""), _
            Val(m(5)), m(7), r
    End If
    If Val(m(2)) >= 0 Then
        If (f.Bold <> 0) <> (Val(m(2)) = 1) Or f.Bold = TRON Then
            ThemLoi kq, "sai", "dam", m(6) & ": chữ đậm", CoKhong(f.Bold, "Đậm", "Không đậm"), _
                IIf(Val(m(2)) = 1, "Đậm", "Không đậm"), Val(m(2)), m(7), r
        End If
    End If
    If Val(m(3)) >= 0 Then
        If (f.Italic <> 0) <> (Val(m(3)) = 1) Or f.Italic = TRON Then
            ThemLoi kq, "sai", "nghieng", m(6) & ": chữ nghiêng", CoKhong(f.Italic, "Nghiêng", "Đứng"), _
                IIf(Val(m(3)) = 1, "Nghiêng", "Đứng"), Val(m(3)), m(7), r
        End If
    End If
End Sub

Private Function CoKhong(ByVal x As Long, ByVal co As String, ByVal khong As String) As String
    If x = TRON Then
        CoKhong = "Lẫn lộn"
    ElseIf x = 0 Then
        CoKhong = khong
    Else
        CoKhong = co
    End If
End Function

Private Function TenCan(ByVal x As Long) As String
    Select Case x
        Case wdAlignParagraphLeft: TenCan = "Căn trái"
        Case wdAlignParagraphCenter: TenCan = "Căn giữa"
        Case wdAlignParagraphRight: TenCan = "Căn phải"
        Case wdAlignParagraphJustify: TenCan = "Căn đều hai bên"
        Case Else: TenCan = "Kiểu khác"
    End Select
End Function

Private Sub KiemDangDoan(kq As Collection, ByVal he As String, m() As String, p As Paragraph, r As Range)
    Dim thut As Double, dongDat As Boolean, co As Double, tu As Double, den As Double
    If p.Range.Information(wdWithInTable) Then Exit Sub   ' chữ trong bảng không theo quy tắc của lời văn
    thut = Mm(p.FirstLineIndent)
    If thut < 9.8 Or thut > 12.9 Then
        ThemLoi kq, "sai", "thut", m(6) & ": thụt đầu dòng", So(thut) & " mm", "10 đến 12,7 mm", _
            IIf(he = "DANG", 10, 12.7), m(7), r
    End If
    If p.SpaceAfter < 5.9 And p.SpaceBefore < 5.9 Then
        ThemLoi kq, "sai", "cach", m(6) & ": cách đoạn", So(p.SpaceAfter) & " pt", "Từ 6 pt", 6, m(7), r
    End If
    If he = "DANG" Then
        tu = 18: den = 22
        dongDat = (p.LineSpacingRule = wdLineSpaceExactly Or p.LineSpacingRule = wdLineSpaceAtLeast)
    Else
        dongDat = True
        If p.LineSpacingRule = wdLineSpaceExactly Or p.LineSpacingRule = wdLineSpaceAtLeast Then
            co = Val(m(5))
            tu = co * 1.14: den = co * 1.74   ' một dòng đơn của Times New Roman cao khoảng 1,15 cỡ chữ
        Else
            tu = 12: den = 18                 ' Word tính dòng đơn là 12, dòng rưỡi là 18
        End If
    End If
    If Not dongDat Or p.LineSpacing < tu - 0.1 Or p.LineSpacing > den + 0.1 Then
        ThemLoi kq, "sai", IIf(he = "DANG", "dong_dang", "dong"), m(6) & ": giãn dòng", TenDong(p), _
            IIf(he = "DANG", "Chính xác 18 đến 22 pt", "Dòng đơn đến 1,5 dòng"), 0, m(7), r
    End If
End Sub

Private Function TenDong(p As Paragraph) As String
    If p.LineSpacingRule = wdLineSpaceExactly Or p.LineSpacingRule = wdLineSpaceAtLeast Then
        TenDong = So(p.LineSpacing) & " pt"
    Else
        TenDong = So(p.LineSpacing / 12) & " dòng"
    End If
End Function

' ---------- Những chỗ chỉ nhắc, không tự sửa ----------
Private Sub KiemNoiDung(doc As Document, ByVal he As String, kq As Collection)
    Dim cc As ContentControl, p As Paragraph, cuoi As Paragraph, s As String, ten As String, m() As String, r As Range
    For Each cc In doc.ContentControls
        If cc.ShowingPlaceholderText Then
            s = QuyTacCua(CStr(cc.Range.Paragraphs(1).Style))
            If s <> "" Then
                m = Split(s, "|")
                ThemLoi kq, "xem", "trong", m(6) & ": còn ô trống", cc.Range.Text, "Điền chữ vào ô, hoặc xóa ô", 0, m(7), cc.Range
            End If
        End If
    Next
    For Each p In doc.Paragraphs
        ten = Mid$(CStr(p.Style), 6)
        s = ChuTrong(p.Range.Text)
        If ten = "NoiDung" And s <> "" Then
            If Not p.Range.Information(wdWithInTable) Then Set cuoi = p
            If Left$(p.Range.Text, 1) = " " Or Left$(p.Range.Text, 1) = vbTab Or Left$(p.Range.Text, 1) = ChrW(160) Then
                ThemLoi kq, "xem", "cach_dau", "Thụt dòng bằng dấu cách", "Có dấu cách hoặc tab ở đầu đoạn", _
                    "Xóa dấu cách, thụt dòng do định dạng lo", 0, "than", p.Range
            End If
        ElseIf ten = "DiaDanh" Then
            If NgayThieuSo0(s) Then
                ThemLoi kq, "xem", "ngay", "Ngày, tháng thiếu số 0", s, "Ngày dưới 10 và tháng 1, 2 có số 0 ở trước", 0, "ngay", p.Range
            End If
        End If
    Next
    If Not cuoi Is Nothing Then
        s = ChuTrong(cuoi.Range.Text)
        Set r = cuoi.Range
        If he = "ND30" And Right$(s, 3) <> "./." Then
            ThemLoi kq, "xem", "ket", "Dấu kết thúc nội dung", Right$(s, 20), "Hết nội dung là ./.", 0, "than", r
        ElseIf he = "DANG" And Right$(s, 3) = "./." Then
            ThemLoi kq, "xem", "ket", "Dấu kết thúc nội dung", "./.", "Văn bản Đảng kết thúc bằng dấu chấm", 0, "than", r
        End If
    End If
    TimChu doc, kq, " điều ^#", "vien_dan", "Viện dẫn chưa viết hoa", "điều", "Điều, ví dụ: khoản 2 Điều 5"
    TimChu doc, kq, ChrW(208), "chu_d", "Chữ Đ gõ sai mã", "Ký tự lạ trông giống Đ", "Gõ lại chữ Đ bằng bộ gõ tiếng Việt"
End Sub

Private Function ChuTrong(ByVal s As String) As String
    ChuTrong = Trim$(Replace(Replace(Replace(s, vbCr, ""), Chr$(7), ""), ChrW(160), " "))
End Function

Private Sub TimChu(doc As Document, kq As Collection, ByVal tim As String, ByVal ma As String, ByVal ten As String, _
        ByVal dang As String, ByVal dung As String)
    Dim r As Range
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .Text = tim
        .MatchCase = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While r.Find.Execute
        ThemLoi kq, "xem", ma, ten, dang, dung, 0, "than", r.Duplicate
        r.Collapse wdCollapseEnd
    Loop
End Sub

Public Function NgayThieuSo0(ByVal s As String) As Boolean
    NgayThieuSo0 = MotSo(s, "ngày ", 9) Or MotSo(s, "tháng ", 2)
End Function

' Sau chữ tim là đúng một chữ số từ 1 đến lonNhat
Private Function MotSo(ByVal s As String, ByVal tim As String, ByVal lonNhat As Long) As Boolean
    Dim i As Long, a As String
    i = InStr(1, s, tim, vbBinaryCompare)
    If i = 0 Then Exit Function
    a = Mid$(s, i + Len(tim), 2) & " "
    MotSo = (Left$(a, 1) Like "[1-9]") And Not (Mid$(a, 2, 1) Like "#") And Val(Left$(a, 1)) <= lonNhat
End Function
