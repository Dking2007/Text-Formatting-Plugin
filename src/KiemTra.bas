Option Explicit
' Chỉ đọc văn bản, không sửa gì. Khoảng cho phép nằm trong DuLieu (sinh từ khung/kiem_tra.py).
Private Const LOI_THAN As String = ",NoiDung,CanCu,Dieu,KhoanTieuDe,MucLaMa,"
Private Const TRON As Long = 9999999   ' Word trả số này khi một vùng có nhiều giá trị
Private Const PHONG As String = "Times New Roman"
Private diemTruoc As String, soDieu As Long, coKinhGui As Boolean, nhuTren As Range
Private canCuCuoi As Range, dongKy As Long, thuaLenh As Range
Private soMuc(1) As Long       ' số của mục "1.", "2." vừa gặp: 0 là lời văn, 1 là tiêu đề khoản
Private mienHocVi As Boolean   ' trường học, cơ sở y tế, viện, lực lượng vũ trang được ghi học vị
Private dieuGiao As Long       ' số của Điều giao trách nhiệm thi hành, để ghi "Như Điều ..."
Private coLoai As String       ' các thành phần đã gặp, để biết còn thiếu gì
Private gomDong As Collection  ' giãn dòng của từng đoạn lời văn, để biết cả văn bản có đều nhau không
Private coMau As Boolean       ' văn bản có chữ màu hoặc nền màu, không có thì khỏi hỏi từng đoạn

Public Function HeCua(doc As Document) As String
    Dim p As Paragraph, s As String
    For Each p In doc.Paragraphs
        s = Left$(CStr(p.Style), 5)
        If s = "ND30 " Or s = "DANG " Or s = "KHAC " Then
            HeCua = Left$(s, 4)
            Exit Function
        End If
    Next
End Function

Public Function KiemTraVanBan(doc As Document) As Collection
    Dim kq As New Collection, he As String
    he = HeCua(doc)
    ChonBo doc, he
    If he = "KHAC" Then
        KiemBia doc, kq
        Set KiemTraVanBan = kq
        Exit Function
    End If
    KiemTrang doc, IIf(he = "", "ND30", he), kq
    If he <> "" Then
        With doc.Content.Font
            coMau = (.Color <> wdColorAutomatic And .Color <> 0) Or .Shading.BackgroundPatternColor <> wdColorAutomatic
        End With
        KiemDoan doc, he, kq
        DuyetKe doc, he, kq
        KiemNoiDung doc, he, kq
    End If
    Set KiemTraVanBan = kq
End Function

Public Sub ThemLoi(kq As Collection, ByVal loai As String, ByVal ma As String, ByVal ten As String, _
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

Public Function Mm(ByVal pt As Double) As Double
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
    m = Split(LeApDung(he, ma), "|")
    If Mm(pt) < Val(m(0)) - 0.2 Or Mm(pt) > Val(m(1)) + 0.2 Then
        ThemLoi kq, "sai", "le_" & ma, ten, So(Mm(pt)) & " mm", Khoang(Val(m(0)), Val(m(1)), " mm"), Val(m(2)), "than", r
    End If
End Sub

Private Sub KiemSoTrang(doc As Document, kq As Collection)
    Dim f As Field, h As HeaderFooter, x As HeaderFooter, duoc As Double, i As Long
    If SoTrangDuoc(doc) Then duoc = 1       ' tool tự đánh số được
    For i = 1 To 6
        If i <= 3 Then Set x = doc.Sections(1).Headers(i) Else Set x = doc.Sections(1).Footers(i - 3)
        If x.Range.Fields.Count = 0 And SoTrangTay(x.Range.Text) Then
            ThemLoi kq, "xem", "so_trang", "Số trang gõ tay, trang nào cũng ghi giống nhau", ChuTrong(x.Range.Text), "Số tự động ở đầu trang, căn giữa, từ trang 2", duoc, "qh", _
                doc.Paragraphs(1).Range
            Exit Sub
        End If
    Next
    For Each x In doc.Sections(1).Footers
        For Each f In x.Range.Fields
            If f.Type = wdFieldPage Then
                ThemLoi kq, "xem", "so_trang", "Số trang ở cuối trang", "Cuối trang", "Đầu trang, căn giữa, từ trang 2", duoc, "qh", _
                    doc.Paragraphs(1).Range
                Exit Sub
            End If
        Next
    Next
    Set h = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    For Each f In h.Range.Fields
        If f.Type = wdFieldPage Then
            If doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = 0 Then
                ThemLoi kq, "xem", "so_trang", "Số trang hiện ở trang đầu", "Có", _
                    "Trang đầu không ghi số. Bật “Trang đầu khác” ở phần Đầu trang", duoc, "qh", doc.Paragraphs(1).Range
            End If
            Exit Sub
        End If
    Next
    ' Khung số trang có thể nằm trong hộp chữ, nên chỉ nhắc chứ không kết luận sai
    ThemLoi kq, "xem", "so_trang", "Chưa thấy số trang", "Không có ở đầu trang", "Đầu trang, căn giữa, từ trang 2", duoc, "qh", _
        doc.Paragraphs(1).Range
End Sub

' ---------- Từng đoạn theo style của khung ----------
' Một dòng quy tắc: cỡ từ|cỡ đến|đậm|nghiêng|căn lề|cỡ mặc định|tên|ô. Số -1 là không xét.
' Mọi đoạn trừ chữ trong bảng số liệu lớn: XetBang lo phần đó, hỏi Word từng ô thì mất cả chục giây
' shortcut: chỉ bỏ qua bảng trên 60 ô có kẻ khung, khi có văn bản đặt cả lời văn trong bảng như vậy thì phải xét kỹ hơn
Public Function DoanVan(doc As Document) As Collection
    Dim kq As New Collection, t As Table, tu As Long
    For Each t In doc.Tables
        If t.Range.Cells.Count > 60 Then
            If LaBangSoLieu(t) Then
                If t.Range.Start > tu Then ThemDoan kq, doc.Range(tu, t.Range.Start)
                tu = t.Range.End
            End If
        End If
    Next
    ThemDoan kq, doc.Range(tu, doc.Content.End)
    Set DoanVan = kq
End Function

Private Sub ThemDoan(kq As Collection, r As Range)
    Dim p As Paragraph
    For Each p In r.Paragraphs
        kq.Add p
    Next
End Sub

Private Sub KiemDoan(doc As Document, ByVal he As String, kq As Collection)
    Dim p As Paragraph, r As Range, tenStyle As String, truoc As String, q As String, m() As String
    Dim nho As New Collection, lon As New Collection, x As Double, coNho As Double, coLon As Double, daiNho As Long, daiLon As Long, dich As Double, l As clsLoi
    Set gomDong = New Collection
    For Each p In DoanVan(doc)
        tenStyle = CStr(p.Style)
        If tenStyle <> truoc Then
            q = QuyTac(tenStyle)
            If q <> "" Then m = Split(q, "|")
            truoc = tenStyle
        End If
        If q <> "" And p.Range.End - p.Range.Start > 1 And Not KhongCoChu(p) Then
            Set r = KiemMot(kq, he, tenStyle, m, p)
            If InStr(1, LOI_THAN, "," & Mid$(tenStyle, 6) & ",", vbBinaryCompare) > 0 Then
                x = r.Font.Size
                coNho = Val(m(0)): coLon = Val(m(1))
                If x = coNho Then
                    nho.Add r
                    daiNho = daiNho + r.End - r.Start
                ElseIf x = coLon Then
                    lon.Add r
                    daiLon = daiLon + r.End - r.Start
                End If
            End If
        End If
    Next
    KiemDongDeu kq
    ' Phụ lục I: cỡ chữ trong một văn bản phải thống nhất, nên theo cỡ có nhiều chữ hơn
    If daiNho + daiLon = 0 Or coNho = coLon Then Exit Sub
    dich = IIf(daiNho > daiLon, coNho, coLon)
    For Each l In kq
        If l.Ma = "co" And l.O = "than" And l.GiaTri >= coNho And l.GiaTri <= coLon Then l.GiaTri = dich
    Next
    If daiNho = 0 Or daiLon = 0 Then Exit Sub
    For Each r In IIf(daiNho > daiLon, lon, nho)
        ThemLoi kq, "sai", "co", "Lời văn: lẫn hai cỡ chữ", "Cỡ " & So(coNho) & " và " & So(coLon), "Một cỡ trong cả văn bản, ở đây là " & So(dich), dich, "than", r
    Next
End Sub

' Từng đoạn đều nằm trong khoảng cho phép nhưng đoạn thưa đoạn sít thì đưa về kiểu có nhiều chữ nhất
Private Sub KiemDongDeu(kq As Collection)
    Dim x As Variant, gt() As Double, dai() As Long, n As Long, i As Long, nhat As Long, l As clsLoi, r As Range
    If gomDong.Count > 0 Then
        ReDim gt(1 To gomDong.Count): ReDim dai(1 To gomDong.Count)
        For Each x In gomDong
            For i = 1 To n
                If Abs(gt(i) - x(0)) <= 0.2 Then Exit For
            Next
            If i > n Then n = i: gt(i) = x(0)
            dai(i) = dai(i) + x(2) - x(1)
        Next
        nhat = 1
        For i = 2 To n
            If dai(i) > dai(nhat) Then nhat = i
        Next
        For Each l In kq
            If l.Ma = "dong" Or l.Ma = "dong_dang" Then l.Ma = "dong": l.GiaTri = gt(nhat)
        Next
        If n > 1 Then
            For Each x In gomDong
                If Abs(x(0) - gt(nhat)) > 0.2 Then
                    Set r = x(3)
                    ThemLoi kq, "sai", "dong", "Lời văn: giãn dòng không đều", ChuLuat("NoiDung.dong", SoMay(x(0))), _
                        "Một kiểu trong cả văn bản, ở đây là " & ChuLuat("NoiDung.dong", SoMay(gt(nhat))), gt(nhat), "than", r
                End If
            Next
        End If
    End If
    Set gomDong = Nothing
End Sub

' Định dạng của một đoạn: phông, cỡ, đậm, nghiêng, căn, thụt, giãn. Nút kiểm tra và gợi ý khi soạn dùng chung hàm này.
Private Function KiemMot(kq As Collection, ByVal he As String, ByVal tenStyle As String, m() As String, p As Paragraph) As Range
    Dim r As Range, q As Range, i As Long
    Set r = p.Range
    r.MoveEnd wdCharacter, -1
    KiemChu kq, m, r
    If InStr(1, ",TenLoai,ThamQuyen,LenhBanHanh,SoKyHieu,DiaDanh,QuyenHan,ChucVu,HoTen,", "," & Mid$(tenStyle, 6) & ",", vbBinaryCompare) > 0 Then
        If r.Font.Underline <> 0 Then ThemLoi kq, "sai", "gach", m(6) & ": gạch chân", "Có gạch chân", "Không gạch chân", 0, m(7), r
    ElseIf tenStyle = "ND30 NoiDung" And KhongDau(Left$(r.Text, 9)) Like "dieu #*" Then
        ' Chỉ chữ "Điều 4." đậm, lời văn phía sau đứng, không đậm. Đậm hay nghiêng vài chữ thì là ý người soạn.
        If r.Font.Italic = True Then ThemLoi kq, "sai", "nghieng", m(6) & ": chữ nghiêng", "Nghiêng cả đoạn", "Đứng", 0, m(7), r
        i = InStr(1, r.Text, ". ", vbBinaryCompare)
        If r.Font.Bold = True And i > 0 And i < 10 And Right$(RTrim$(r.Text), 1) = "." Then
            Set q = r.Duplicate
            q.MoveStart wdCharacter, i
            ThemLoi kq, "sai", "dam", m(6) & ": chữ đậm", "Đậm cả câu", "Chỉ đậm chữ Điều và số", 0, m(7), q
        End If
    End If
    If InStr(1, ",NoiDung,CanCu,KhoanTieuDe,MucLaMa,TrichYeu,TrichYeuCongVan,KinhGui,KinhGuiMuc,NoiNhanMuc,", "," & Mid$(tenStyle, 6) & ",", vbBinaryCompare) > 0 Or tenStyle = "ND30 NoiNhan" Then
        If r.Font.Underline = wdUnderlineSingle Then ThemLoi kq, "sai", "gach", m(6) & ": gạch chân", "Gạch chân cả đoạn", "Không gạch chân", 0, m(7), r
        ' đậm vài chữ là nhấn mạnh, đậm cả một câu dài thì không
        If Right$(tenStyle, 8) = " NoiDung" And r.Font.Bold = True And Len(r.Text) > 80 And RTrim$(r.Text) Like "*[.;:]" And Not KhongDau(Left$(r.Text, 9)) Like "dieu #*" Then
            ThemLoi kq, "sai", "dam", m(6) & ": chữ đậm", "Đậm cả câu", "Không đậm", 0, m(7), r
        End If
    End If
    If Val(m(4)) >= 0 And p.Format.Alignment <> Val(m(4)) Then
        ThemLoi kq, "sai", "can", m(6) & ": căn lề", TenCan(p.Format.Alignment), TenCan(Val(m(4))), Val(m(4)), m(7), r
    End If
    If InStr(1, LOI_THAN, "," & Mid$(tenStyle, 6) & ",", vbBinaryCompare) > 0 Then KiemDangDoan kq, he, m, p, r
    Set KiemMot = r
End Function

' Kiểm riêng một đoạn, dùng khi đang soạn. Lỗi phải đọc cả văn bản mới biết (thiếu thành phần, số nhảy cóc, hai cỡ chữ lẫn nhau) thì không có ở đây.
' Phải gọi ChonBo trước.
Public Function KiemDoanNay(p As Paragraph) As Collection
    Dim kq As New Collection, ten As String, he As String, m() As String, s As String, q As Paragraph, l As clsLoi, i As Long
    ten = CStr(p.Style)
    he = Left$(ten, 4)
    If he = "KHAC" Then
        KiemDongBia kq, p
        Set KiemDoanNay = kq
        Exit Function
    End If
    s = ChuTrong(p.Range.Text)
    If QuyTac(ten) <> "" And s <> "" And Not KhongCoChu(p) Then
        m = Split(QuyTac(ten), "|")
        coMau = True
        KiemMot kq, he, ten, m, p
        If DoanMa(s) <> "" Then ThemLoi kq, "xem", "phong_cu", "Chữ bị vỡ do phông cũ hoặc dấu rời", Left$(s, 40), "Bấm Xử lý văn bản để tool chuyển", 1, "than", p.Range
        diemTruoc = "": Erase soMuc: soDieu = 0
        mienHocVi = MienHocVi1(p.Range.Document)
        KiemChuViet kq, he, Mid$(ten, 6), s, p
        If InStr(1, LOI_VAN, "," & Mid$(ten, 6) & ",", vbBinaryCompare) > 0 Then TimCachDoi p.Range.Document, kq, p
        ' cỡ chữ đưa về theo đoạn lời văn đứng trước, để cả văn bản một cỡ
        For Each l In kq
            If l.Ma = "co" And l.O = "than" Then
                Set q = p.Previous
                For i = 1 To 5
                    If q Is Nothing Then Exit For
                    If q.Style = ten And q.Range.Font.Size >= Val(m(0)) And q.Range.Font.Size <= Val(m(1)) Then
                        l.GiaTri = q.Range.Font.Size
                        Exit For
                    End If
                    Set q = q.Previous
                Next
            End If
        Next
    End If
    Set KiemDoanNay = kq
End Function

' Tên cơ quan nằm ở đầu văn bản
Private Function MienHocVi1(doc As Document) As Boolean
    Dim p As Paragraph, i As Long, bo As New Collection
    mienHocVi = False
    For Each p In doc.Paragraphs
        i = i + 1
        If i > 8 Then Exit For
        If CStr(p.Style) Like "* CoQuan*" Then KiemChuViet bo, Left$(CStr(p.Style), 4), Mid$(CStr(p.Style), 6), ChuTrong(p.Range.Text), p
    Next
    MienHocVi1 = mienHocVi
End Function

' Dòng chỉ có một ảnh thì không theo quy tắc của lời văn
' Đoạn chỉ có ảnh, dấu cách, ngắt dòng, dấu ghi chú: không có chữ nào để xét cỡ, và Word không cho đổi cỡ của dấu ghi chú
Public Function KhongCoChu(p As Paragraph) As Boolean
    Dim s As String, x As Variant
    s = p.Range.Text
    If Len(s) > 20 Then Exit Function
    For Each x In Array(vbCr, vbTab, " ", ChrW(160), ChrW(8203), Chr$(1), Chr$(2), Chr$(5), Chr$(7), Chr$(11), Chr$(12))
        s = Replace(s, x, "")
    Next
    If s <> "" Then
        If p.Range.InlineShapes.Count > 0 Then s = Replace(s, "/", "")      ' Word trả ảnh trong dòng thành dấu gạch chéo
    End If
    KhongCoChu = (s = "")
End Function

Private Sub KiemChu(kq As Collection, m() As String, r As Range)
    Dim x As Double, f As Font
    Set f = r.Font
    If CoPhongRieng(r) Then
        ThemLoi kq, "xem", "phong_cu", "Phông cũ hoặc phông ký hiệu", IIf(f.Name = "", "Nhiều phông", f.Name), _
            IIf(KieuPhong(f.Name) <> "" Or f.Name = "", "Bấm Chuyển phông cũ trước. Đổi thẳng phông thì chữ bị vỡ", "Phông ký hiệu, giữ nguyên"), IIf(KieuPhong(f.Name) <> "", 1, 0), m(7), r
    ElseIf f.Name <> PHONG Then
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
    If coMau Then
        If (f.Color <> wdColorAutomatic And f.Color <> 0) Or f.Shading.BackgroundPatternColor <> wdColorAutomatic Then
            ' chữ xám trong ô chưa điền và liên kết thì để nguyên
            If r.ContentControls.Count = 0 And r.ParentContentControl Is Nothing And r.Hyperlinks.Count = 0 Then
                ThemLoi kq, "sai", "mau", m(6) & ": màu chữ", "Chữ màu hoặc có nền màu", "Chữ đen, không nền màu", 0, m(7), r
            End If
        End If
    End If
End Sub

' Phông mã cũ (TCVN3, VNI) và phông ký hiệu: đổi sang Times New Roman là hỏng chữ
Public Function PhongRieng(ByVal s As String) As Boolean
    PhongRieng = s Like ".Vn*" Or s Like "VNI-*" Or KieuPhong(s) <> "" Or s Like "Symbol*" Or s Like "Wingdings*" Or s Like "Webdings*" Or s Like "Cambria Math*"
End Function

Public Function CoPhongRieng(r As Range) As Boolean
    Dim w As Range, c As Range
    If r.Font.Name <> "" Then
        CoPhongRieng = PhongRieng(r.Font.Name)
        Exit Function
    End If
    For Each w In r.Words
        If w.Font.Name <> "" Then
            If PhongRieng(w.Font.Name) Then CoPhongRieng = True
        Else
            For Each c In w.Characters
                If PhongRieng(c.Font.Name) Then CoPhongRieng = True
            Next
        End If
        If CoPhongRieng Then Exit Function
    Next
End Function

Private Function CoKhong(ByVal x As Long, ByVal co As String, ByVal khong As String) As String
    If x = TRON Then
        CoKhong = "Lẫn lộn"
    ElseIf x = 0 Then
        CoKhong = khong
    Else
        CoKhong = co
    End If
End Function

Public Function TenCan(ByVal x As Long) As String
    Select Case x
        Case wdAlignParagraphLeft: TenCan = "Căn trái"
        Case wdAlignParagraphCenter: TenCan = "Căn giữa"
        Case wdAlignParagraphRight: TenCan = "Căn phải"
        Case wdAlignParagraphJustify: TenCan = "Căn đều hai bên"
        Case Else: TenCan = "Kiểu khác"
    End Select
End Function

' Đoạn dưới cũng là lời văn mà không tự cách ra
Private Function SatDuoi(p As Paragraph) As Boolean
    Dim q As Paragraph
    Set q = p.Next
    If q Is Nothing Then Exit Function
    If Len(q.Range.Text) < 2 Or q.Range.Tables.Count > 0 Then Exit Function
    SatDuoi = q.SpaceBefore < 5.9
End Function

Private Sub KiemDangDoan(kq As Collection, ByVal he As String, m() As String, p As Paragraph, r As Range)
    Dim thut As Double, dong As Double, f As ParagraphFormat, x As String, giua As Boolean, i As Long
    If p.Range.Tables.Count > 0 Then Exit Sub             ' chữ trong bảng không theo quy tắc của lời văn
    Set f = p.Format             ' lấy một lần rồi đọc: hỏi thẳng Paragraph từng thứ thì chậm gấp trăm lần
    thut = Mm(f.FirstLineIndent)
    x = LuatGt("NoiDung.thut")
    If x <> "" Then
        If Abs(thut - Val(x)) > 0.3 Then ThemLoi kq, "sai", "thut", m(6) & ": thụt đầu dòng", So(thut) & " mm", So(Val(x)) & " mm", Val(x), m(7), r
    ElseIf thut < 9.8 Or thut > 12.9 Then
        ThemLoi kq, "sai", "thut", m(6) & ": thụt đầu dòng", So(thut) & " mm", "10 đến 12,7 mm", _
            IIf(he = "DANG", 10, 12.7), m(7), r
    End If
    x = LuatGt("NoiDung.cach")
    If x <> "" Then giua = GiuaLoiVan(p)
    If giua Then
        i = InStr(1, x, "/", vbBinaryCompare)
        If Abs(f.SpaceBefore - Val(x)) > 0.5 Or Abs(f.SpaceAfter - Val(Mid$(x, i + 1))) > 0.2 Then
            ThemLoi kq, "sai", "cach_bo", m(6) & ": cách đoạn", ChuLuat("NoiDung.cach", CachCua(f)), ChuLuat("NoiDung.cach", x), 1000 * Val(x) + Val(Mid$(x, i + 1)), m(7), r
        End If
    ElseIf f.SpaceBefore > 14 Or f.SpaceAfter > 14 Then
        ThemLoi kq, "sai", "khoang", m(6) & ": khoảng trước sau quá rộng", So(IIf(f.SpaceBefore > f.SpaceAfter, f.SpaceBefore, f.SpaceAfter)) & " pt", "Khoảng 6 pt, đều nhau", 6, m(7), r
    ElseIf f.SpaceAfter < 5.9 And SatDuoi(p) Then
        ThemLoi kq, "sai", "cach", m(6) & ": cách đoạn", So(f.SpaceAfter) & " pt", "Từ 6 pt", 6, m(7), r
    End If
    dong = DongCua(f)
    x = LuatGt("NoiDung.dong")
    If x <> "" Then
        If Abs(dong - Val(x)) > 0.2 Then ThemLoi kq, "sai", "dong", m(6) & ": giãn dòng", ChuLuat("NoiDung.dong", SoMay(dong)), ChuLuat("NoiDung.dong", x), Val(x), m(7), r
    ElseIf Not DongDat(he, dong, Val(m(5))) Then
        ThemLoi kq, "sai", IIf(he = "DANG", "dong_dang", "dong"), m(6) & ": giãn dòng", ChuLuat("NoiDung.dong", SoMay(dong)), _
            IIf(he = "DANG", "Chính xác 18 đến 22 pt", "Dòng đơn đến 1,5 dòng"), 0, m(7), r
    ElseIf Not gomDong Is Nothing Then
        gomDong.Add Array(dong, r.Start, r.End, r)
    End If
End Sub

' ---------- Những chỗ chỉ nhắc, không tự sửa ----------
Private Sub KiemNoiDung(doc As Document, ByVal he As String, kq As Collection)
    Dim cc As ContentControl, p As Paragraph, cuoi As Paragraph, s As String, ten As String, m() As String, r As Range
    Dim choBang As Range, ganTrongBang As Boolean, trongBang As Boolean, tren As String, hetBang As Long, gach As New Collection
    diemTruoc = "": Erase soMuc: soDieu = 0: coKinhGui = False: dongKy = 0: dieuGiao = 0: mienHocVi = False: coLoai = ","
    Set nhuTren = Nothing: Set canCuCuoi = Nothing: Set thuaLenh = Nothing
    For Each cc In doc.ContentControls
        If cc.ShowingPlaceholderText Then
            s = QuyTacCua(CStr(cc.Range.Paragraphs(1).Style))
            If s <> "" Then
                m = Split(s, "|")
                ThemLoi kq, "xem", "trong", m(6) & ": còn ô trống", cc.Range.Text, "Điền chữ vào ô, hoặc xóa ô", 0, m(7), cc.Range
            End If
        End If
    Next
    For Each p In DoanVan(doc)
        ten = CStr(p.Style)
        s = ChuTrong(p.Range.Text)
        trongBang = p.Range.Tables.Count > 0
        If Mid$(ten, 5) = " NoiDung" And Not trongBang And DauGach(s) <> "" Then
            gach.Add p
        ElseIf gach.Count > 0 And s <> "" Then
            XetGach kq, gach
            Set gach = New Collection
        End If
        If DoanMa(s) <> "" Then ThemLoi kq, "xem", "phong_cu", "Chữ bị vỡ do phông cũ hoặc dấu rời", Left$(s, 40), "Chuyển sang chữ Unicode, phông Times New Roman", 1, "than", p.Range
        If s = "" Then
            tren = ""
        ElseIf KeGoTay(p) Then
            ' DuyetKe đã báo
        ElseIf LaMucLuc(doc, p.Range) Then
            ' chữ do Word sinh ra
        ElseIf Left$(ten, 5) = he & " " Then
            KiemChuViet kq, he, Mid$(ten, 6), s, p
            If InStr(1, LOI_VAN, "," & Mid$(ten, 6) & ",", vbBinaryCompare) > 0 Then TimCachDoi doc, kq, p
            If Mid$(ten, 6) = "NoiDung" And Not trongBang Then
                Set cuoi = p
                If BiNgat(tren, s) Then ThemLoi kq, "xem", "ngat_dong", "Câu bị ngắt thành nhiều đoạn", Left$(s, 40), "Nối vào đoạn đứng trước", 1, "than", p.Range
                tren = s
            Else
                tren = ""
            End If
            ' lời văn đứng sau bảng số liệu thì ô cuối của bảng không phải chỗ sót
            If trongBang Then                    ' hai bảng khác nhau thì không tính là nằm cạnh
                If Not choBang Is Nothing Then
                    If choBang.Start >= p.Range.Tables(1).Range.Start Then BaoChuaGan kq, choBang
                End If
                hetBang = p.Range.Tables(1).Range.End
            End If
            Set choBang = Nothing
            ganTrongBang = trongBang
        ElseIf trongBang And ganTrongBang And p.Range.ListFormat.ListType <> 0 Then
            ThemLoi kq, "xem", "tu_dong", "Đánh số tự động, chưa kiểm", Left$(s, 40), _
                "Đổi thành số gõ tay thì tool mới kiểm được. Mục lục trỏ tới số này phải cập nhật lại", 1, "nhan", p.Range
        ElseIf trongBang Then
            ' Bảng số liệu thì không cần gắn loại. Chỉ báo dòng nằm cạnh thành phần đã nhận ra, như khối đầu và khối ký
            tren = ""
            If (ganTrongBang And p.Range.Start < hetBang) Or KhongDau(s) Like "noi nhan*" Then
                BaoChuaGan kq, p.Range
            Else
                Set choBang = p.Range
            End If
            ganTrongBang = False
        Else
            tren = ""
            Set choBang = Nothing
            ganTrongBang = False
            If p.Range.ListFormat.ListType <> 0 Then
                ThemLoi kq, "xem", "tu_dong", "Đánh số tự động, chưa kiểm", Left$(s, 40), _
                    "Đổi thành số gõ tay thì tool mới kiểm được. Mục lục trỏ tới số này phải cập nhật lại", 1, "than", p.Range
            ElseIf LaTenBang(s) Then
                Bao1 kq, "bang_ten", "Tên bảng viết chưa đúng", s, ChuDung(he, "bang_ten", s), "than", p.Range
            Else
                BaoChuaGan kq, p.Range
            End If
        End If
    Next
    XetGach kq, gach
    KetLoGic kq, doc
    KiemMauThuan kq, doc
    KiemBangSo kq, doc
    KiemThieu kq, doc, he
    KiemToSang kq, doc
    KiemBang kq, doc
    KiemAnh kq, doc
    KiemTrangCuoi kq, doc
    If Not cuoi Is Nothing Then
        s = ChuTrong(cuoi.Range.Text)
        Set r = cuoi.Range
        If he = "ND30" And Right$(s, 3) <> "./." Then
            ThemLoi kq, "xem", "ket", "Dấu kết thúc nội dung", Right$(s, 20), "Hết nội dung là ./.", 0, "than", r
        ElseIf he = "DANG" And Right$(s, 3) = "./." Then
            ThemLoi kq, "xem", "ket", "Dấu kết thúc nội dung", "./.", "Văn bản Đảng kết thúc bằng dấu chấm", 0, "than", r
        End If
    End If
    s = doc.Content.Text
    If s Like "* điều #*" Then TimChu doc, kq, " điều ^#", "vien_dan", "Viện dẫn chưa viết hoa", "điều", "Điều, ví dụ: khoản 2 Điều 5"
    If InStr(1, s, ChrW(208), vbBinaryCompare) > 0 Then TimChu doc, kq, ChrW(208), "chu_d", "Chữ Đ gõ sai mã", "Ký tự lạ trông giống Đ", "Gõ lại chữ Đ bằng bộ gõ tiếng Việt"
End Sub

' ---------- Lỗi trong lời văn của từng thành phần: chỉ báo, vì sửa là đổi chữ ----------

Private Sub Bao1(kq As Collection, ByVal ma As String, ByVal ten As String, ByVal dang As String, ByVal dung As String, ByVal o As String, r As Range)
    ThemLoi kq, "xem", ma, ten, Left$(dang, 60), dung, 0, o, r
End Sub

' Đoạn trên chưa hết câu mà đoạn này mở đầu bằng chữ thường: thường là chữ chép từ PDF
Private Function BiNgat(ByVal tren As String, ByVal s As String) As Boolean
    Dim c As String
    If Len(tren) < 30 Or InStr(1, ".;:!?/", Right$(tren, 1), vbBinaryCompare) > 0 Or LCase$(s) Like "?[).] *" Then Exit Function
    c = Left$(s, 1)
    BiNgat = (LCase$(c) = c And UCase$(c) <> c)
End Function

' "1.Rà soát" thiếu dấu cách, "3." đứng ngay sau "1."
Private Sub KiemSoMuc(kq As Collection, ByVal s As String, p As Paragraph, ByVal cap As Long)
    Dim i As Long, n As Long, c As String
    i = 1
    Do While Mid$(s, i, 1) Like "#"
        i = i + 1
    Loop
    If i = 1 Or i > 3 Or Mid$(s, i, 1) <> "." Then Exit Sub
    c = Mid$(s, i + 1, 1)
    If LCase$(c) <> UCase$(c) Then
        Bao1 kq, "cach_muc", "Thiếu dấu cách sau số mục", Left$(s, 30), "Có một dấu cách sau dấu chấm, ví dụ: 1. Nội dung", "than", p.Range
    ElseIf c <> " " Then
        Exit Sub
    End If
    n = CLng(Left$(s, i - 1))
    If soMuc(cap) > 0 And n > soMuc(cap) + 1 And n < soMuc(cap) + 5 Then
        Bao1 kq, "so_muc", "Thứ tự mục: thiếu " & (soMuc(cap) + 1) & ".", n & ". đứng ngay sau " & soMuc(cap) & ".", "", "than", p.Range
    End If
    soMuc(cap) = n
    If cap = 1 Then soMuc(0) = 0
    diemTruoc = ""
End Sub

Private Sub KiemChuViet(kq As Collection, ByVal he As String, ByVal loai As String, ByVal s As String, p As Paragraph)
    Dim k As String, i As Long, j As Long, t As String
    k = KhongDau(s)
    If loai = "NoiDung" Or loai = "KhoanTieuDe" Then KiemSoMuc kq, s, p, IIf(loai = "KhoanTieuDe", 1, 0)
    If loai = "Dieu" Or loai = "Chuong" Or loai = "MucLaMa" Or k Like "dieu #*" Then Erase soMuc: diemTruoc = ""
    coLoai = coLoai & loai & ","
    ' Khung in hoa bằng định dạng thì chữ gõ thường vẫn hiện hoa, không tính là lỗi
    If InStr(1, ",CoQuanChuQuan,CoQuanBanHanh,TenLoai,ThamQuyen,LenhBanHanh,QuyenHan,ChucVu,TenChuong,MucLaMa,", "," & loai & ",", vbBinaryCompare) > 0 And ChuDung(he, "chua_hoa", s) <> "" Then
        If p.Range.Font.AllCaps = 0 Then Bao1 kq, "chua_hoa", Split(QuyTacCua(he & " " & loai), "|")(6) & " chưa viết hoa", s, UCase$(s), Split(QuyTacCua(he & " " & loai), "|")(7), p.Range
    End If
    If he = "ND30" And (loai = "MucLaMa" Or loai = "KhoanTieuDe") And ChuDung(he, "dau_muc", s) <> "" Then
        Bao1 kq, "dau_muc", "Sau số đề mục phải là dấu chấm", Left$(s, 30), Left$(ChuDung(he, "dau_muc", s), 30), "than", p.Range
    End If
    If loai = "NoiDung" And LaTenBang(s) Then Bao1 kq, "bang_ten", "Tên bảng viết chưa đúng", s, ChuDung(he, "bang_ten", s), "than", p.Range
    If loai = "NoiDung" And ChuDung(he, "dau_diem", s) <> "" Then Bao1 kq, "dau_diem", "Sau chữ điểm phải là dấu )", Left$(s, 30), Left$(ChuDung(he, "dau_diem", s), 30), "than", p.Range
    Select Case loai
        Case "CoQuanBanHanh", "CoQuanChuQuan"
            If k Like "truong *" Or k Like "hoc vien*" Or k Like "dai hoc*" Or k Like "benh vien*" Or k Like "vien *" Or k Like "trung tam y te*" _
                Or k Like "tram y te*" Or k Like "cong an *" Or k Like "bo chi huy*" Or k Like "*quan khu*" Or k Like "*su doan*" Then mienHocVi = True
        Case "QuocHieu"
            If he = "ND30" And s <> "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" And s <> "CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM" Then
                Bao1 kq, "quoc_hieu", "Quốc hiệu viết chưa đúng", s, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "qh", p.Range
            End If
        Case "TieuNgu"
            If s <> "Độc lập - Tự do - Hạnh phúc" Then
                Bao1 kq, "tieu_ngu", "Tiêu ngữ viết chưa đúng", s, "Độc lập - Tự do - Hạnh phúc, gạch nối có cách hai bên", "qh", p.Range
            End If
        Case "SoKyHieu"
            t = GonSo(s)
            If t <> s Then Bao1 kq, "so_cach", "Số, ký hiệu thừa dấu cách", s, t, "so", p.Range
            s = t
            k = KhongDau(s)
            If k Like "so: #/*" Or k Like "so #-*" Then Bao1 kq, "so_0", "Số thiếu số 0", s, "Số dưới 10 thêm số 0 ở trước", "so", p.Range
            If ChuDung(he, "so_hoa", s) <> "" Then Bao1 kq, "so_hoa", "Ký hiệu chưa viết hoa", s, ChuDung(he, "so_hoa", s), "so", p.Range
            If he = "ND30" And s Like "*/CV-*" Then Bao1 kq, "so_cv", "Ký hiệu công văn thừa chữ CV", s, "Công văn không ghi CV, ví dụ: 05/UBND-VP", "so", p.Range
        Case "DiaDanh"
            If DiaDanhHoa(s) <> s Then Bao1 kq, "dia_danh", "Địa danh chưa viết hoa", s, DiaDanhHoa(s), "ngay", p.Range
            If NgayThieuSo0(s) Then Bao1 kq, "ngay", "Ngày, tháng thiếu số 0", s, "Ngày dưới 10 và tháng 1, 2 có số 0 ở trước", "ngay", p.Range
            If InStr(k, ", ngay") = 0 Then Bao1 kq, "phay", "Thiếu dấu phẩy sau địa danh", s, "Ví dụ: Hà Nội, ngày 05 tháng 01 năm 2026", "ngay", p.Range
            If he = "ND30" And k Like "*thang 0[3-9]*" Then Bao1 kq, "thang_0", "Tháng thừa số 0", s, "Chỉ tháng 1 và 2 bắt buộc có số 0 ở trước", "ngay", p.Range
        Case "TrichYeuCongVan"
            If he = "ND30" And Left$(s, 3) <> "V/v" And k Like "v/v*" Then Bao1 kq, "vv", "Trích yếu công văn", s, "Bắt đầu bằng V/v", "trich", p.Range
        Case "TrichYeu"
            If he = "ND30" And ChuDung(he, "trich_yeu", s) <> "" Then Bao1 kq, "trich_yeu", "Trích yếu viết chưa đúng", s, "Ghi “Về việc”, không viết tắt V/v, không có dấu chấm cuối", "trich", p.Range
            If he = "ND30" And Len(s) > 15 And UCase$(s) = s And LCase$(s) <> s Then
                thanBai = p.Range.Document.Range(p.Range.End, p.Range.Document.Content.End).Text      ' khối đầu hay gõ "Ubnd xã an mẫu", không dùng để dò tên
                t = ChuDung(he, "trich_hoa", s)
                If t <> "" Then
                    Bao1 kq, "trich_hoa", "Trích yếu viết hoa toàn bộ, đổi sang chữ thường rồi xem lại tên riêng", s, t, "trich", p.Range
                Else
                    Bao1 kq, "trich_hoa", "Trích yếu viết hoa toàn bộ, có tên riêng chưa chắc", s, "Ghi chữ thường, chỉ viết hoa đầu câu và tên riêng. Chỗ này bạn tự gõ lại", "trich", p.Range
                End If
            End If
        Case "NoiNhan"
            If ChuDung(he, "nhan_de", s) <> "" Then Bao1 kq, "nhan_de", "Chữ “Nơi nhận:” viết chưa đúng", s, "Nơi nhận:", "nhan", p.Range
        Case "KinhGui", "KinhTrinh"
            coKinhGui = True
            If KinhGuiDung(s) <> s Then Bao1 kq, "kinh_gui", "Kính gửi viết chưa đúng", s, KinhGuiDung(s), "gui", p.Range
        Case "CanCu"
            If Right$(s, 1) <> ";" And Right$(s, 1) <> "." Then Bao1 kq, "can_cu", "Dấu cuối dòng căn cứ", Right$(s, 30), "Dấu ; ở mỗi dòng, dòng cuối là dấu chấm", "can", p.Range
            If he = "ND30" And ChuDung(he, "can_cu_gach", s) <> "" Then Bao1 kq, "can_cu_gach", "Căn cứ thừa gạch đầu dòng", Left$(s, 30), "Mỗi căn cứ một dòng, không có gạch đầu dòng", "can", p.Range
            If ChuDung(he, "can_cu_luat", s) <> "" Then Bao1 kq, "can_cu_luat", "Tên loại văn bản chưa viết hoa", Left$(s, 30), Left$(ChuDung(he, "can_cu_luat", s), 30), "can", p.Range
            If Right$(s, 1) = "." And Not p.Next Is Nothing Then
                If CStr(p.Next.Style) = he & " CanCu" Then Bao1 kq, "can_cu", "Dấu cuối dòng căn cứ", Right$(s, 30), "Dấu ; ở mỗi dòng, chỉ dòng cuối là dấu chấm", "can", p.Range
            End If
            Set canCuCuoi = p.Range
        Case "NoiDung", "Dieu"
            If Left$(p.Range.Text, 1) = " " Or Left$(p.Range.Text, 1) = vbTab Or Left$(p.Range.Text, 1) = ChrW(160) Then
                Bao1 kq, "cach_dau", "Thụt dòng bằng dấu cách", "Có dấu cách hoặc tab ở đầu đoạn", "Đầu đoạn không có dấu cách, thụt dòng bằng định dạng", "than", p.Range
            End If
            If ChuDung(he, "dieu_cham", s) <> "" Then Bao1 kq, "dieu_cham", "Sau số Điều phải là dấu chấm", Left$(s, 20), Left$(ChuDung(he, "dieu_cham", s), 20), "than", p.Range
            If soDieu > 0 And diemTruoc = "" And s Like "A. *" And Not p.Next Is Nothing Then
                If KhongDau(ChuTrong(p.Next.Range.Text)) Like "b[,.)] *" Then Bao1 kq, "diem_a", "Dấu sau số khoản, chữ điểm", Left$(s, 20), "Khoản ghi 1. và điểm ghi a)", "than", p.Range
            End If
            If soDieu > 0 And ChuDung(he, "dau_khoan", s) <> "" And (diemTruoc = "" Or Not s Like "#*") Then
                Bao1 kq, "dau_khoan", "Dấu sau số khoản, chữ điểm", Left$(s, 20), "Khoản ghi 1. và điểm ghi a)", "than", p.Range
            End If
            If k Like "dieu #*" Then
                i = Val(Mid$(k, 6))
                If soDieu > 0 And i > soDieu + 1 Then
                    Bao1 kq, "so_dieu", "Số Điều không liên tục", "Điều " & i & " đứng sau Điều " & soDieu, "", "than", p.Range
                End If
                soDieu = i
                If k Like "*trach nhiem*" Then dieuGiao = i
                If loai = "NoiDung" And (k Like "dieu #. *" Or k Like "dieu ##. *") Then
                    j = p.Range.Start + InStr(1, p.Range.Text, ".", vbBinaryCompare)
                    If p.Range.Document.Range(p.Range.Start, j).Font.Bold <> True Then
                        ThemLoi kq, "sai", "dieu_dam", "Chữ “Điều ...” chưa đậm", Left$(s, 20), "Chữ Điều và số thứ tự viết đậm", 0, "than", p.Range.Document.Range(p.Range.Start, j)
                    End If
                End If
            End If
            If LCase$(s) Like "?) *" Then
                t = "abcdđeghiklmnopqrstuvxy"
                j = InStr(1, t, LCase$(Left$(s, 1)), vbBinaryCompare)
                If diemTruoc <> "" Then i = InStr(1, t, diemTruoc, vbBinaryCompare) Else i = 0
                If i > 0 And j > i + 1 Then Bao1 kq, "diem", "Thứ tự điểm: thiếu " & Mid$(t, i + 1, 1) & ")", Mid$(t, j, 1) & ") đứng ngay sau " & diemTruoc & ")", "", "than", p.Range
                If j > 0 Then diemTruoc = Mid$(t, j, 1)
            End If
        Case "ChucVu"
            dongKy = dongKy + 1
            If k Like "tl *" Or k Like "kt *" Or k Like "tm *" Or k Like "tuq *" Then
                Bao1 kq, "ky_cham", "Thiếu dấu chấm sau " & UCase$(Left$(s, InStr(s, " ") - 1)), s, "Ví dụ: TL. GIÁM ĐỐC, KT. GIÁM ĐỐC", "ky", p.Range
            ElseIf KyDinh(s) Then
                Bao1 kq, "ky_cham", "Thiếu dấu cách sau dấu chấm", s, "Ví dụ: TL. GIÁM ĐỐC, KT. GIÁM ĐỐC", "ky", p.Range
            End If
            If k Like "tl[. ]*" And InStr(p.Range.Text, Chr$(11)) = 0 Then Set thuaLenh = p.Range
        Case "HoTen"
            t = BoHocVi(s)
            If UCase$(t) = t And LCase$(t) <> t Then Bao1 kq, "ten_hoa", "Tên người ký viết hoa toàn bộ", s, "Chỉ viết hoa chữ cái đầu mỗi tiếng", "ky", p.Range
            If t <> s And Not mienHocVi Then
                Bao1 kq, "hoc_vi", "Có học vị trước tên người ký", s, "Chỉ ghi họ tên. Trường học, cơ sở y tế, viện, lực lượng vũ trang được ghi", "ky", p.Range
            End If
        Case "NoiNhanMuc"
            If ChuDung(he, "nhan_gach", s) <> "" Then Bao1 kq, "nhan_gach", "Nơi nhận thiếu gạch đầu dòng", s, ChuDung(he, "nhan_gach", s), "nhan", p.Range
            If k Like "*nhu tren*" Then Set nhuTren = p.Range
            If k Like "- luu*" Then
                If he = "ND30" And Not (k Like "- luu:*") Then Bao1 kq, "luu", "Dòng Lưu thiếu dấu hai chấm", s, "- Lưu: VT, đơn vị soạn thảo.", "nhan", p.Range
                If ChuDung(he, "luu_vt", s) <> "" Then Bao1 kq, "luu_vt", "Chữ viết tắt VT chưa viết hoa", s, ChuDung(he, "luu_vt", s), "nhan", p.Range
                If Right$(s, 1) <> "." Then Bao1 kq, "luu_cham", "Dòng Lưu thiếu dấu chấm", s, "Dòng cuối của Nơi nhận kết thúc bằng dấu chấm", "nhan", p.Range
            ElseIf k Like "- ?*" And InStr(1, ";:", Right$(s, 1), vbBinaryCompare) = 0 And Not p.Next Is Nothing Then
                ' tên nơi nhận dài gõ thành hai đoạn thì dòng sau không có gạch đầu dòng
                If Left$(ChuTrong(p.Next.Range.Text), 1) = "-" Then Bao1 kq, "nhan_phay", "Nơi nhận thiếu dấu chấm phẩy", s, "Mỗi dòng nơi nhận kết thúc bằng dấu ;", "nhan", p.Range
            End If
    End Select
End Sub

' "BẢNG 1: kết quả": chữ BẢNG viết hoa mà phần tên thì không
Private Function LaTenBang(ByVal s As String) As Boolean
    LaTenBang = s Like "BẢNG #*[:.] ?*" And Len(s) < 200 And UCase$(s) <> s
End Function

' Dấu đầu dòng của đoạn: "-", "+", "*" (mọi dấu lạ khác), "" là không có
Public Function DauGach(ByVal s As String) As String
    Dim c As String
    If Len(s) < 4 Or InStr(1, " " & vbTab, Mid$(s, 2, 1), vbBinaryCompare) = 0 Then Exit Function
    c = Left$(s, 1)
    If c = "-" Or c = "+" Then
        DauGach = c
    ElseIf InStr(1, "*" & ChrW(8226) & ChrW(9679) & ChrW(9642) & ChrW(9632) & ChrW(8211) & ChrW(8212) & ChrW(9658) & ChrW(10146) & ChrW(183) & ChrW(&HF0B7) & ChrW(&HF0A7) & ChrW(&HF0D8), c, vbBinaryCompare) > 0 Then
        DauGach = "*"
    End If
End Function

' Các dòng liệt kê liền nhau dùng chung một dấu "-". Dấu "+" chỉ để lại khi là cấp hai, nằm dưới một dòng khác.
Private Sub XetGach(kq As Collection, gach As Collection)
    Dim p As Paragraph, s As String, d As String, tren As String, cong As Long, coGach As Boolean, dauNhom As String, doi As Boolean
    For Each p In gach
        d = DauGach(ChuTrong(p.Range.Text))
        If dauNhom = "" Then dauNhom = d
        If d = "+" Then cong = cong + 1
        If d = "-" Then coGach = True
    Next
    For Each p In gach
        s = ChuTrong(p.Range.Text)
        d = DauGach(s)
        If d = "+" Then
            doi = (dauNhom = "+") Or (cong = 1 And Not coGach And Right$(tren, 1) <> ":")
        ElseIf d = "*" Then
            tren = s
            doi = Not (KhongDau(s) Like "? ghi chu*" Or KhongDau(s) Like "? luu y*" Or (gach.Count = 1 And Right$(s, 1) = ":"))
        Else
            tren = s
            doi = False
        End If
        If doi Then Bao1 kq, "gach_dau", "Dấu đầu dòng không thống nhất", s, "Dùng dấu - cho các dòng liệt kê, dấu + cho cấp dưới", "than", p.Range
    Next
End Sub

Private Sub BaoChuaGan(kq As Collection, r As Range)
    If InStr(1, LTrim$(Replace(r.Text, vbTab, "   ")), "   ", vbBinaryCompare) > 0 Then
        ThemLoi kq, "xem", "hai_cot", "Hai cột căn bằng tab, dấu cách", Left$(ChuTrong(r.Text), 40), _
            "Đưa vào bảng hai cột ẩn viền thì tool mới căn được từng cột", 0, "than", r
        Exit Sub
    End If
    ThemLoi kq, "xem", "chua_gan", "Đoạn chưa rõ loại, chưa kiểm", Left$(ChuTrong(r.Text), 40), _
        "Bấm Gắn loại trên tab rồi chọn loại của đoạn này", 0, "than", r
End Sub

' So với khung: văn bản có Quốc hiệu và số ký hiệu thì phải đủ các thành phần còn lại
Private Sub KiemThieu(kq As Collection, doc As Document, ByVal he As String)
    Dim x As Variant, m() As String, ten As String, p As Paragraph, i As Long
    If InStr(1, coLoai, ",QuocHieu,", vbBinaryCompare) = 0 Or InStr(1, coLoai, ",SoKyHieu,", vbBinaryCompare) = 0 Then Exit Sub
    For Each p In doc.Paragraphs
        i = i + 1
        If Mid$(CStr(p.Style), 6) = "TenLoai" Then ten = KhongDau(ChuTrong(p.Range.Text))
        If ten <> "" Or i > 60 Then Exit For
    Next
    For Each x In Array("CoQuanBanHanh|tên cơ quan ban hành|cq", "TieuNgu|Tiêu ngữ|qh", "DiaDanh|địa danh, ngày tháng|ngay", "TrichYeu|trích yếu nội dung|trich", _
            "ChucVu|chức vụ người ký|ky", "HoTen|họ tên người ký|ky", "NoiNhanMuc|nơi nhận|nhan")
        m = Split(x, "|")
        If InStr(1, coLoai, "," & m(0), vbBinaryCompare) > 0 Then
            ' có rồi; TrichYeu gồm cả trích yếu công văn
        ElseIf m(0) = "TieuNgu" And he = "DANG" Then
        ElseIf m(0) = "DiaDanh" And ten Like "bien ban*" Then
        ElseIf m(0) = "TrichYeu" And (ten Like "giay *" Or ten Like "phieu *" Or ten Like "thu *") Then
        Else
            ThemLoi kq, "xem", "thieu", "Chưa thấy " & m(1), "Khung của loại văn bản này có " & m(1), _
                "Thêm vào, hoặc bấm Gắn loại nếu đã có mà tool chưa nhận ra", 0, m(2), doc.Range(0, 0)
        End If
    Next
    For Each x In PhanBatBuoc()
        If InStr(1, coLoai, "," & x & ",", vbBinaryCompare) = 0 Then
            ten = LCase$(Split(QuyTacCua(he & " " & x), "|")(6))
            If Not CoMuc(kq, "thieu|Chưa thấy " & ten) And Not (x Like "TrichYeu*" And InStr(1, coLoai, ",TrichYeu", vbBinaryCompare) > 0) Then
                ThemLoi kq, "xem", "thieu", "Chưa thấy " & ten, "Văn bản nào trong bộ chuẩn cũng có " & ten, _
                    "Thêm vào, hoặc bấm Gắn loại nếu đã có mà tool chưa nhận ra", 0, "than", doc.Range(0, 0)
            End If
        End If
    Next
End Sub

' Chỗ tô sáng thường là đánh dấu của người soạn, nên chỉ bỏ khi người dùng bấm
Private Sub KiemToSang(kq As Collection, doc As Document)
    Dim r As Range, i As Long
    If doc.Content.HighlightColorIndex = 0 Then Exit Sub
    Set r = doc.Content
    r.Find.ClearFormatting
    r.Find.Highlight = True
    Do While i < 200
        If Not r.Find.Execute(FindText:="", Forward:=True, Wrap:=wdFindStop) Then Exit Do
        If r.End <= r.Start Then Exit Do
        ThemLoi kq, "xem", "to_sang", "Còn chỗ tô sáng", Left$(ChuTrong(r.Text), 40), "Xem xong thì bấm sửa để bỏ tô sáng, chữ không đổi", 1, "than", r.Duplicate
        r.Collapse wdCollapseEnd
        i = i + 1
    Loop
End Sub

' Những lỗi chỉ thấy khi đã đọc hết văn bản
Private Sub KetLoGic(kq As Collection, doc As Document)
    Dim l As clsLoi, diem As String, muc As String, dieu As String, t As String, d As Long, m As Double
    For Each l In kq
        If l.Ma = "diem" Or l.Ma = "so_muc" Or l.Ma = "so_dieu" Then
            If l.Ma = "so_dieu" And dieu = "" Then dieu = DanhLai(doc, "so_dieu", False, d, m)
            If l.Ma = "diem" And diem = "" Then diem = DanhLai(doc, "diem", False, d, m)
            If l.Ma = "so_muc" And muc = "" Then muc = DanhLai(doc, "so_muc", False, d, m)
            t = IIf(l.Ma = "diem", diem, IIf(l.Ma = "so_muc", muc, dieu))
            If Left$(t, 1) = "!" Then
                l.Dung = "Văn bản có chỗ viện dẫn tới số này nên tool không tự đánh lại. Bạn sửa cả hai chỗ"
            Else
                l.GiaTri = 1
                l.Dung = "Bấm sửa để đánh lại liền nhau: " & Left$(t, 60)
            End If
        End If
    Next
    If Not nhuTren Is Nothing And Not coKinhGui And InStr(1, KhongDau(doc.Content.Text), "duoc cu den", vbBinaryCompare) = 0 Then       ' giấy giới thiệu: nơi được cử đến là "như trên"
        Bao1 kq, "nhu_tren", "Có “Như trên” nhưng không có Kính gửi", "- Như trên;", IIf(dieuGiao > 0, "- Như Điều " & dieuGiao & ";", "Ghi tên nơi nhận cụ thể"), "nhan", nhuTren
        If dieuGiao > 0 Then kq(kq.Count).GiaTri = IIf(dieu = "", dieuGiao, 0)
        If dieu <> "" Then kq(kq.Count).Dung = "Đánh lại số Điều trước, rồi mới ghi - Như Điều ..."
    End If
    If Not canCuCuoi Is Nothing Then
        If Right$(ChuTrong(canCuCuoi.Text), 1) = ";" Then
            Bao1 kq, "can_cu_cuoi", "Dòng căn cứ cuối", "Kết thúc bằng ;", "Dòng cuối kết thúc bằng dấu chấm", "can", canCuCuoi
        End If
    End If
    If Not thuaLenh Is Nothing And dongKy = 1 Then
        Bao1 kq, "thua_lenh", "Ký thừa lệnh thiếu chức vụ người ký", thuaLenh.Text, "Dòng dưới TL. ghi chức vụ của người ký", "ky", thuaLenh
    End If
End Sub

Private Sub KiemBang(kq As Collection, doc As Document)
    Dim t As Table, a As Long, b As Long, lap As Long, s As String
    For Each t In doc.Tables
        If LaBangSoLieu(t) Then
            s = XetBang(t, False)
            If s <> "" Then ThemLoi kq, "sai", "bang_chu", "Bảng: chữ không đồng nhất", s, "Times New Roman, một cỡ chữ, mỗi cột một kiểu căn lề", 0, "than", t.Range
        End If
        If LaBangSoLieu(t) Then
            If TranLe(t) Then ThemLoi kq, "sai", "bang_rong", "Bảng tràn lề", "Rộng hơn phần chữ", "Vừa khít hai lề", 0, "than", t.Range
        End If
        lap = -1
        On Error Resume Next      ' bảng có ô gộp dọc không cho đọc từng hàng
        a = doc.Range(t.Range.Start, t.Range.Start).Information(wdActiveEndPageNumber)
        b = t.Range.Information(wdActiveEndPageNumber)
        lap = t.Rows(1).HeadingFormat
        On Error GoTo 0
        If b > a And lap = 0 And Not LaKhoiKy(t) Then
            ThemLoi kq, "xem", "bang", "Bảng sang trang không lặp tiêu đề", "Trang " & a & " đến " & b, "Hàng đầu lặp lại ở mỗi trang", 1, "than", t.Range
        End If
    Next
End Sub

' Đo bằng hàng đầu
Public Function TranLe(t As Table) As Boolean
    Dim c As Cell, ps As PageSetup, rong As Double
    For Each c In t.Range.Cells
        If c.RowIndex > 1 Then Exit For
        If c.Width < 9000 Then rong = rong + c.Width
    Next
    Set ps = t.Range.Sections(1).PageSetup
    TranLe = ps.TextColumns.Count = 1 And rong > ps.PageWidth - ps.LeftMargin - ps.RightMargin - ps.Gutter + 14    ' 14: lề trong hai ô ngoài cùng nhô ra
End Function

' Dòng trống, ngắt trang ở cuối đẩy ra thêm trang không có chữ
Public Sub KiemTrangCuoi(kq As Collection, doc As Document)
    Dim p As Paragraph, cuoi As Paragraph, i As Long
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    For i = 1 To 500
        If ChuTrong(p.Range.Text) <> "" Then Exit For
        If p.Range.ShapeRange.Count > 0 Or p.Range.Start <= doc.Sections(doc.Sections.Count).Range.Start Then Exit Sub
        Set cuoi = p
        Set p = p.Previous
    Next
    If cuoi Is Nothing And InStr(1, p.Range.Text, Chr$(12), vbBinaryCompare) = 0 Then Exit Sub
    ' lấy ký tự đứng trước dấu hết đoạn: ngắt trang dính cuối đoạn làm dấu đó rơi sang trang sau
    i = p.Range.Start + Len(RTrim$(Replace(Replace(p.Range.Text, vbCr, ""), Chr$(12), "")))
    If i > p.Range.End - 1 Then i = p.Range.End - 1
    If doc.Range(i, i).Information(wdActiveEndPageNumber) < doc.Range(doc.Content.End - 1, doc.Content.End - 1).Information(wdActiveEndPageNumber) Then
        If cuoi Is Nothing Then Set cuoi = p
        ThemLoi kq, "xem", "trang_trang", "Trang trắng ở cuối", "Có trang không có chữ", "Bỏ dòng trống và ngắt trang thừa", 1, "than", cuoi.Range
    End If
End Sub

Private Sub KiemAnh(kq As Collection, doc As Document)
    Dim h As InlineShape
    For Each h In doc.InlineShapes
        If XetAnh(h, False) Then ThemLoi kq, "sai", "anh", "Ảnh rộng quá lề hoặc bị che mất", "Không hiện đủ", "Nằm trọn trong lề, hiện đủ", 0, "than", h.Range
    Next
End Sub

Private Function LaKhoiKy(t As Table) As Boolean
    Dim p As Paragraph
    For Each p In t.Range.Paragraphs
        If CStr(p.Style) Like "* ChucVu" Then
            LaKhoiKy = True
            Exit Function
        End If
    Next
End Function

' Bảng có kẻ khung, không phải bảng dàn khối đầu hay khối ký
Public Function LaBangSoLieu(t As Table) As Boolean
    Dim s As String
    If t.Borders.Enable = 0 Then Exit Function
    s = CStr(t.Range.Paragraphs(1).Style)
    LaBangSoLieu = Not (s Like "ND30 *" Or s Like "DANG *") Or s Like "* NoiDung"
End Function

Public Function ChuTrong(ByVal s As String) As String
    ChuTrong = Trim$(Replace(Replace(Replace(Replace(s, vbCr, ""), Chr$(7), ""), Chr$(12), ""), ChrW(160), " "))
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

' Hai dấu cách trở lên ở giữa câu. Mỗi chỗ là một vùng riêng để bấm là tới đúng chỗ
Private Sub TimCachDoi(doc As Document, kq As Collection, p As Paragraph)
    Dim r As Range, a As Long, b As Long, dau As Long, s As String
    s = p.Range.Text
    a = InStr(1, s, "  ", vbBinaryCompare)
    If a = 0 Then Exit Sub
    dau = p.Range.Start
    Set r = p.Range
    If Len(s) = r.End - dau Then             ' vị trí chữ khớp với văn bản thì tự tính, lệnh Tìm của Word chậm hơn nhiều
        Do While a > 0
            b = a
            Do While Mid$(s, b, 1) = " "
                b = b + 1
            Loop
            If a > 1 Then Bao1 kq, "cach_doi", "Thừa dấu cách giữa câu", Mid$(Left$(s, Len(s) - 1), IIf(a > 12, a - 12, 1), b - a + 24), "Giữa hai chữ chỉ có một dấu cách", "than", doc.Range(dau + a - 1, dau + b - 1)
            a = InStr(b, s, "  ", vbBinaryCompare)
        Loop
        Exit Sub
    End If
    r.Find.ClearFormatting
    Do While r.Find.Execute(FindText:="  ", MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop)
        If r.Start >= p.Range.End Then Exit Do
        r.MoveEndWhile " "
        If r.Start > dau Then                ' dấu cách ở đầu đoạn là mục khác
            a = IIf(r.Start - 12 < dau, dau, r.Start - 12)
            b = IIf(r.End + 12 > p.Range.End - 1, p.Range.End - 1, r.End + 12)
            Bao1 kq, "cach_doi", "Thừa dấu cách giữa câu", doc.Range(a, b).Text, "Giữa hai chữ chỉ có một dấu cách", "than", r.Duplicate
        End If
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
