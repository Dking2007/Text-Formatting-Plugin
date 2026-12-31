Option Explicit
' Độ dài đường kẻ dưới tên cơ quan, trích yếu (1/3 đến 1/2 dòng chữ), tiêu ngữ và tiêu đề Đảng (bằng dòng chữ).
' Đo được nét vẽ rời và viền của đoạn trống ngay dưới. Gạch chân hoặc gõ dãy ---- là sai kiểu.
Private xTrai As Double, xPhai As Double, yDong As Double   ' vị trí dòng chữ vừa đo, tính từ mép giấy, đơn vị pt
Private yNet As Double                                      ' vị trí nét vẽ vừa tìm thấy
Private xNet As Double                                      ' điểm giữa của nét vẽ đó
Private soNet As Long                                       ' số nét vẽ đã biết là của thành phần nào

' Có kq thì ghi lỗi vào kq. kq là Nothing thì sửa các đường kẻ sai độ dài.
Public Sub DuyetKe(doc As Document, ByVal he As String, kq As Collection, Optional ByVal boCuc As Boolean)
    Dim cu As Range, ve As Boolean, so As Long, loi As String, l As clsLoi
    soNet = 0
    Set cu = doc.ActiveWindow.Selection.Range
    ve = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    doc.Repaginate               ' vừa đổi chữ mà không dàn trang lại thì Word trả vị trí cũ
    If he = "ND30" Then QuocHieuMotDong doc, kq     ' nới cột trước, vì bề rộng cột quyết định chỗ đặt đường kẻ
    If Err.Number = 0 Then DuyetDoan doc, he, kq
    If Err.Number = 0 And (boCuc Or Not kq Is Nothing) Then DuyetBoCuc doc, he, kq
    so = Err.Number
    loi = Err.Description
    cu.Select                    ' trả con trỏ về chỗ cũ dù đo có hỏng
    Application.ScreenUpdating = ve
    On Error GoTo 0
    If so <> 0 Then Err.Raise so, , loi
    If kq Is Nothing Then Exit Sub
    ' Còn hình chưa rõ của ai thì có thể chính là đường kẻ đang tìm: không vẽ thêm kẻo thành hai đường
    If SoHinh(doc) > soNet Then
        For Each l In kq
            If l.Ma = "ke" And l.GiaTri = 1 Then l.GiaTri = 0
        Next
    End If
End Sub

' Phải hỏi qua vùng chọn: hỏi qua Range thì Word trả lẫn lộn, có chữ tính như đoạn căn trái
Public Function ViTriChu(doc As Document, ByVal cho As Long, ByVal gi As Long) As Double
    doc.ActiveWindow.Selection.SetRange cho, cho
    ViTriChu = doc.ActiveWindow.Selection.Information(gi)
End Function

' Quốc hiệu bị rớt xuống hai dòng vì ô bên phải hẹp. Có kq thì ghi lỗi, không thì chia lại hai cột.
Private Sub QuocHieuMotDong(doc As Document, kq As Collection)
    Dim p As Paragraph, q As Paragraph, c As Cell, t As Table, tong As Double, phai As Double, co As Double, giua As Double
    For Each q In doc.Paragraphs
        If CStr(q.Style) = "ND30 QuocHieu" Then
            Set p = q
            Exit For
        End If
    Next
    If p Is Nothing Then Exit Sub
    If Abs(ViTriChu(doc, p.Range.End - 1, wdVerticalPositionRelativeToPage) - ViTriChu(doc, p.Range.Start, wdVerticalPositionRelativeToPage)) < 4 Then Exit Sub
    If p.Range.Information(wdWithInTable) And InStr(1, p.Range.Text, Chr$(11), vbBinaryCompare) = 0 Then
        Set c = p.Range.Cells(1)
        Set t = p.Range.Tables(1)
        If t.Uniform And c.ColumnIndex = t.Columns.Count Then
            If t.Columns.Count = 3 Then giua = 12       ' cột đệm trống giữa hai khối
            If t.Columns.Count = 2 Or (giua > 0 And CotTrong(t, 2)) Then
                co = p.Range.Font.Size
                If co > 13 Then co = 13
                ' 20,86 là bề rộng câu Quốc hiệu đậm ở cỡ 1, tính từ file phông Times New Roman
                phai = 20.86 * co + c.LeftPadding + c.RightPadding + p.LeftIndent + p.RightIndent + Abs(p.FirstLineIndent) + 4
                With p.Range.Sections(1).PageSetup
                    tong = .PageWidth - .LeftMargin - .RightMargin
                End With
                If tong - phai - giua < 140 Then Set t = Nothing      ' cột trái còn dưới 5 cm thì không tự chia
            Else
                Set t = Nothing
            End If
        Else
            Set t = Nothing
        End If
    End If
    If Not kq Is Nothing Then
        If t Is Nothing Then
            ThemLoi kq, "xem", "mot_dong", "Quốc hiệu: bị rớt dòng", "2 dòng", "Nằm trên một dòng. Nới ô bên phải hoặc giảm cỡ chữ xuống 12", 0, "qh", p.Range
        Else
            ThemLoi kq, "sai", "mot_dong", "Quốc hiệu: bị rớt dòng", "2 dòng", "Nằm trên một dòng, tool nới ô bên phải", 0, "qh", p.Range
        End If
    ElseIf Not t Is Nothing Then
        daDoi = True
        t.AllowAutoFit = False
        t.PreferredWidthType = wdPreferredWidthPoints
        t.PreferredWidth = tong
        t.Columns(1).Width = tong - phai - giua
        If giua > 0 Then t.Columns(2).Width = giua
        t.Columns(t.Columns.Count).Width = phai
        doc.Repaginate
    End If
End Sub

Private Function CotTrong(t As Table, ByVal cot As Long) As Boolean
    Dim o As Cell
    For Each o In t.Columns(cot).Cells
        If ChuTrong(o.Range.Text) <> "" Then Exit Function
    Next
    CotTrong = True
End Function

Private Sub DuyetDoan(doc As Document, ByVal he As String, kq As Collection)
    Dim p As Paragraph, s As String, sau As String, rong As Double, x As Double
    For Each p In doc.Paragraphs
        s = CStr(p.Style)
        If Left$(s, 5) = he & " " Then
            s = Mid$(s, 6)
            If s = "NoiDung" Or s = "CanCu" Or s = "Dieu" Then Exit For     ' hết phần đầu văn bản
            If (he = "ND30" And (s = "CoQuanBanHanh" Or s = "TieuNgu" Or s = "TrichYeu")) Or (he = "DANG" And s = "QuocHieu") Then
                x = RongChu(doc, p.Range)
                If x > rong Then rong = x
                sau = ""
                If Not p.Next Is Nothing Then sau = CStr(p.Next.Style)
                If sau <> he & " " & s Then
                    ' đo không được (đang xem ở chế độ Web, Nháp) thì bỏ qua, không đoán
                    If rong > 20 Then XetKe doc, p, s, rong, kq
                    rong = 0
                End If
            End If
        End If
    Next
End Sub

' Bề rộng của dòng dài nhất trong đoạn
Private Function RongChu(doc As Document, r As Range) As Double
    Dim w As Range, t As Range, y As Double, a As Double, b As Double, dau As Double, yTruoc As Double
    yTruoc = -1000
    For Each w In r.Words
        Set t = w.Duplicate
        t.MoveEndWhile " " & ChrW(160) & vbCr & Chr$(7) & Chr$(11), wdBackward
        If t.End > t.Start Then
            y = ViTriChu(doc, t.Start, wdVerticalPositionRelativeToPage)
            a = ViTriChu(doc, t.Start, wdHorizontalPositionRelativeToPage)
            b = ViTriChu(doc, t.End, wdHorizontalPositionRelativeToPage)
            If Abs(y - yTruoc) > 4 Then
                dau = a
                yTruoc = y
            End If
            If b - dau > RongChu Then
                RongChu = b - dau
                xTrai = dau
                xPhai = b
            End If
        End If
    Next
    yDong = yTruoc
End Function

Private Sub XetKe(doc As Document, p As Paragraph, ByVal loai As String, ByVal rong As Double, kq As Collection)
    Dim ke As Paragraph, net As Shape, dai As Double, dich As Double, tu As Double, den As Double, m() As String
    Dim suaDuoc As Boolean, le As Double, dung As String, tay As String, co As Double
    If loai = "TieuNgu" Or loai = "QuocHieu" Then
        dich = 1: tu = 0.9: den = 1.1: dung = "Dài bằng dòng chữ"
    Else
        dich = 0.4: tu = 0.32: den = 0.52: dung = "1/3 đến 1/2 dòng chữ"
    End If
    Set ke = DoanKe(p)
    If Not ke Is Nothing Then
        dai = KhungRong(ke) - ke.LeftIndent - ke.RightIndent
        suaDuoc = True
    Else
        Set net = NetDuoi(doc, p)
        If Not net Is Nothing Then
            dai = net.Width
            suaDuoc = True
            soNet = soNet + 1
            If kq Is Nothing Then
                co = p.Range.Font.Size
                If co > 72 Then co = 14
                le = yDong + co * 1.15 + 1       ' chữ đã thu nhỏ mà nét còn ở chỗ cũ thì đè lên dòng dưới
                If yNet > le + 1 Then
                    net.Top = net.Top + le - yNet
                    daDoi = True
                End If
                le = (xTrai + xPhai) / 2         ' vừa chia lại cột hay đổi cỡ chữ thì nét lệch khỏi giữa dòng chữ
                If net.Left > -999000 And Abs(xNet - le) > 5 Then
                    net.Left = net.Left + le - xNet
                    daDoi = True
                End If
            End If
        ElseIf p.Format.Borders(wdBorderBottom).LineStyle <> wdLineStyleNone Then
            dai = KhungRong(p) - p.LeftIndent - p.RightIndent
        ElseIf KeGoTay(p.Next) Then
            tay = Left$(ChuTrong(p.Next.Range.Text), 20)
        ElseIf p.Range.Font.Underline <> wdUnderlineNone Then
            tay = "Gạch chân chữ"
        End If
    End If
    If dai >= rong * tu And dai <= rong * den Then Exit Sub
    If Not kq Is Nothing Then
        m = Split(QuyTacCua(CStr(p.Style)), "|")
        If tay <> "" Then
            ThemLoi kq, "xem", "ke", m(6) & ": đường kẻ sai kiểu", tay, "Bỏ đi, vẽ đường kẻ nét liền " & LCase$(dung), 2, m(7), p.Range
        ElseIf dai = 0 Then
            ThemLoi kq, "xem", "ke", m(6) & ": chưa thấy đường kẻ", "Không có, hoặc vẽ kiểu tool không nhận ra", dung, 1, m(7), p.Range
        Else
            ThemLoi kq, IIf(suaDuoc, "sai", "xem"), "ke", m(6) & ": độ dài đường kẻ", Round(dai / rong * 100) & "% dòng chữ", dung, 0, m(7), p.Range
        End If
    ElseIf suaDuoc Then
        daDoi = True
        If Not ke Is Nothing Then
            le = (KhungRong(ke) - rong * dich) / 2
            If le < 0 Then le = 0
            ke.FirstLineIndent = 0
            ke.LeftIndent = le
            ke.RightIndent = le
        Else
            If net.Left > -999000 Then net.Left = net.Left + (dai - rong * dich) / 2    ' số âm lớn là căn giữa sẵn
            net.Width = rong * dich
        End If
    End If
End Sub

' Số nét vẽ, nhóm hình, hình tự do trên trang đầu
Private Function SoHinh(doc As Document) As Long
    Dim sh As Shape, la As Boolean
    For Each sh In doc.Shapes
        la = False
        On Error Resume Next
        la = (sh.Type = 9 Or sh.Type = 5 Or sh.Type = 6 Or sh.Type = 20 Or sh.Connector) And sh.Anchor.Information(wdActiveEndPageNumber) = 1
        On Error GoTo 0
        If la Then SoHinh = SoHinh + 1
    Next
End Function

' Đặt đường kẻ nét liền dưới p, bỏ gạch chân và dãy gạch cũ. DuyetKe chỉnh độ dài sau. Trả về dãy gạch đã xóa, "" nếu phải chèn đoạn mới.
Public Function VeKe(doc As Document, ByVal he As String, p As Paragraph) As String
    Dim q As Paragraph, r As Range, st As Style, cach As Double, cho As Long
    daDoi = True
    cach = p.SpaceAfter
    If KeGoTay(p.Next) Then
        Set q = p.Next
        Set r = doc.Range(q.Range.Start, q.Range.End - 1)
        VeKe = r.Text
        r.Text = ""
    Else
        cho = p.Range.End - 1
        doc.Range(cho, cho).InsertAfter vbCr
        ' chèn xong thì p gộp cả đoạn mới, p.Next là dòng chữ kế tiếp: phải tìm lại theo vị trí
        Set p = doc.Range(cho, cho).Paragraphs(1)
        Set q = doc.Range(cho + 1, cho + 1).Paragraphs(1)
        If Loi1(q.Range) <> "" Then Err.Raise 1000, , "Không đặt được đường kẻ ở đây."
    End If
    p.Range.Font.Underline = wdUnderlineNone
    On Error Resume Next
    Set st = doc.Styles(he & " Ke")
    On Error GoTo 0
    If st Is Nothing Then
        Set st = doc.Styles.Add(he & " Ke", wdStyleTypeParagraph)
        st.Font.AllCaps = False                ' không gán BaseStyle = "", xem TaoStyle
        With st.ParagraphFormat
            .LeftIndent = 0: .RightIndent = 0: .FirstLineIndent = 0
            .SpaceBeforeAuto = False: .SpaceAfterAuto = False
        End With
    End If
    q.Style = he & " Ke"
    q.Range.Font.Size = 1
    q.Range.Font.Underline = wdUnderlineNone
    q.Alignment = wdAlignParagraphLeft
    q.LineSpacingRule = wdLineSpaceSingle
    q.SpaceBefore = 2
    p.SpaceAfter = 0
    q.SpaceAfter = IIf(p.Range.Information(wdWithInTable), 4, 12)
    If cach > q.SpaceAfter Then q.SpaceAfter = cach
    With q.Format.Borders(wdBorderTop)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth075pt
        .Color = wdColorBlack
    End With
End Function

' q là dãy ---- hoặc ____ gõ ngay dưới thành phần phải có đường kẻ
Public Function KeGoTay(q As Paragraph) As Boolean
    Dim s As String
    If q Is Nothing Then Exit Function
    If Not ChiGom(ChuTrong(q.Range.Text), "-_= " & ChrW(8211) & ChrW(8212)) Then Exit Function
    If q.Previous Is Nothing Then Exit Function
    s = CStr(q.Previous.Style)
    KeGoTay = (s = "ND30 CoQuanBanHanh" Or s = "ND30 TieuNgu" Or s = "ND30 TrichYeu" Or s = "DANG QuocHieu")
End Function

' Đoạn trống có viền ngay dưới p, trong cùng một ô.
' Phải đọc Format.Borders: với đoạn cuối ô, Paragraph.Borders trả viền của ô bảng
Private Function DoanKe(p As Paragraph) As Paragraph
    Dim q As Paragraph, i As Long, trongBang As Boolean
    trongBang = p.Range.Information(wdWithInTable)
    Set q = p
    For i = 1 To 3
        Set q = q.Next
        If q Is Nothing Then Exit Function
        If q.Range.Information(wdWithInTable) <> trongBang Then Exit Function
        If trongBang Then
            If q.Range.Start >= p.Range.Cells(1).Range.End Then Exit Function
        End If
        If ChuTrong(q.Range.Text) = "" Then
            If q.Format.Borders(wdBorderTop).LineStyle <> wdLineStyleNone Or q.Format.Borders(wdBorderBottom).LineStyle <> wdLineStyleNone Then
                Set DoanKe = q
                Exit Function
            End If
        ElseIf Not (CStr(q.Style) Like "* KemTheo") Then
            Exit Function
        End If
    Next
End Function

Private Function KhungRong(p As Paragraph) As Double
    Dim c As Cell, ps As PageSetup
    If p.Range.Information(wdWithInTable) Then
        Set c = p.Range.Cells(1)
        KhungRong = c.Width - c.LeftPadding - c.RightPadding
    Else
        Set ps = p.Range.Sections(1).PageSetup
        KhungRong = ps.PageWidth - ps.LeftMargin - ps.RightMargin
    End If
End Function

' Nét vẽ nằm ngang ngay dưới dòng chữ vừa đo
Private Function NetDuoi(doc As Document, p As Paragraph) As Shape
    Dim sh As Shape, laNet As Boolean, co As Double, trang As Long
    co = p.Range.Font.Size
    If co > 72 Then co = 14
    trang = p.Range.Information(wdActiveEndPageNumber)
    For Each sh In doc.Shapes
        laNet = False
        On Error Resume Next         ' ảnh, hộp chữ, nhóm hình không có đủ các thuộc tính này
        laNet = (sh.Type = 9 Or sh.Connector) And sh.Height < 3 And sh.Width > 8
        If laNet Then laNet = (sh.Anchor.Information(wdActiveEndPageNumber) = trang)
        If laNet Then laNet = DungCho(doc, sh, co)
        If Err.Number <> 0 Then laNet = False
        On Error GoTo 0
        If laNet Then
            Set NetDuoi = sh
            Exit Function
        End If
    Next
End Function

' Vị trí nét vẽ tính theo mép giấy, lề, cột, ô hoặc đoạn, tùy cách neo
Private Function DungCho(doc As Document, sh As Shape, ByVal co As Double) As Boolean
    Dim r As Range, ps As PageSetup, c As Cell, d As Cell, x As Double, y As Double, xO As Double, yO As Double, rongO As Double, trongO As Boolean
    Set r = doc.Range(sh.Anchor.Paragraphs(1).Range.Start, sh.Anchor.Paragraphs(1).Range.Start)
    Set ps = r.Sections(1).PageSetup
    xO = ps.LeftMargin
    rongO = ps.PageWidth - ps.LeftMargin - ps.RightMargin
    trongO = r.Information(wdWithInTable)
    If trongO Then
        Set c = r.Cells(1)
        xO = xO + c.Range.Tables(1).Rows.LeftIndent
        For Each d In c.Range.Tables(1).Range.Cells
            If d.RowIndex = c.RowIndex And d.ColumnIndex < c.ColumnIndex Then xO = xO + d.Width
        Next
        rongO = c.Width
        yO = ViTriChu(doc, c.Range.Start, wdVerticalPositionRelativeToPage)
    End If
    Select Case sh.RelativeVerticalPosition
        Case 0: y = ps.TopMargin
        Case 1: y = 0
        Case Else: y = ViTriChu(doc, r.Start, wdVerticalPositionRelativeToPage)
    End Select
    y = y + sh.Top
    yNet = y
    If Not DuoiChu(y, co) Then
        If Not trongO Or sh.RelativeVerticalPosition > 1 Then Exit Function
        yNet = yO + sh.Top
        If Not DuoiChu(yNet, co) Then Exit Function        ' neo "bố trí trong ô" thì tính từ mép ô
    End If
    If sh.Left < -999000 Then
        x = xO + rongO / 2
    Else
        Select Case sh.RelativeHorizontalPosition
            Case 0: x = ps.LeftMargin
            Case 1: x = 0
            Case 3: x = ViTriChu(doc, r.Start, wdHorizontalPositionRelativeToPage)
            Case Else: x = xO
        End Select
        x = x + sh.Left + sh.Width / 2
    End If
    DungCho = (x > xTrai - 15 And x < xPhai + 15)
    If Not DungCho And trongO And sh.Left > -999000 Then
        x = xO + sh.Left + sh.Width / 2
        DungCho = (x > xTrai - 15 And x < xPhai + 15)
    End If
    xNet = x
End Function

Private Function DuoiChu(ByVal y As Double, ByVal co As Double) As Boolean
    DuoiChu = (y > yDong + co * 0.7 And y < yDong + co * 1.2 + 14)
End Function
