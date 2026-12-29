Option Explicit
' Vị trí các khối so với nhau, theo Mẫu 1.1 đến 1.10 Phụ lục III Nghị định 30 và Hướng dẫn 05-HD/VPTW.
' Quy định cứng: địa danh cùng dòng với số, "Nơi nhận" ngang chức vụ, trích yếu công văn cách số 6 pt,
' gạch đầu dòng Kính gửi thẳng nhau dưới dấu hai chấm. Các khoảng còn lại đo từ mẫu, chỉ báo khi sát quá.

' "khoảng tối thiểu|khoảng theo mẫu", tính bằng pt. Trống là không xét.
Private Function KhoangMau(ByVal he As String, ByVal s As String, ByVal truoc As String) As String
    Select Case s
        Case "KinhGui", "KinhTrinh", "TenLoai": KhoangMau = "10|" & IIf(he = "DANG", 18, 24)
        Case "ThamQuyen": KhoangMau = "5|18"
        Case "LenhBanHanh": KhoangMau = "8|12"
        Case "NoiDung", "CanCu", "MucLaMa", "Dieu", "KhoanTieuDe"
            Select Case truoc
                Case "KinhGui", "KinhTrinh", "KinhGuiMuc", "TrichYeu", "NamGach": KhoangMau = "5|12"
                Case "ThamQuyen", "LenhBanHanh": KhoangMau = "5|6"
            End Select
        Case "SoKyHieu": If truoc = "CoQuanBanHanh" Then KhoangMau = "4|8"
        Case "TrichYeuCongVan": If he = "ND30" And truoc = "SoKyHieu" Then KhoangMau = "4.5|6"
        Case "NoiNhan", "QuyenHan": KhoangMau = "8|12"
        Case "ChucVu": If truoc <> "QuyenHan" And truoc <> "ChucVu" Then KhoangMau = "8|12"
        Case "HoTen": If truoc = "QuyenHan" Or truoc = "ChucVu" Then KhoangMau = "40|60"
    End Select
End Function

' Có kq thì ghi lỗi, không thì sửa. DuyetKe gọi, vì đo phải mượn con trỏ và cần dàn trang trước.
Public Sub DuyetBoCuc(doc As Document, ByVal he As String, kq As Collection)
    Dim p As Paragraph, truoc As Paragraph, s As String, sTruoc As String, k As String
    Dim soVb As Paragraph, ngay As Paragraph, nhan As Paragraph, ky As Paragraph, gui As Paragraph, muc As New Collection
    Dim cuoi As Paragraph, ten As Paragraph
    For Each p In DoanVan(doc)
        If ChuTrong(p.Range.Text) <> "" Then
            s = CStr(p.Style)
            If Left$(s, 5) = he & " " Then s = Mid$(s, 6) Else s = ""
            k = KhoangMau(he, s, sTruoc)
            If k <> "" And Not truoc Is Nothing Then XetKhoang doc, p, truoc, s, k, kq
            If cuoi Is Nothing And (s = "NoiNhan" Or s = "QuyenHan" Or s = "ChucVu") Then Set cuoi = NgayTren(p)
            Select Case s
                Case "SoKyHieu": If soVb Is Nothing Then Set soVb = p
                Case "DiaDanh": If ngay Is Nothing Then Set ngay = p
                Case "NoiNhan": If nhan Is Nothing Then Set nhan = p
                Case "QuyenHan", "ChucVu": If ky Is Nothing Then Set ky = p
                Case "KinhGui", "KinhTrinh": If gui Is Nothing Then Set gui = p
                Case "KinhGuiMuc": muc.Add p
                Case "HoTen": If ten Is Nothing Then Set ten = p
            End Select
            Set truoc = p
            sTruoc = s
        End If
    Next
    If he = "ND30" Then NgangHang doc, soVb, ngay, "Địa danh, ngày tháng: lệch dòng với số", "Cùng một dòng với số, ký hiệu", kq
    NgangHang doc, nhan, ky, "Nơi nhận: lệch dòng với chức vụ", "Ngang hàng với quyền hạn, chức vụ người ký", kq
    If Not gui Is Nothing Then ThangHang doc, gui, muc, kq
    LienTrang doc, cuoi, ky, ten, kq
End Sub

' Đoạn có chữ nằm ngay trên khối ký. Trên đó là bảng số liệu thì lấy hàng cuối của bảng.
Public Function NgayTren(ByVal p As Paragraph) As Paragraph
    Dim i As Long
    If p.Range.Information(wdWithInTable) Then Set p = p.Range.Tables(1).Range.Paragraphs(1)
    For i = 1 To 20
        Set p = p.Previous
        If p Is Nothing Then Exit Function
        If ChuTrong(p.Range.Text) <> "" Or p.Range.Information(wdWithInTable) Then Exit For
    Next
    Set NgayTren = p
End Function

' Chức vụ, họ tên phải cùng trang với nhau và với dòng cuối của lời văn
Private Sub LienTrang(doc As Document, cuoi As Paragraph, ky As Paragraph, ten As Paragraph, kq As Collection)
    If cuoi Is Nothing Or ky Is Nothing Or ten Is Nothing Then Exit Sub
    If kq Is Nothing Then doc.Repaginate
    If ViTriChu(doc, cuoi.Range.End - 1, wdActiveEndPageNumber) = ViTriChu(doc, ten.Range.Start, wdActiveEndPageNumber) Then Exit Sub
    If kq Is Nothing Then
        GiuChuKy doc
        doc.Repaginate
    Else
        ThemLoi kq, "sai", "bo_cuc", "Khối ký: tách khỏi lời văn", "Nằm ở hai trang", "Cùng trang với đoạn cuối của lời văn", 0, "ky", ky.Range
    End If
End Sub

Private Function CaoDong(p As Paragraph) As Double
    CaoDong = p.Range.Font.Size
    If CaoDong > 72 Then CaoDong = 14       ' lẫn nhiều cỡ
    If p.LineSpacingRule = wdLineSpaceExactly Or p.LineSpacingRule = wdLineSpaceAtLeast Then
        CaoDong = p.LineSpacing
    Else
        CaoDong = CaoDong * 1.15 * p.LineSpacing / 12
    End If
End Function

Private Function DayDoan(doc As Document, p As Paragraph) As Double
    DayDoan = ViTriChu(doc, p.Range.End - 1, wdVerticalPositionRelativeToPage) + CaoDong(p)
End Function

' Khoảng trống phía trên p, tính cả đoạn trống và đường kẻ nằm giữa. -1000 là không đo được.
Private Function KhoangTren(doc As Document, p As Paragraph, truoc As Paragraph) As Double
    Dim q As Paragraph, o As Cell, day As Double, i As Long
    KhoangTren = -1000
    Set q = truoc
    If p.Range.Information(wdWithInTable) Then
        Set o = p.Range.Cells(1)
        If truoc.Range.Start < o.Range.Start Then           ' p đứng đầu ô: so với dòng chữ phía trên bảng
            If o.RowIndex > 1 Then Exit Function
            Set q = p.Range.Tables(1).Range.Paragraphs(1).Previous
            For i = 1 To 5
                If q Is Nothing Then Exit Function
                If ChuTrong(q.Range.Text) <> "" Then Exit For
                Set q = q.Previous
            Next
            If q Is Nothing Then Exit Function
            If q.Range.Information(wdWithInTable) Then Exit Function
        End If
        day = DayDoan(doc, q)
    ElseIf q.Range.Information(wdWithInTable) Then          ' ngay sau khối đầu: lấy đáy của ô thấp nhất
        If q.Range.Tables(1).Range.Paragraphs.Count > 40 Then Exit Function
        For Each q In truoc.Range.Tables(1).Range.Paragraphs
            If ChuTrong(q.Range.Text) <> "" Then
                If DayDoan(doc, q) > day Then day = DayDoan(doc, q)
            End If
        Next
        Set q = truoc
    Else
        day = DayDoan(doc, q)
    End If
    If ViTriChu(doc, q.Range.End - 1, wdActiveEndPageNumber) <> ViTriChu(doc, p.Range.Start, wdActiveEndPageNumber) Then Exit Function
    KhoangTren = ViTriChu(doc, p.Range.Start, wdVerticalPositionRelativeToPage) - day
End Function

Private Sub XetKhoang(doc As Document, p As Paragraph, truoc As Paragraph, ByVal s As String, ByVal k As String, kq As Collection)
    Dim cach As Double, dich As Double, m() As String, i As Long
    cach = KhoangTren(doc, p, truoc)
    dich = Val(Split(k, "|")(1))
    If cach < -900 Or cach >= Val(k) Then Exit Sub
    If Not kq Is Nothing Then
        m = Split(QuyTacCua(CStr(p.Style)), "|")
        If cach < 0 Then cach = 0
        ThemLoi kq, "sai", "bo_cuc", m(6) & IIf(s = "HoTen", ": chỗ ký hẹp", ": sát dòng trên"), "Cách " & Round(cach) & " pt", _
            "Cách khoảng " & dich & " pt, theo mẫu trình bày", 0, m(7), p.Range
        Exit Sub
    End If
    For i = 1 To 3      ' Word có thể chỉ lấy khoảng lớn hơn giữa hai đoạn, nên đặt xong phải đo lại
        If cach >= dich - 1 Then Exit For
        NoiTren p, dich - cach
        doc.Repaginate
        cach = KhoangTren(doc, p, truoc)
        If cach < -900 Then Exit For
    Next
End Sub

Private Sub NoiTren(p As Paragraph, ByVal them As Double)
    daDoi = True
    p.SpaceBeforeAuto = False
    p.SpaceBefore = p.SpaceBefore + them
End Sub

Private Sub NgangHang(doc As Document, a As Paragraph, b As Paragraph, ByVal ten As String, ByVal dung As String, kq As Collection)
    Dim lech As Double
    If a Is Nothing Or b Is Nothing Then Exit Sub
    If Not a.Range.Information(wdWithInTable) Or Not b.Range.Information(wdWithInTable) Then Exit Sub
    If a.Range.Tables(1).Range.Start <> b.Range.Tables(1).Range.Start Then Exit Sub
    If a.Range.Cells(1).RowIndex <> b.Range.Cells(1).RowIndex Then Exit Sub
    lech = ViTriChu(doc, a.Range.Start, wdVerticalPositionRelativeToPage) - ViTriChu(doc, b.Range.Start, wdVerticalPositionRelativeToPage)
    If Abs(lech) <= 4 Then Exit Sub         ' chữ cỡ 12 và 14 chung một dòng vẫn chênh vài pt
    If Not kq Is Nothing Then
        ThemLoi kq, "sai", "bo_cuc", ten, "Lệch " & Round(Abs(lech)) & " pt", dung, 0, Split(QuyTacCua(CStr(b.Style)), "|")(7), b.Range
    ElseIf lech > 0 Then
        NoiTren b, lech
    Else
        NoiTren a, -lech
    End If
End Sub

' Các gạch đầu dòng dưới Kính gửi. Mẫu in của Nghị định đặt lệch dấu hai chấm tới 9 mm nên cho lệch 10 mm.
Private Sub ThangHang(doc As Document, gui As Paragraph, muc As Collection, kq As Collection)
    Dim p As Paragraph, i As Long, dich As Double, dau As Double, x As Double, sai As Boolean
    i = InStr(1, gui.Range.Text, ":", vbBinaryCompare)
    ' công điện: dòng "[Cơ quan] điện:" dài ngắn tùy tên, gạch đầu dòng không theo dấu hai chấm
    If i = 0 Or muc.Count < 2 Or Not KhongDau(gui.Range.Text) Like "kinh *" Then Exit Sub
    If gui.Range.Information(wdWithInTable) Then Exit Sub
    dich = ViTriChu(doc, gui.Range.Start + i - 1, wdHorizontalPositionRelativeToPage) - gui.Range.Sections(1).PageSetup.LeftMargin
    dau = muc(1).LeftIndent + muc(1).FirstLineIndent
    For Each p In muc
        If p.Range.Information(wdWithInTable) Then Exit Sub
        x = p.LeftIndent + p.FirstLineIndent
        If p.Alignment = wdAlignParagraphCenter Or Abs(x - dau) > 3 Or Abs(x - dich) > MillimetersToPoints(10) Then sai = True
    Next
    If Not sai Then Exit Sub
    For Each p In muc
        If Not kq Is Nothing Then
            ThemLoi kq, "sai", "bo_cuc", "Danh sách kính gửi: gạch đầu dòng lệch", "Không thẳng hàng", _
                "Thẳng hàng với nhau, dưới dấu hai chấm", 0, "gui", p.Range
        Else
            daDoi = True
            p.Alignment = wdAlignParagraphLeft
            p.LeftIndent = dich + MillimetersToPoints(3)
            p.FirstLineIndent = -MillimetersToPoints(3)
        End If
    Next
End Sub
