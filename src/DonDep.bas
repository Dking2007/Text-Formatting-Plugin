Option Explicit
' Dọn khoảng trắng. Dòng chưa gắn loại mà có tab hay ba dấu cách liền thì để nguyên, vì khoảng trắng có thể đang giữ bố cục.
Public Const LOI_VAN As String = ",NoiDung,CanCu,Dieu,KhoanTieuDe,MucLaMa,KinhGui,KinhGuiMuc,TenLoai,TrichYeu,NoiNhan,NoiNhanMuc,ChucVu,HoTen,"

Public Function DonVanBan(doc As Document, n As Long) As String
    Dim p As Paragraph, he As String, s As String, trong As Collection, xoa As New Collection, van As New Collection, ngat As New Collection, ten As New Collection, t As String, i As Long, k As Long
    Dim truocOk As Boolean, ok As Boolean, q As Paragraph, loi As String, thongMinh As Boolean
    he = HeCua(doc)
    If he = "KHAC" Then Exit Function          ' dòng trống trên bìa là cách trình bày
    Set trong = New Collection
    For Each p In doc.Paragraphs
        s = CStr(p.Style)
        ok = Left$(s, 5) = he & " " And Not p.Range.Information(wdWithInTable)
        If Right$(s, 3) = " Ke" Then
            ' đường kẻ nằm trong một đoạn trống, phải xét trước kẻo bị dọn như dòng trống
        ElseIf p.Range.Text = vbCr And Not p.Range.Information(wdWithInTable) Then
            ' dòng trống đang neo hình hoặc ghi chú thì để lại, xóa là mất theo; các dòng trống quanh nó vẫn dọn
            If p.Range.ShapeRange.Count + p.Range.Comments.Count = 0 Then trong.Add p
        Else
            If truocOk And ok Then
                For Each q In trong
                    xoa.Add q
                Next
            End If
            Set trong = New Collection
            truocOk = ok
            If s Like he & " CoQuan*" And InStr(1, p.Range.Text, "[", vbBinaryCompare) = 0 Then ten.Add p       ' ô chờ điền thì Word không cho sửa
            If Left$(s, 5) = he & " " And InStr(1, LOI_VAN, "," & Mid$(s, 6) & ",", vbBinaryCompare) > 0 Then
                van.Add p
                If Mid$(s, 6) = "NoiDung" And InStr(1, p.Range.Text, Chr$(11), vbBinaryCompare) > 0 And Not p.Range.Information(wdWithInTable) Then ngat.Add p
            ElseIf Left$(s, 5) <> he & " " Then
                If CachThua(p.Range.Text) Then van.Add p
            End If
        End If
    Next
    MoDau doc, "Dọn khoảng trắng"
    ' Bật tùy chọn này thì Word tự xóa thêm dấu cách khi xóa chữ, dễ dính hai từ vào nhau
    thongMinh = Options.SmartCutPaste
    Options.SmartCutPaste = False
    On Error GoTo Hong
    For Each p In van
        If DonDoan(doc, p) > 0 Then n = n + 1: daDoi = True
    Next
    For k = ngat.Count To 1 Step -1
        n = n + NgatThanhDoan(doc, ngat(k))
    Next
    For Each p In ten
        s = p.Range.Text
        t = GiuTen(s)
        For i = 1 To Len(s)
            If Mid$(s, i, 1) <> Mid$(t, i, 1) Then
                For k = 0 To 3                 ' ô điền trong khung chiếm thêm vị trí mà không có chữ
                    If doc.Range(p.Range.Start + i - 1 + k, p.Range.End).Text = Mid$(s, i) Then
                        If ThayMot(doc, p, i + k, " ", ChrW(160)) Then n = n + 1
                        Exit For
                    End If
                Next
            End If
        Next
    Next
    For Each p In xoa
        p.Range.Delete
        daDoi = True
        n = n + 1
    Next
    Options.SmartCutPaste = thongMinh
    DonVanBan = KetThuc(doc, "", True)
    Exit Function
Hong:
    loi = Err.Description
    Options.SmartCutPaste = thongMinh
    DonVanBan = KetThuc(doc, loi, True)
End Function

' Tên cơ quan dài phải xuống dòng thì dòng dưới có ít nhất hai tiếng: "CÔNG TY BÁNH KẸO / VĂN MẪU", không cắt đôi tên riêng.
' Chỉ đổi dấu cách thường thành dấu cách giữ liền nên độ dài chuỗi không đổi. Dưới bốn tiếng thì để nguyên.
Public Function GiuTen(ByVal s As String) As String
    Dim t As String, kq As String, i As Long, k As Long
    kq = s
    GiuTen = s
    t = Replace(Replace(Replace(s, vbCr, " "), Chr$(7), " "), ChrW(160), " ")
    t = RTrim$(t)
    If UBound(Split(Trim$(t), " ")) < 3 Then Exit Function
    i = Len(t) + 1
    For k = 1 To IIf(LCase$(Right$(t, 12)) = " hồ chí minh", 2, 1)
        i = InStrRev(t, " ", i - 1)
        If Mid$(s, i, 1) = " " Then Mid$(kq, i, 1) = ChrW(160)
    Next
    GiuTen = kq
End Function

Private Function CachThua(ByVal s As String) As Boolean
    s = Replace(s, ChrW(160), " ")
    CachThua = InStr(1, s, vbTab, vbBinaryCompare) + InStr(1, s, "   ", vbBinaryCompare) = 0 And (InStr(1, s, "  ", vbBinaryCompare) + InStr(1, s, "( ", vbBinaryCompare) + InStr(1, s, " )", vbBinaryCompare) > 0)
End Function

' Hết câu rồi bấm Shift+Enter: dòng trên bị kéo giãn ra hai lề, nên tách thành đoạn riêng
Private Function NgatThanhDoan(doc As Document, p As Paragraph) As Long
    Dim r As Range, i As Long, s As String
    s = p.Range.Text
    If Len(s) <> p.Range.End - p.Range.Start Then Exit Function       ' có trường ẩn thì vị trí chữ không khớp
    For i = Len(s) - 2 To 2 Step -1
        If Mid$(s, i, 1) = Chr$(11) And RTrim$(Left$(s, i - 1)) Like "*[.;:!?]" Then
            Set r = doc.Range(p.Range.Start + i - 1, p.Range.Start + i)
            r.Text = vbCr
            daDoi = True
            NgatThanhDoan = 1
        End If
    Next
End Function

Private Function DonDoan(doc As Document, p As Paragraph) As Long
    Dim r As Range, i As Long, c As String, n As Long, s As String
    For i = 1 To 200
        c = Left$(p.Range.Text, 1)
        If c <> " " And c <> vbTab And c <> ChrW(160) Then Exit For
        doc.Range(p.Range.Start, p.Range.Start + 1).Delete
        n = 1
    Next
    For i = 1 To 500
        If InStr(p.Range.Text, "  ") = 0 Then Exit For
        Set r = p.Range
        r.Find.ClearFormatting
        If Not r.Find.Execute(FindText:="  ", MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop) Then Exit For
        doc.Range(r.Start, r.Start + 1).Delete
        n = 1
    Next
    s = p.Range.Text
    If Len(s) = p.Range.End - p.Range.Start And Not s Like "*[[]*" Then       ' "( tăng 12% )" thành "(tăng 12%)"
        For i = Len(s) - 1 To 2 Step -1
            If Mid$(s, i, 1) = " " And (Mid$(s, i - 1, 1) = "(" Or Mid$(s, i + 1, 1) = ")") Then
                doc.Range(p.Range.Start + i - 1, p.Range.Start + i).Delete
                n = 1
            End If
        Next
    End If
    DonDoan = n
End Function

' Nối các dòng đang chọn thành một đoạn, dùng cho chữ chép từ PDF
Public Function NoiDong(doc As Document, vung As Range) As String
    Dim i As Long, r As Range, loi As String
    If vung.Paragraphs.Count < 2 Then
        NoiDong = "Bôi đen các dòng của một đoạn bị ngắt rồi bấm lại."
        Exit Function
    End If
    If vung.Information(wdWithInTable) Then
        NoiDong = "Không nối dòng trong bảng."
        Exit Function
    End If
    MoDau doc, "Nối dòng bị ngắt"
    On Error GoTo Hong
    For i = vung.Paragraphs.Count - 1 To 1 Step -1
        Set r = vung.Paragraphs(i).Range
        doc.Range(r.End - 1, r.End).Text = " "
        daDoi = True
    Next
    NoiDong = KetThuc(doc, "", True)
    Exit Function
Hong:
    loi = Err.Description
    NoiDong = KetThuc(doc, loi, True)
End Function

' ---------- Đọc số ra chữ ----------
Private Function ChuSo(ByVal c As String) As String
    ChuSo = Split("không một hai ba bốn năm sáu bảy tám chín", " ")(Val(c))
End Function

Private Function DocBa(ByVal b As String, ByVal du As Boolean) As String
    Dim t As String, c As String, d As String, kq As String
    t = Left$(b, 1): c = Mid$(b, 2, 1): d = Right$(b, 1)
    If du Or t <> "0" Then kq = ChuSo(t) & " trăm"
    If c = "0" Then
        If d <> "0" And kq <> "" Then kq = kq & " linh"
    ElseIf c = "1" Then
        kq = kq & " mười"
    Else
        kq = kq & " " & ChuSo(c) & " mươi"
    End If
    If d = "1" And c > "1" Then
        kq = kq & " mốt"
    ElseIf d = "5" And c <> "0" Then
        kq = kq & " lăm"
    ElseIf d <> "0" Then
        kq = kq & " " & ChuSo(d)
    End If
    DocBa = Trim$(kq)
End Function

' Nhận "1.250.000". Trả về "" nếu không phải số nguyên dưới 15 chữ số.
Public Function DocSo(ByVal s As String) As String
    Dim i As Long, n As Long, b As String, kq As String
    s = Replace(Replace(Trim$(s), ".", ""), " ", "")
    If s = "" Or Len(s) > 15 Or s Like "*[!0-9]*" Then Exit Function
    s = Right$(String$(15, "0") & s, 15)
    For i = 0 To 4
        b = Mid$(s, i * 3 + 1, 3)
        If b <> "000" Then
            kq = kq & " " & DocBa(b, kq <> "") & Split(" nghìn tỷ, tỷ, triệu, nghìn,", ",")(i)
        End If
        n = i
    Next
    kq = Trim$(Replace(kq, "  ", " "))
    If kq = "" Then kq = "không"
    DocSo = UCase$(Left$(kq, 1)) & Mid$(kq, 2)
End Function

' Đổi số tự động của Word thành số gõ tay, để nhận diện và gắn loại được. Dấu đầu dòng (gạch, chấm tròn) để nguyên.
Public Function DoiSoTuDong(doc As Document, n As Long) As String
    Dim p As Paragraph, ds As New Collection, so As New Collection, i As Long, k As String, cu As String, moi As String
    Dim dai As Long, loi As String, chu As Font
    If doc.Revisions.Count > 0 Or doc.TrackRevisions Then
        DoiSoTuDong = "Văn bản đang theo dõi thay đổi. Vào tab Xem lại, chấp nhận hết thay đổi và tắt theo dõi rồi bấm lại."
        Exit Function
    End If
    For Each p In doc.Paragraphs
        If p.Range.ListFormat.ListType >= 2 And p.Range.ListFormat.ListType <= 5 Then
            k = p.Range.ListFormat.ListString
            If k = "-" Or k = "+" Or k Like "*[0-9A-Za-z]*" And k <> "o" Then
                ds.Add p
                so.Add k
            End If
        End If
    Next
    n = ds.Count
    If n = 0 Then Exit Function
    MoDau doc, "Đổi số tự động"
    dai = Len(TatCaChu(doc))
    On Error GoTo Hong
    ' Làm từ cuối lên: tắt số của đoạn trên thì các đoạn dưới bị đánh số lại
    For i = n To 1 Step -1
        Set p = ds.Item(i)
        k = so.Item(i)
        cu = p.Range.Text
        p.Range.ListFormat.ConvertNumbersToText
        daDoi = True
        moi = p.Range.Text
        If moi = k & vbTab & cu Then doc.Range(p.Range.Start + Len(k), p.Range.Start + Len(k) + 1).Text = " "
        If moi = k & cu Then doc.Range(p.Range.Start + Len(k), p.Range.Start + Len(k)).InsertAfter " "
        If p.Range.Text <> k & " " & cu Then Err.Raise 1000, , "số sau khi đổi không như dự tính"
        ' Word cho số phông của dấu cuối đoạn, có thể khác phông của chữ
        If Len(cu) > 1 Then
            Set chu = doc.Range(p.Range.Start + Len(k) + 1, p.Range.Start + Len(k) + 2).Font
            With doc.Range(p.Range.Start, p.Range.Start + Len(k) + 1).Font
                .Name = chu.Name
                .Size = chu.Size
                .Bold = chu.Bold
                .Italic = chu.Italic
                .Color = chu.Color
            End With
        End If
        dai = dai + Len(k) + 1
    Next
    DoiSoTuDong = KetThucThay(doc, "", dai)
    Exit Function
Hong:
    loi = Err.Description
    DoiSoTuDong = KetThucThay(doc, loi, -1)
End Function
