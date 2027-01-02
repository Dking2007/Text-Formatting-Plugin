Option Explicit
' Hộp công cụ: các thao tác định dạng hay gặp. Mỗi lệnh là một bước Ctrl+Z.
' Chạy xong so lại chữ theo điều kiện riêng của từng lệnh, lệch thì tự hoàn tác.
Private Const NHAC As Long = 1000        ' lỗi do tool báo cho người dùng, không phải Word báo

' Mỗi dòng: mã|nhóm|tên|1 nếu phải bôi đen trước|ghi chú|mã biểu tượng
Public Function DsCongCu() As String
    Dim s As String
    s = "hoa|chu|VIẾT HOA TOÀN BỘ|1|Đổi phần đang bôi đen thành chữ in hoa.|E8E8"
    s = s & vbLf & "thuong|chu|viết thường toàn bộ|1|Đổi phần đang bôi đen thành chữ thường. Tên riêng cũng thành chữ thường.|E8E7"
    s = s & vbLf & "cau|chu|Viết hoa đầu câu|1|Chỉ viết hoa chữ đầu mỗi câu trong phần đang bôi đen. Tên riêng thì bạn viết hoa lại.|E8D2"
    s = s & vbLf & "tu|chu|Viết Hoa Đầu Mỗi Chữ|1|Dùng cho họ tên, ví dụ NGUYỄN VĂN AN thành Nguyễn Văn An.|E8D3"
    s = s & vbLf & "ngoac|chu|Ngoặc kép thẳng thành “cong”|0|Đổi từng cặp ngoặc kép thẳng thành ngoặc cong. Ngoặc lẻ không có cặp thì để nguyên.|E9B2"
    s = s & vbLf & "dinh|chu|Giữ số không rớt xuống dòng|0|Giữ liền ""khoản 2"", ""ngày 06"", ""500 triệu"" trên một dòng bằng dấu cách cứng. Chỉ xét đoạn dài.|E71B"
    s = s & vbLf & "so|chu|Đọc số ra chữ|1|Bôi đen một số, tool ghi thêm phần bằng chữ ở phía sau.|E8EF"
    s = s & vbLf & "bang_vua|bang|Bảng vừa khổ giấy|0|Kéo bảng về đúng bề rộng phần chữ, hết tràn lề.|E9A6"
    s = s & vbLf & "bang_tieude|bang|Lặp dòng tiêu đề khi sang trang|0|Hàng đầu của bảng hiện lại ở mỗi trang và không hàng nào bị cắt đôi.|E8EE"
    s = s & vbLf & "bang_dep|bang|Căn chỉnh chữ trong bảng|0|Cả bảng về Times New Roman, một cỡ chữ. Hàng đầu đậm, căn giữa. Cột số thứ tự căn giữa, cột số căn phải, cột chữ căn trái.|E8A9"
    s = s & vbLf & "anh|bang|Ảnh vừa lề, căn giữa|0|Thu ảnh rộng quá lề, căn giữa ảnh đứng riêng một dòng, sửa ảnh bị che mất do giãn dòng cố định.|E8B9"
    s = s & vbLf & "ngang|trang|Quay ngang phần đang chọn|1|Bôi đen bảng hoặc các đoạn cần trang ngang. Phần trước và sau vẫn là trang dọc.|E8B4"
    s = s & vbLf & "so_trang|trang|Đánh số trang đúng quy định|0|Số ở giữa đầu trang, cỡ 14, trang đầu không ghi số. Số trang cũ ở cuối trang được gỡ đi.|E8A5"
    s = s & vbLf & "muc_luc|trang|Chèn mục lục|0|Đặt con trỏ ở chỗ cần mục lục. Lấy từ Chương, Mục, Điều đã nhận diện. Có mục lục rồi thì cập nhật.|E8FD"
    s = s & vbLf & "chu_ky|trang|Giữ khối chữ ký liền một trang|0|Chức vụ, chữ ký, họ tên không bị tách trang và luôn đi cùng đoạn cuối.|E70F"
    s = s & vbLf & "trang_trang|trang|Xóa trang trắng ở cuối|0|Bỏ dòng trống và ngắt trang thừa ở cuối văn bản.|E74D"
    s = s & vbLf & "phong|cu|Chuyển phông cũ sang Unicode|0|Dùng cho file gõ bằng TCVN3 (.VnTime), VNI, VPS, VISCII hoặc chữ bị vỡ.|E8AB"
    s = s & vbLf & "sotd|cu|Đổi số tự động thành chữ|0|Số thứ tự do Word tự đánh thành số gõ tay, để Nhận diện đọc được.|E9D5"
    s = s & vbLf & "noi|cu|Nối dòng bị ngắt|1|Bôi đen các dòng của một đoạn chép từ PDF để ghép lại thành một đoạn.|E8E4"
    s = s & vbLf & "don|cu|Dọn khoảng trắng|0|Xóa dấu cách thụt dòng, dấu cách đôi, dòng trống thừa. Cần bấm Nhận diện trước.|EA99"
    s = s & vbLf & "web|cu|Bỏ màu và liên kết dán từ web|0|Mọi chữ về màu đen, bỏ nền màu, tô sáng và liên kết. Không đổi phông, cỡ, đậm, nghiêng.|E75C"
    s = s & vbLf & "soat_gui|xong|Kiểm trước khi gửi|0|Chỉ xem, không sửa: sửa đổi chưa chấp nhận, ghi chú, chữ ẩn, chỗ tô sáng, ô chưa điền, tên người soạn.|E721"
    s = s & vbLf & "don_gui|xong|Chấp nhận sửa đổi, xóa ghi chú|0|Chấp nhận mọi sửa đổi đang theo dõi, xóa hết ghi chú bên lề, tắt theo dõi. Xem lại các sửa đổi trước khi bấm.|E8FB"
    s = s & vbLf & "pdf|xong|Xuất PDF|0|Lưu bản PDF cạnh file Word. Trùng tên thì thêm số, không ghi đè.|E74E"
    DsCongCu = s
End Function

' Trả về lời báo cho người dùng. doi: văn bản có bị đổi hay không.
Public Function ChayCongCu(doc As Document, ByVal ma As String, doi As Boolean) As String
    Dim truoc As String, het As String, kq As String, loi As String, loiRieng As Boolean
    doi = False
    If ma = "soat_gui" Then
        ChayCongCu = KiemTruocGui(doc)
        Exit Function
    ElseIf ma = "pdf" Then
        ChayCongCu = XuatPdf(doc)
        Exit Function
    End If
    truoc = ChuThan(doc)
    het = TatCaChu(doc)
    MoDau doc, "ND30 công cụ"
    On Error GoTo Hong
    Select Case ma
        Case "hoa", "thuong", "cau", "tu": kq = DoiHoa(ma)
        Case "ngoac": kq = NgoacCong(doc)
        Case "dinh": kq = DinhSo(doc)
        Case "bang_vua", "bang_tieude", "bang_dep": kq = SuaBang(doc, ma)
        Case "anh": kq = AnhVua(doc)
        Case "ngang": kq = TrangNgang(doc)
        Case "so_trang": kq = SoTrangChuan(doc)
        Case "muc_luc": kq = ChenMucLuc(doc)
        Case "chu_ky": kq = GiuChuKy(doc)
        Case "trang_trang": kq = XoaTrangTrang(doc)
        Case "web": kq = BoMauWeb(doc)
        Case "don_gui": kq = DonTruocGui(doc)
    End Select
    Select Case ma
        Case "don_gui"                       ' việc này vốn đổi chữ, không so
        Case "hoa", "thuong", "cau", "tu", "ngoac", "dinh", "ngang", "muc_luc", "trang_trang", "so_trang"
            If Rut(ma, ChuThan(doc)) <> Rut(ma, truoc) Then Err.Raise NHAC, , "Chữ bị đổi ngoài ý muốn."
        Case Else
            If TatCaChu(doc) <> het Then Err.Raise NHAC, , "Chữ bị đổi ngoài ý muốn."
    End Select
    doi = daDoi
    loi = KetThucThay(doc, "", Len(TatCaChu(doc)))
    ChayCongCu = IIf(loi = "", kq, loi)
    Exit Function
Hong:
    loiRieng = (Err.Number = NHAC)
    loi = Err.Description
    kq = KetThucThay(doc, loi, -1)
    ' Lời nhắc đưa ra khi chưa đụng gì thì chỉ cần nói lời nhắc
    ChayCongCu = IIf(loiRieng And Not daDoi, loi, kq)
End Function

' Chữ phần thân, bỏ mục lục vì mục lục là chữ do Word sinh ra
Private Function ChuThan(doc As Document) As String
    Dim a As Long, b As Long
    If doc.TablesOfContents.Count > 0 Then
        a = doc.TablesOfContents(1).Range.Start
        b = doc.TablesOfContents(1).Range.End
        ChuThan = doc.Range(0, a).Text & doc.Range(b, doc.Content.End).Text
    Else
        ChuThan = doc.Content.Text
    End If
End Function

' Bỏ đi đúng phần mà lệnh đó được phép đổi
Public Function Rut(ByVal ma As String, ByVal s As String) As String
    Select Case ma
        Case "hoa", "thuong", "cau", "tu": s = LCase$(s)
        Case "ngoac": s = Replace(Replace(s, ChrW(8220), """"), ChrW(8221), """")
        Case "dinh": s = Replace(s, ChrW(160), " ")
        Case "ngang", "muc_luc", "trang_trang": s = Replace(Replace(s, Chr$(12), ""), vbCr, "")
    End Select
    If ma = "trang_trang" Then s = RTrim$(Replace(s, ChrW(160), " "))
    Rut = s
End Function

Private Function CanChon(ByVal viec As String) As Range
    If Selection.StoryType <> wdMainTextStory Or Selection.End = Selection.Start Then Err.Raise NHAC, , viec
    Set CanChon = Selection.Range
End Function

' ---------- Chữ ----------
Private Function DoiHoa(ByVal ma As String) As String
    Dim r As Range, s As String
    Set r = CanChon("Bôi đen chữ cần đổi rồi bấm lại.")
    s = r.Text
    daDoi = True
    If ma = "hoa" Then
        r.Case = wdUpperCase
    Else
        r.Case = wdLowerCase             ' đang viết hoa hết thì phải về chữ thường trước
        If ma = "cau" Then r.Case = wdTitleSentence
        If ma = "tu" Then r.Case = wdTitleWord
    End If
    daDoi = (r.Text <> s)
    DoiHoa = IIf(Not daDoi, "Không có chữ nào phải đổi.", "Đã đổi " & r.Words.Count & " chữ.")
End Function

Private Function NgoacCong(doc As Document) As String
    Dim p As Paragraph, s As String, i As Long, moTai As Long, n As Long, le As Long, truoc As String
    For Each p In doc.Paragraphs
        s = p.Range.Text
        moTai = 0
        If InStr(s, """") > 0 Then
            For i = 1 To Len(s)
                If Mid$(s, i, 1) = """" Then
                    truoc = ""
                    If i > 1 Then truoc = Mid$(s, i - 1, 1)
                    If moTai = 0 Then
                        ' ngoặc mở đứng đầu đoạn, sau dấu cách hoặc dấu mở ngoặc. 15" là inch, không phải ngoặc
                        If truoc = "" Or InStr(1, " ([/-" & vbTab & ChrW(160) & Chr$(11), truoc, vbBinaryCompare) > 0 Then moTai = i Else le = le + 1
                    Else
                        If ThayMot(doc, p, moTai, """", ChrW(8220)) Then
                            If ThayMot(doc, p, i, """", ChrW(8221)) Then n = n + 1
                        End If
                        moTai = 0
                    End If
                End If
            Next
            If moTai > 0 Then le = le + 1
        End If
    Next
    NgoacCong = IIf(n = 0, "Không có cặp ngoặc kép thẳng nào.", "Đã đổi " & n & " cặp ngoặc kép.") & IIf(le > 0, " Còn " & le & " dấu lẻ để nguyên.", "")
End Function

' Đổi một ký tự, đúng chỗ thì mới đổi vì trường và ô điền làm lệch vị trí
Public Function ThayMot(doc As Document, p As Paragraph, ByVal i As Long, ByVal cu As String, ByVal moi As String) As Boolean
    Dim r As Range
    Set r = doc.Range(p.Range.Start + i - 1, p.Range.Start + i)
    If r.Text <> cu Then Exit Function
    r.Text = moi
    daDoi = True
    ThayMot = True
End Function

Private Function DinhSo(doc As Document) As String
    Dim p As Paragraph, s As String, i As Long, a As Long, b As Long, tu As String, sau As String, n As Long
    For Each p In doc.Paragraphs
        s = p.Range.Text
        If Len(s) > 60 Then
            i = InStr(1, s, " ")
            Do While i > 0
                a = i
                Do While a > 1
                    If Mid$(s, a - 1, 1) Like "[ ,;:(]" Or Mid$(s, a - 1, 1) = ChrW(160) Then Exit Do
                    a = a - 1
                Loop
                b = i + 1
                Do While b <= Len(s)
                    If InStr(1, " ,;.:)" & vbCr & ChrW(160), Mid$(s, b, 1), vbBinaryCompare) > 0 Then Exit Do
                    b = b + 1
                Loop
                tu = Mid$(s, a, i - a)
                sau = Mid$(s, i + 1, b - i - 1)
                ' "Điều 5." mở đầu đoạn thì giữ dấu cách thường, để Nhận diện và Kiểm tra vẫn đọc được
                If a > 1 And tu <> "" And sau <> "" Then
                    If (sau Like "#*" And InStr(1, " Điều Khoản khoản Chương Mục Phụ lục ngày tháng năm quý số ", " " & tu & " ", vbBinaryCompare) > 0) _
                        Or (tu Like "*#" And InStr(1, " đồng triệu tỷ nghìn km kg ha m2 % ", " " & sau & " ", vbBinaryCompare) > 0) Then
                        If ThayMot(doc, p, i, " ", ChrW(160)) Then n = n + 1
                    End If
                End If
                i = InStr(i + 1, s, " ")
            Loop
        End If
    Next
    DinhSo = IIf(n = 0, "Không có chỗ nào cần giữ liền.", "Đã giữ liền " & n & " chỗ.")
End Function

' ---------- Bảng, ảnh ----------
' Đang đứng trong bảng thì chỉ sửa bảng đó. Không thì mọi bảng có kẻ khung, vì bảng không kẻ khung thường dùng để dàn khối đầu và khối ký.
Private Function CacBang(doc As Document) As Collection
    Dim t As Table, kq As New Collection
    If Selection.StoryType = wdMainTextStory And Selection.Information(wdWithInTable) Then
        kq.Add Selection.Tables(1)
    Else
        For Each t In doc.Tables
            If t.Borders.Enable <> 0 Then kq.Add t
        Next
    End If
    If kq.Count = 0 Then Err.Raise NHAC, , "Không có bảng nào có kẻ khung. Bảng không kẻ khung thì đặt con trỏ vào bảng rồi bấm lại."
    Set CacBang = kq
End Function

Public Sub VuaLe(t As Table)
    t.Rows.LeftIndent = 0
    t.Rows.Alignment = wdAlignRowCenter
    t.AutoFitBehavior wdAutoFitWindow      ' chỉ đặt 100% thì bảng có cột cố định vẫn tràn
End Sub

Private Function SuaBang(doc As Document, ByVal ma As String) As String
    Dim t As Table, n As Long, bo As Long
    For Each t In CacBang(doc)
        Select Case ma
            Case "bang_vua"
                VuaLe t
                n = n + 1
            Case "bang_tieude"
                If LapTieuDe(t) Then n = n + 1 Else bo = bo + 1
            Case "bang_dep"
                XetBang t, True, True
                n = n + 1
        End Select
        daDoi = True
    Next
    SuaBang = "Đã sửa " & n & " bảng." & IIf(bo > 0, " Bỏ qua " & bo & " bảng có ô gộp dọc ở hàng đầu.", "")
End Function

Public Function LapTieuDe(t As Table) As Boolean
    t.Rows.AllowBreakAcrossPages = False
    On Error Resume Next                 ' bảng có ô gộp dọc không cho đọc từng hàng
    t.Rows(1).HeadingFormat = True
    LapTieuDe = (Err.Number = 0)
    Err.Clear
End Function

' Bảng số liệu dùng một phông, một cỡ chữ, mỗi cột một kiểu căn lề. Trả về chỗ lệch, "" là đều.
' sua: đưa về đều. hetMuc: thêm phần chỉ làm khi người dùng bấm công cụ: hàng đầu đậm, số căn phải, chữ giữa ô.
Public Function XetBang(t As Table, ByVal sua As Boolean, Optional ByVal hetMuc As Boolean = False) As String
    Dim c As Cell, r As Range, f As Font, n As Long, i As Long, j As Long, k As Long, s As String, x As Double
    Dim hang() As Long, cot() As Long, loai() As Long, canLe() As Long, thut() As Boolean
    Dim soO(63) As Long, soSo(63) As Long, stt(63) As Boolean, le(63) As Long, dem(400) As Long
    Dim lechPhong As Boolean, phongCu As Boolean, lechCo As Boolean, lechCot As Long, coThut As Boolean, co1 As Double, coDung As Double, dauLech As Boolean, soCot As Long
    Dim kieu() As Long, lac() As Boolean, hangDam() As Long, hangNg() As Long, hangO() As Long, cotDam(63) As Long, cotNg(63) As Long, soLac As Long, dauDam As Long, dauNg As Long, dauO As Long, tong() As Boolean
    n = t.Range.Cells.Count
    ReDim kieu(1 To n): ReDim lac(1 To n): 
    k = n + t.Rows.Count                       ' ô gộp dọc thì số hàng có thể nhiều hơn số ô
    ReDim hangDam(1 To k): ReDim hangNg(1 To k): ReDim hangO(1 To k): ReDim tong(1 To k)
    ReDim hang(1 To n): ReDim cot(1 To n): ReDim loai(1 To n): ReDim canLe(1 To n): ReDim thut(1 To n)
    For j = 0 To 63
        stt(j) = True
        le(j) = -1
    Next
    If t.Uniform Then soCot = t.Columns.Count           ' bảng đều ô thì tự tính hàng, cột: hỏi Word từng ô rất chậm
    For Each c In t.Range.Cells
        i = i + 1
        Set r = c.Range
        s = ChuTrong(r.Text)
        If s <> "" Then
            If soCot > 0 Then
                hang(i) = (i - 1) \ soCot + 1
                cot(i) = (i - 1) Mod soCot + 1
            Else
                hang(i) = c.RowIndex
                cot(i) = c.ColumnIndex
            End If
            If cot(i) > 63 Then cot(i) = 63
            loai(i) = IIf(LaSo(s), 2, 1)
            canLe(i) = r.ParagraphFormat.Alignment
            x = r.ParagraphFormat.FirstLineIndent
            thut(i) = (x > 0 And x < 1000)
            If thut(i) Then coThut = True
            r.MoveEnd wdCharacter, -1            ' dấu hết ô có phông riêng, không phải chữ người dùng gõ
            Set f = r.Font
            If f.Name <> "Times New Roman" Then
                If CoPhongRieng(r) Then phongCu = True Else lechPhong = True
            End If
            x = f.Size
            If co1 = 0 Then co1 = x
            If x <> co1 Or x > 1000 Then lechCo = True
            If x < 200 Then dem(CLng(x * 2)) = dem(CLng(x * 2)) + 1
            If f.Bold = True Then kieu(i) = 1
            If f.Italic = True Then kieu(i) = kieu(i) + 2
            j = cot(i)
            k = hang(i)
            hangO(k) = hangO(k) + 1
            hangDam(k) = hangDam(k) + (kieu(i) And 1)
            hangNg(k) = hangNg(k) + (kieu(i) \ 2)
            If KhongDau(s) Like "tong*" Or KhongDau(s) Like "cong*" Then tong(k) = True
            If k > 1 Then
                cotDam(j) = cotDam(j) + (kieu(i) And 1)
                cotNg(j) = cotNg(j) + (kieu(i) \ 2)
            End If
            If hang(i) = 1 Then
                If le(0) = -1 Then le(0) = canLe(i)
                If canLe(i) <> le(0) Then dauLech = True
            Else
                soO(j) = soO(j) + 1
                If loai(i) = 2 Then soSo(j) = soSo(j) + 1
                If loai(i) = 1 Or Len(s) > 4 Or j > 1 Then stt(j) = False
                If le(j) = -1 Then le(j) = canLe(i)
                If canLe(i) <> le(j) Then le(j) = -2      ' trong một cột có nhiều kiểu
            End If
        End If
    Next
    For j = 1 To 63
        If le(j) = -2 Then lechCot = lechCot + 1
    Next
    ' Đậm, nghiêng cả hàng, cả cột hay ở hàng tổng là có chủ ý. Từ hai ô lẻ trở lên thì là gõ lẫn lộn.
    dauO = hangO(1): dauDam = hangDam(1): dauNg = hangNg(1)
    For i = 1 To n
        If loai(i) > 0 Then
            k = hang(i): j = cot(i)
            If k > 1 And Not tong(k) Then
                If (kieu(i) And 1) = 1 And hangDam(k) < hangO(k) And cotDam(j) < soO(j) Then lac(i) = True
                If kieu(i) > 1 And hangNg(k) < hangO(k) And cotNg(j) < soO(j) Then lac(i) = True
                If lac(i) Then soLac = soLac + 1
            End If
        End If
    Next
    If lechPhong Then XetBang = "Lẫn phông chữ. "
    If lechCo Then XetBang = XetBang & "Nhiều cỡ chữ. "
    If lechCot > 0 Or dauLech Then XetBang = XetBang & "Căn lề lệch nhau trong cột. "
    If coThut Then XetBang = XetBang & "Chữ trong ô bị thụt đầu dòng. "
    If soLac > 1 Or (dauDam > 0 And dauDam < dauO) Or (dauNg > 0 And dauNg < dauO) Then XetBang = XetBang & "Đậm, nghiêng lẫn lộn. "
    XetBang = Trim$(XetBang)
    If Not sua Or (XetBang = "" And Not hetMuc) Then Exit Function

    If lechCo Then                               ' cỡ dùng nhiều nhất, trong khoảng 11 đến 14, bằng nhau thì lấy gần 13
        coDung = 13
        k = -1
        For j = 22 To 28
            If dem(j) * 100 - Abs(j - 26) > k And dem(j) > 0 Then
                k = dem(j) * 100 - Abs(j - 26)
                coDung = j / 2
            End If
        Next
        t.Range.Font.Size = coDung
    End If
    If lechPhong And Not phongCu Then t.Range.Font.Name = "Times New Roman"
    i = 0
    For Each c In t.Range.Cells
        i = i + 1
        If hetMuc Then c.VerticalAlignment = wdCellAlignVerticalCenter
        If loai(i) > 0 Then
            j = cot(i)
            If lechPhong And phongCu Then
                If Not CoPhongRieng(c.Range) Then c.Range.Font.Name = "Times New Roman"
            End If
            If thut(i) Then c.Range.ParagraphFormat.FirstLineIndent = 0
            k = canLe(i)
            If hang(i) = 1 Then
                If hetMuc Or dauLech Then k = wdAlignParagraphCenter
                If hetMuc Or (dauDam > 0 And dauDam < dauO) Or (dauNg > 0 And dauNg < dauO) Then c.Range.Font.Bold = True
                If dauNg > 0 And dauNg < dauO Then c.Range.Font.Italic = False
            ElseIf hetMuc Or le(j) = -2 Then
                If stt(j) Then
                    k = wdAlignParagraphCenter
                ElseIf loai(i) = 2 And soSo(j) * 2 >= soO(j) Then
                    k = wdAlignParagraphRight
                ElseIf le(j) = -2 Or le(j) = wdAlignParagraphRight Or le(j) = wdAlignParagraphJustify Then
                    k = wdAlignParagraphLeft
                End If
            End If
            If k <> canLe(i) Then c.Range.ParagraphFormat.Alignment = k
            If lac(i) And soLac > 1 Then
                If hangDam(hang(i)) < hangO(hang(i)) And cotDam(j) < soO(j) Then c.Range.Font.Bold = False
                If hangNg(hang(i)) < hangO(hang(i)) And cotNg(j) < soO(j) Then c.Range.Font.Italic = False
            End If
        End If
    Next
End Function

Private Function LaSo(ByVal s As String) As Boolean
    Dim i As Long
    If Not s Like "*#*" Then Exit Function
    For i = 1 To Len(s)
        If InStr(1, "0123456789.,%-+ ", Mid$(s, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next
    LaSo = True
End Function

' Ảnh rộng quá lề, hoặc bị che vì đoạn giãn dòng cố định. sua: thu ảnh vừa lề và mở giãn dòng.
Public Function XetAnh(h As InlineShape, ByVal sua As Boolean) As Boolean
    Dim p As Paragraph, ps As PageSetup, rong As Double, cao As Double, k As Double
    Set p = h.Range.Paragraphs(1)
    If p.Range.Information(wdWithInTable) Then Exit Function
    Set ps = h.Range.Sections(1).PageSetup
    rong = ps.PageWidth - ps.LeftMargin - ps.RightMargin - ps.Gutter
    If ps.TextColumns.Count > 1 Then rong = ps.TextColumns(1).Width
    cao = ps.PageHeight - ps.TopMargin - ps.BottomMargin - 24
    k = 1
    If h.Width > rong + 0.5 Then k = rong / h.Width
    If h.Height * k > cao + 0.5 Then k = cao / h.Height
    If k < 1 Then
        XetAnh = True
        If sua Then
            rong = h.Width * k
            cao = h.Height * k
            h.LockAspectRatio = msoFalse
            h.Width = rong
            h.Height = cao
            h.LockAspectRatio = msoTrue
        End If
    End If
    If p.LineSpacingRule = wdLineSpaceExactly And p.LineSpacing < h.Height And (sua Or Len(p.Range.Text) = 2) Then
        XetAnh = True
        If sua Then p.LineSpacingRule = wdLineSpaceSingle
    End If
    If sua And Len(p.Range.Text) = 2 Then
        If p.SpaceBefore < 6 Then p.SpaceBefore = 6
        If p.SpaceAfter < 6 Then p.SpaceAfter = 6
    End If
End Function

Private Function AnhVua(doc As Document) As String
    Dim h As InlineShape, p As Paragraph, n As Long, doiNay As Boolean
    For Each h In doc.InlineShapes
        Set p = h.Range.Paragraphs(1)
        If Not p.Range.Information(wdWithInTable) Then
            doiNay = XetAnh(h, True)
            If Len(p.Range.Text) = 2 And (p.Alignment <> wdAlignParagraphCenter Or p.FirstLineIndent <> 0) Then
                p.FirstLineIndent = 0
                p.LeftIndent = 0
                p.Alignment = wdAlignParagraphCenter
                doiNay = True
            End If
            If doiNay Then
                n = n + 1
                daDoi = True
            End If
        End If
    Next
    AnhVua = IIf(n = 0, "Không có ảnh nào phải sửa. Ảnh nổi trên chữ và ảnh trong bảng thì tool không đụng tới.", "Đã sửa " & n & " ảnh.")
End Function

' ---------- Trang ----------
Private Function TrangNgang(doc As Document) As String
    Dim r As Range, a As Long, b As Long, s As Section, i As Long, le(3) As Double, x As Double, coTruoc As Boolean, coSau As Boolean
    Set r = CanChon("Bôi đen bảng hoặc các đoạn cần trang ngang rồi bấm lại.")
    a = r.Paragraphs(1).Range.Start
    b = r.Paragraphs(r.Paragraphs.Count).Range.End
    For i = 1 To r.Tables.Count
        If r.Tables(i).Range.Start < a Then a = r.Tables(i).Range.Start
        If r.Tables(i).Range.End > b Then b = r.Tables(i).Range.End
    Next
    If doc.Range(a, b).Sections.Count > 1 Then Err.Raise NHAC, , "Phần đang chọn nằm trên nhiều phần trang khác nhau. Chọn ít hơn rồi bấm lại."
    Set s = doc.Range(a, b).Sections(1)
    If s.PageSetup.Orientation = wdOrientLandscape Then Err.Raise NHAC, , "Phần này đã là trang ngang."
    coTruoc = a > s.Range.Start
    coSau = b < s.Range.End - 1
    If coSau Then coSau = ChuTrong(doc.Range(b, s.Range.End).Text) <> ""
    If Not coTruoc And Not coSau Then Err.Raise NHAC, , "Phần đang chọn là cả văn bản. Muốn cả văn bản nằm ngang thì dùng tab Bố trí, Hướng."
    daDoi = True
    If coSau Then doc.Range(b, b).InsertBreak wdSectionBreakNextPage
    If coTruoc Then
        If doc.Range(a, a).Information(wdWithInTable) Then
            ' không chèn được ngay trước bảng, nên chèn vào đoạn trống mới đứng trước nó
            doc.Range(a - 1, a - 1).InsertParagraphAfter
            doc.Range(a, a).InsertBreak wdSectionBreakNextPage
        Else
            doc.Range(a, a).InsertBreak wdSectionBreakNextPage
        End If
        a = a + 1
    End If
    Set s = doc.Range(a + 1, a + 1).Sections(1)
    With s.PageSetup
        le(0) = .TopMargin: le(1) = .BottomMargin: le(2) = .LeftMargin: le(3) = .RightMargin
        .Orientation = wdOrientLandscape
        If .PageWidth < .PageHeight Then
            x = .PageWidth
            .PageWidth = .PageHeight
            .PageHeight = x
        End If
        .TopMargin = le(0): .BottomMargin = le(1): .LeftMargin = le(2): .RightMargin = le(3)
    End With
    ' "Trang đầu khác" chỉ dành cho trang 1, để nguyên thì các phần sau mất số trang
    For i = 2 To doc.Sections.Count
        If i >= s.Index Then doc.Sections(i).PageSetup.DifferentFirstPageHeaderFooter = False
    Next
    TrangNgang = "Đã quay ngang phần đang chọn."
End Function

Public Function SoTrangChuan(doc As Document) As String
    Dim s As Section, x As HeaderFooter, i As Long, r As Range, coSan As Boolean
    For Each s In doc.Sections
        For i = 1 To 6
            If i <= 3 Then Set x = s.Headers(i) Else Set x = s.Footers(i - 3)
            If s.Index = 1 And i = wdHeaderFooterPrimary And SanSo(x) Then
                coSan = True             ' đã có số đúng chỗ, chỉ chỉnh lại kiểu chữ
            ElseIf s.Index = 1 Or Not x.LinkToPrevious Then
                GoSoTrang x
            End If
        Next
    Next
    daDoi = True
    For Each s In doc.Sections
        Set x = s.Headers(wdHeaderFooterPrimary)
        If s.Index > 1 Then
            If Not x.LinkToPrevious Then
                If ChuTrong(x.Range.Text) <> "" Then Err.Raise NHAC, , "Đầu trang của phần " & s.Index & " có chữ riêng nên tool không đánh số. Bạn chèn số trang bằng tay."
                x.LinkToPrevious = True
            End If
        End If
        s.PageSetup.OddAndEvenPagesHeaderFooter = False
        s.PageSetup.DifferentFirstPageHeaderFooter = (s.Index = 1)
    Next
    Set x = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    If Not coSan And ChuTrong(x.Range.Text) <> "" Then Err.Raise NHAC, , "Đầu trang đang có chữ nên tool không đánh số. Bạn chèn số trang bằng tay."
    Set r = x.Range.Paragraphs(1).Range
    r.ParagraphFormat.Alignment = wdAlignParagraphCenter
    r.ParagraphFormat.FirstLineIndent = 0
    r.ParagraphFormat.LeftIndent = 0
    r.Font.Name = "Times New Roman"
    r.Font.Size = 14
    r.Font.Bold = False
    r.Font.Italic = False
    If Not coSan Then
        r.Collapse wdCollapseStart
        doc.Fields.Add r, wdFieldPage
    End If
    SoTrangChuan = "Đã đánh số ở giữa đầu trang, từ trang 2."
End Function

' Đầu trang, chân trang trống hoặc chỉ có số trang thì SoTrangChuan làm được, không đụng tới chữ của người dùng
Public Function SoTrangDuoc(doc As Document) As Boolean
    Dim s As Section, x As HeaderFooter, i As Long, j As Long, t As String, f As Field, co As Boolean
    For Each s In doc.Sections
        For i = 1 To 6
            If i <= 3 Then Set x = s.Headers(i) Else Set x = s.Footers(i - 3)
            If x.Shapes.Count > 0 Then Exit Function
            t = LCase$(ChuTrong(x.Range.Text))
            If t <> "" Then
                co = False
                For Each f In x.Range.Fields
                    If f.Type = wdFieldPage Then co = True
                Next
                If Not co And Not SoTrangTay(t) Then Exit Function
                t = Replace(Replace(t, "trang", ""), "page", "")
                For j = 1 To Len(t)
                    If InStr(1, "0123456789 -/|." & ChrW(8211) & vbTab, Mid$(t, j, 1), vbBinaryCompare) = 0 Then Exit Function
                Next
            End If
        Next
    Next
    SoTrangDuoc = True
End Function

' Số trang gõ tay: "Trang 1/3", "- 2 -", "5". Trang nào cũng hiện giống nhau nên phải thay bằng số tự động.
Public Function SoTrangTay(ByVal s As String) As Boolean
    Dim x As Variant, m() As String
    s = Replace(Replace(Replace(Replace(LCase$(ChuTrong(s)), "trang", ""), "page", ""), " ", ""), ChrW(8211), "-")
    If s Like "-*-" And Len(s) > 2 Then s = Mid$(s, 2, Len(s) - 2)
    m = Split(s, "/")
    If UBound(m) < 0 Or UBound(m) > 1 Then Exit Function
    For Each x In m
        If Not (x Like "#" Or x Like "##" Or x Like "###") Then Exit Function
    Next
    SoTrangTay = True
End Function

' Đầu trang chỉ có đúng một số trang
Private Function SanSo(x As HeaderFooter) As Boolean
    If x.Range.Paragraphs.Count <> 1 Or x.Range.Fields.Count <> 1 Or x.Range.ContentControls.Count > 0 Then Exit Function
    If x.Range.Fields(1).Type = wdFieldPage Then SanSo = Not ChuTrong(x.Range.Text) Like "*[!0-9]*"
End Function

' Gỡ số trang cũ. Dòng có chữ khác ngoài số trang thì dừng lại, không xóa chữ của người dùng.
Private Sub GoSoTrang(x As HeaderFooter)
    Dim i As Long, j As Long, p As Paragraph, co As Boolean, s As String, f As Field, h As Shape, r As Range
    For Each h In x.Shapes
        If h.Type = msoTextBox Then
            For Each f In h.TextFrame.TextRange.Fields
                If f.Type = wdFieldPage Then Err.Raise NHAC, , "Số trang cũ nằm trong hộp chữ. Bạn xóa hộp đó rồi bấm lại."
            Next
        End If
    Next
    For i = x.Range.Paragraphs.Count To 1 Step -1
        Set p = x.Range.Paragraphs(i)
        co = False
        For Each f In p.Range.Fields
            If f.Type = wdFieldPage Then co = True
        Next
        If co Or SoTrangTay(p.Range.Text) Then
            s = LCase$(ChuTrong(p.Range.Text))
            s = Replace(Replace(s, "trang", ""), "page", "")
            For j = 1 To Len(s)
                If InStr(1, "0123456789 -/|." & ChrW(8211) & vbTab, Mid$(s, j, 1), vbBinaryCompare) = 0 Then _
                    Err.Raise NHAC, , "Dòng số trang cũ có lẫn chữ khác: " & Left$(ChuTrong(p.Range.Text), 40) & ". Bạn sửa bằng tay."
            Next
            For j = p.Range.ContentControls.Count To 1 Step -1
                p.Range.ContentControls(j).Delete False
            Next
            daDoi = True
            Set r = x.Range.Paragraphs(i).Range
            ' đoạn cuối thì chừa dấu xuống dòng, xóa cả dấu đó thì hoàn tác bị dư một dòng trống
            If i = x.Range.Paragraphs.Count Then r.MoveEnd wdCharacter, -1
            r.Delete
        End If
    Next
End Sub

Private Function ChenMucLuc(doc As Document) As String
    Dim he As String, p As Paragraph, k As String, ds As String, co As String, r As Range, x As Variant, dau As String, i As Long
    If doc.TablesOfContents.Count > 0 Then
        doc.TablesOfContents(1).Update
        daDoi = True
        ChenMucLuc = "Văn bản đã có mục lục, vừa cập nhật lại."
        Exit Function
    End If
    he = HeCua(doc)
    dau = Application.International(wdListSeparator)
    For Each p In doc.Paragraphs
        k = CStr(p.Style)
        If InStr(1, co, "|" & k & "|", vbBinaryCompare) = 0 Then co = co & "|" & k & "|"
    Next
    For Each x In Array("Chuong,1", "TenChuong,1", "MucLaMa,2", "Dieu,3", "KhoanTieuDe,4")
        k = he & " " & Split(x, ",")(0)
        If InStr(1, co, "|" & k & "|", vbBinaryCompare) > 0 Then ds = ds & IIf(ds = "", "", dau) & k & dau & Split(x, ",")(1)
    Next
    If he = "" Or ds = "" Then Err.Raise NHAC, , "Chưa thấy Chương, Mục hay Điều. Bấm Nhận diện trước, dòng nào sót thì dùng Gắn loại."
    If Selection.StoryType <> wdMainTextStory Or Selection.Information(wdWithInTable) Then Err.Raise NHAC, , "Đặt con trỏ vào phần lời văn, ngoài bảng, rồi bấm lại."
    daDoi = True
    i = Selection.Paragraphs(1).Range.Start
    doc.Range(i, i).InsertParagraphBefore
    Set r = doc.Range(i, i)
    r.Paragraphs(1).Style = doc.Styles(wdStyleNormal)
    doc.TablesOfContents.Add Range:=r, UseHeadingStyles:=False, AddedStyles:=ds, RightAlignPageNumbers:=True, IncludePageNumbers:=True, UseHyperlinks:=True
    For i = 0 To 3
        With doc.Styles(wdStyleTOC1 - i)
            .Font.Name = "Times New Roman"
            .Font.Size = 13
            .ParagraphFormat.FirstLineIndent = 0
        End With
    Next
    ChenMucLuc = "Đã chèn mục lục. Sửa văn bản xong thì bấm lại công cụ này để cập nhật số trang."
End Function

Public Function GiuChuKy(doc As Document) As String
    Dim p As Paragraph, dau As Paragraph, q As Paragraph, t As Table, c As Cell, i As Long
    For Each p In doc.Paragraphs
        If CStr(p.Style) Like "* ChucVu" Then Set dau = p
        If Not dau Is Nothing Then Exit For
    Next
    If dau Is Nothing Then Err.Raise NHAC, , "Chưa thấy chức vụ người ký. Bấm Nhận diện trước, hoặc dùng Gắn loại cho dòng đó."
    daDoi = True
    If dau.Range.Information(wdWithInTable) Then
        Set t = dau.Range.Tables(1)
        t.Rows.AllowBreakAcrossPages = False
        For Each c In t.Range.Cells
            c.Range.ParagraphFormat.KeepWithNext = (c.RowIndex < t.Rows.Count)
        Next
        Set q = t.Range.Paragraphs(1).Previous
    Else
        Set p = dau
        For i = 1 To 12                  ' chức vụ, khoảng ký, họ tên
            If CStr(p.Style) Like "* HoTen" Or p.Next Is Nothing Then Exit For
            p.KeepWithNext = True
            Set p = p.Next
        Next
        Set q = dau.Previous
    End If
    For i = 1 To 5                       ' qua các dòng trống tới đoạn lời văn cuối cùng
        If q Is Nothing Then Exit For
        q.KeepWithNext = True
        q.KeepTogether = True
        If q.Range.Information(wdWithInTable) Then
            On Error Resume Next         ' bảng có ô gộp dọc không cho lấy riêng một hàng, khi đó chỉ giữ được ô cuối
            q.Range.Rows(1).Range.ParagraphFormat.KeepWithNext = True
            On Error GoTo 0
            Exit For
        End If
        If ChuTrong(q.Range.Text) <> "" Then Exit For
        Set q = q.Previous
    Next
    GiuChuKy = "Khối chữ ký nay luôn liền một trang và đi cùng đoạn cuối."
End Function

Public Function XoaTrangTrang(doc As Document) As String
    Dim p As Paragraph, q As Paragraph, n As Long, i As Long, s As String
    For i = 1 To 500
        Set p = doc.Paragraphs(doc.Paragraphs.Count)
        s = p.Range.Text
        If p.Range.ShapeRange.Count > 0 Or p.Range.Start = 0 Then Exit For
        If ChuTrong(s) = "" And p.Range.Start > doc.Sections(doc.Sections.Count).Range.Start Then
            If Len(s) > 1 Then
                doc.Range(p.Range.Start, p.Range.End - 1).Delete
                n = n + 1
                daDoi = True
            End If
            Set q = p.Previous
            If q.Range.Information(wdWithInTable) Then
                ' sau bảng luôn phải có một đoạn, thu nhỏ lại để nó không đẩy sang trang mới
                If p.Range.Font.Size > 1 Then
                    p.Range.Font.Size = 1
                    p.SpaceBefore = 0
                    p.SpaceAfter = 0
                    p.LineSpacingRule = wdLineSpaceExactly
                    p.LineSpacing = 1
                    n = n + 1
                    daDoi = True
                End If
                Exit For
            End If
            p.Style = q.Style            ' giữ định dạng của đoạn đứng trước khi gộp
            p.Format = q.Format
            doc.Range(q.Range.End - 1, q.Range.End).Delete
            n = n + 1
            daDoi = True
        ElseIf Len(s) > 2 And Right$(s, 2) = Chr$(12) & vbCr Then
            doc.Range(p.Range.End - 2, p.Range.End - 1).Delete
            n = n + 1
            daDoi = True
        Else
            Exit For
        End If
    Next
    XoaTrangTrang = IIf(n = 0, "Cuối văn bản không có dòng trống thừa.", "Đã bỏ " & n & " chỗ trống ở cuối.")
End Function

' ---------- Dán từ web ----------
Private Function BoMauWeb(doc As Document) As String
    Dim p As Paragraph, i As Long, n As Long, lk As Long, cc As ContentControl, boQua As Boolean, r As Range
    For i = doc.Hyperlinks.Count To 1 Step -1
        Set r = doc.Hyperlinks(i).Range
        If Not LaMucLuc(doc, r) Then
            r.Font.Underline = wdUnderlineNone
            doc.Hyperlinks(i).Delete
            lk = lk + 1
            daDoi = True
        End If
    Next
    For Each p In doc.Paragraphs
        boQua = LaMucLuc(doc, p.Range)
        For Each cc In p.Range.ContentControls
            If cc.ShowingPlaceholderText Then boQua = True      ' chữ xám là chỗ cần điền
        Next
        If Not boQua Then
            Set r = p.Range
            If (r.Font.Color <> wdColorAutomatic And r.Font.Color <> 0) Or r.HighlightColorIndex <> 0 Or r.Font.Shading.BackgroundPatternColor <> wdColorAutomatic _
                Or p.Format.Shading.BackgroundPatternColor <> wdColorAutomatic Then
                r.Font.Color = wdColorAutomatic
                r.HighlightColorIndex = wdNoHighlight
                r.Font.Shading.Texture = wdTextureNone
                r.Font.Shading.BackgroundPatternColor = wdColorAutomatic
                p.Format.Shading.Texture = wdTextureNone
                p.Format.Shading.BackgroundPatternColor = wdColorAutomatic
                n = n + 1
                daDoi = True
            End If
        End If
    Next
    BoMauWeb = IIf(n + lk = 0, "Không có chữ màu, nền màu hay liên kết.", "Đã đưa " & n & " đoạn về chữ đen, bỏ " & lk & " liên kết.")
End Function

Public Function LaMucLuc(doc As Document, r As Range) As Boolean
    Dim t As TableOfContents
    For Each t In doc.TablesOfContents
        If r.Start >= t.Range.Start And r.Start < t.Range.End Then LaMucLuc = True
    Next
End Function

' ---------- Hoàn tất ----------
Private Function KiemTruocGui(doc As Document) As String
    Dim s As String, cc As ContentControl, n As Long, r As Range, ten As String
    If doc.Revisions.Count > 0 Then s = s & doc.Revisions.Count & " sửa đổi chưa chấp nhận. "
    If doc.Comments.Count > 0 Then s = s & doc.Comments.Count & " ghi chú bên lề. "
    For Each cc In doc.ContentControls
        If cc.ShowingPlaceholderText Then n = n + 1
    Next
    If n > 0 Then s = s & n & " ô chưa điền. "
    If doc.Content.HighlightColorIndex <> 0 Then s = s & "Còn chữ tô sáng. "
    Set r = doc.Content
    r.TextRetrievalMode.IncludeHiddenText = True
    If Len(r.Text) > Len(doc.Content.Text) Then s = s & "Có chữ ẩn. "
    If doc.Content.Font.Hidden <> 0 And InStr(s, "Có chữ ẩn") = 0 Then s = s & "Có chữ ẩn. "
    On Error Resume Next                 ' file hỏng thuộc tính thì bỏ qua phần tên
    ten = doc.BuiltInDocumentProperties("Author")
    On Error GoTo 0
    If s = "" Then s = "Không thấy sửa đổi, ghi chú, chữ ẩn, chỗ tô sáng hay ô trống. "
    If ten <> "" Then s = s & "File ghi tên người soạn: " & Left$(ten, 40) & "."
    KiemTruocGui = Trim$(s)
End Function

Public Sub ChapNhanHet(doc As Document)
    Dim i As Long, r As Range, x As Range
    doc.TrackRevisions = False
    ' Không dùng AcceptAllRevisions: hoàn tác lệnh đó làm Word treo (đo trên Word 16.0.20625)
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            For i = x.Revisions.Count To 1 Step -1
                If i <= x.Revisions.Count Then x.Revisions(i).Accept
            Next
            Set x = x.NextStoryRange
        Loop
    Next
End Sub

Private Function DonTruocGui(doc As Document) As String
    Dim a As Long, b As Long, i As Long
    a = doc.Revisions.Count
    b = doc.Comments.Count
    If a + b = 0 Then
        DonTruocGui = "Không có sửa đổi hay ghi chú nào."
        Exit Function
    End If
    daDoi = True
    ChapNhanHet doc
    For i = doc.Comments.Count To 1 Step -1
        If i <= doc.Comments.Count Then doc.Comments(i).Delete     ' xóa ghi chú gốc thì trả lời của nó mất theo
    Next
    DonTruocGui = "Đã chấp nhận " & a & " sửa đổi, xóa " & b & " ghi chú."
    If doc.Revisions.Count > 0 Then DonTruocGui = DonTruocGui & " Còn " & doc.Revisions.Count & " sửa đổi Word không cho chấp nhận tự động, bạn xem ở tab Xem lại."
End Function

Public Function TenPdf(doc As Document) As String
    Dim noi As String, ten As String, i As Long
    noi = doc.Path
    If noi = "" Or LCase$(Left$(noi, 4)) = "http" Then noi = Options.DefaultFilePath(wdDocumentsPath)
    ten = doc.Name
    If InStrRev(ten, ".") > 1 Then ten = Left$(ten, InStrRev(ten, ".") - 1)
    TenPdf = noi & "\" & ten & ".pdf"
    i = 2
    Do While CreateObject("Scripting.FileSystemObject").FileExists(TenPdf)
        TenPdf = noi & "\" & ten & " (" & i & ").pdf"
        i = i + 1
    Loop
End Function

Private Function XuatPdf(doc As Document) As String
    Dim ten As String
    ten = TenPdf(doc)
    On Error GoTo Hong
    doc.ExportAsFixedFormat OutputFileName:=ten, ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False
    XuatPdf = "Đã lưu: " & ten
    Exit Function
Hong:
    XuatPdf = "Không lưu được PDF ở " & ten & ". Word báo: " & Err.Description
End Function
