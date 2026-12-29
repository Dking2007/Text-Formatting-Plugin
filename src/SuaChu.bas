Option Explicit
' Sửa các mục "Xem lại" chỉ có một đáp án đúng. Có đổi chữ nên chỉ chạy khi người dùng bấm, nút Chuẩn hóa không gọi tới.

Public Function CoTheSua(ByVal he As String, l As clsLoi) As Boolean
    If l.Loai = "sai" Then
        CoTheSua = True
    ElseIf l.Ma = "ke" Or l.Ma = "so_trang" Or l.Ma = "bang" Or l.Ma = "phong_cu" Or l.Ma = "tu_dong" Then
        CoTheSua = (l.GiaTri > 0)
    Else
        CoTheSua = (ChuDung(he, l.Ma, Loi1(l.Vung(1))) <> "")
    End If
End Function

' Chữ của đoạn, không kể dấu hết đoạn hay hết ô
Public Function Loi1(r As Range) As String
    Loi1 = Replace(Replace(r.Text, vbCr, ""), Chr$(7), "")
End Function

' Câu đúng thay cho s, hoặc "" nếu không chắc phải sửa thế nào
Public Function ChuDung(ByVal he As String, ByVal ma As String, ByVal s As String) As String
    Dim k As String, i As Long, kq As String, m() As String
    k = KhongDau(Trim$(s))
    kq = s
    Select Case ma
        Case "quoc_hieu"
            If k Like "cong hoa*viet nam" Then kq = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
        Case "tieu_ngu"
            If k Like "doc lap*tu do*hanh phuc*" Then kq = "Độc lập - Tự do - Hạnh phúc"
        Case "so_0"
            For i = 1 To Len(s)
                If Mid$(s, i, 1) Like "#" Then
                    kq = Left$(s, i - 1) & "0" & Mid$(s, i)
                    Exit For
                End If
            Next
        Case "so_cv": kq = Replace(s, "/CV-", "/", 1, 1, vbBinaryCompare)
        Case "ngay": kq = Them0(Them0(s, "ngày ", 9), "tháng ", 2)
        Case "thang_0": kq = Replace(s, "tháng 0", "tháng ", 1, 1, vbBinaryCompare)
        Case "phay"
            i = InStr(1, s, "ngày ", vbBinaryCompare)
            If i > 1 Then
                k = BoDuoi(Left$(s, i - 1), " ,.;")
                If k <> "" Then kq = k & ", " & Mid$(s, i)
            End If
        Case "vv": kq = "V/v" & Mid$(s, 4)
        Case "can_cu": kq = BoDuoi(s, " ,:") & ";"
        Case "can_cu_cuoi": kq = BoDuoi(s, " ;") & "."
        Case "ten_hoa"
            m = Split(s, " ")
            For i = 0 To UBound(m)
                m(i) = UCase$(Left$(m(i), 1)) & LCase$(Mid$(m(i), 2))
            Next
            kq = Join(m, " ")
        Case "luu"
            i = InStr(1, k, "luu", vbBinaryCompare)
            If i > 0 And Len(k) = Len(Trim$(s)) Then kq = "- Lưu: " & LTrim$(Mid$(Trim$(s), i + 3))
        Case "luu_cham": kq = BoDuoi(s, " ;,") & "."
        Case "ket"
            If Right$(Trim$(s), 1) <> ":" Then kq = BoDuoi(s, " .;,/") & IIf(he = "ND30", "./.", ".")
        Case "vien_dan": kq = Replace(s, "điều", "Điều", 1, 1, vbBinaryCompare)
        Case "cach_doi": kq = " "
        Case "cach_dau"
            Do While Left$(kq, 1) = " " Or Left$(kq, 1) = vbTab Or Left$(kq, 1) = ChrW(160)
                kq = Mid$(kq, 2)
            Loop
        Case "chu_d": kq = Replace(s, ChrW(208), ChrW(272))
    End Select
    If kq <> s Then ChuDung = kq
End Function

Private Function BoDuoi(ByVal s As String, ByVal cac As String) As String
    Do While Len(s) > 0
        If InStr(1, cac, Right$(s, 1), vbBinaryCompare) = 0 Then Exit Do
        s = Left$(s, Len(s) - 1)
    Loop
    BoDuoi = s
End Function

' Thêm số 0 trước số có đúng một chữ số, từ 1 đến lonNhat, đứng ngay sau chữ tim
Private Function Them0(ByVal s As String, ByVal tim As String, ByVal lonNhat As Long) As String
    Dim i As Long, a As String
    Them0 = s
    i = InStr(1, s, tim, vbBinaryCompare)
    If i = 0 Then Exit Function
    i = i + Len(tim)
    a = Mid$(s, i, 2) & " "
    If a Like "[1-9][!0-9]*" And Val(Left$(a, 1)) <= lonNhat Then Them0 = Left$(s, i - 1) & "0" & Mid$(s, i)
End Function

' Sửa mọi mục trong ds, gộp thành một bước Ctrl+Z. Trả về "" nếu xong.
Public Function SuaViec(doc As Document, ByVal he As String, ds As Collection) As String
    Dim l As clsLoi, i As Long, dai As Long, moi As String, cu As String, ke As Boolean, loi As String, ma As Double, boQua As Long
    cu = TatCaChu(doc)
    dai = Len(cu)
    ma = TongMa(cu)
    MoDau doc, "Sửa mục cần xem"
    On Error GoTo Hong
    For Each l In ds
        If l.Loai = "xem" And l.Ma <> "ke" And doc.TrackRevisions Then
            ' đang theo dõi thì chữ cũ vẫn nằm lại nên không so được số chữ
            If ChuDung(he, l.Ma, Loi1(l.Vung(1))) <> "" Then boQua = boQua + 1
        ElseIf l.Loai = "xem" And l.Ma <> "ke" Then
            For i = l.Vung.Count To 1 Step -1
                cu = Loi1(l.Vung(i))
                moi = ChuDung(he, l.Ma, cu)
                If moi <> "" Then
                    dai = dai + Len(moi) - Len(cu)
                    ma = ma + TongMa(moi) - TongMa(cu)
                    ThayDoan doc, l.Vung(i), moi
                    If l.Ma = "tieu_ngu" Or l.Ma = "quoc_hieu" Then ke = True
                End If
            Next
        End If
    Next
    For Each l In ds
        If l.Loai = "xem" And l.Ma = "ke" And l.GiaTri > 0 Then
            For i = l.Vung.Count To 1 Step -1
                cu = VeKe(doc, he, l.Vung(i).Paragraphs(1))
                If cu = "" Then
                    dai = dai + 1
                    ma = ma + 13
                Else
                    dai = dai - Len(cu)
                    ma = ma - TongMa(cu)
                End If
                ke = True
            Next
        End If
    Next
    For Each l In ds
        If l.Ma = "bang" And l.GiaTri > 0 Then
            For i = 1 To l.Vung.Count
                LapTieuDe l.Vung(i).Tables(1)
                daDoi = True
            Next
        End If
        If l.Ma = "so_trang" And l.GiaTri > 0 Then
            cu = TatCaChu(doc)
            moi = doc.Content.Text
            SoTrangChuan doc
            If doc.Content.Text <> moi Then Err.Raise 1000, , "Chữ bị đổi ngoài ý muốn."
            moi = TatCaChu(doc)             ' phần thêm chỉ là đầu trang mới có số
            dai = dai + Len(moi) - Len(cu)
            ma = ma + TongMa(moi) - TongMa(cu)
        End If
    Next
    If ke Then DuyetKe doc, he, Nothing, ds.Count > 1      ' vẽ thêm đường kẻ đẩy dòng dưới xuống, phải căn lại hai cột
    SuaViec = KetThucThay(doc, "", dai, ma)
    If SuaViec = "" And boQua > 0 Then SuaViec = "Văn bản đang theo dõi thay đổi nên còn " & boQua & " mục phải đổi chữ chưa sửa. Vào tab Xem lại, tắt theo dõi rồi bấm lại."
    Exit Function
Hong:
    loi = Err.Description
    SuaViec = KetThucThay(doc, loi, -1)
End Function

' Chỉ thay khúc khác nhau, để chữ hai bên giữ nguyên định dạng
Private Sub ThayDoan(doc As Document, r As Range, ByVal moi As String)
    Dim cu As String, a As Long, b As Long, n As Long, t As Range
    cu = Loi1(r)
    n = IIf(Len(cu) < Len(moi), Len(cu), Len(moi))
    Do While a < n
        If Mid$(cu, a + 1, 1) <> Mid$(moi, a + 1, 1) Then Exit Do
        a = a + 1
    Loop
    Do While b < n - a
        If Mid$(cu, Len(cu) - b, 1) <> Mid$(moi, Len(moi) - b, 1) Then Exit Do
        b = b + 1
    Loop
    ' chỉ chèn thêm thì lấy kèm chữ đứng cạnh, để chữ mới theo định dạng của nó
    If a + b = Len(cu) Then
        If a > 0 Then a = a - 1 Else b = b - 1
    End If
    Set t = doc.Range(r.Characters(a + 1).Start, r.Characters(Len(cu) - b).End)
    If t.Text <> Mid$(cu, a + 1, Len(cu) - a - b) Then Err.Raise 1000, , "Đoạn này có trường hoặc ký tự ẩn, bạn tự sửa giúp."
    t.Text = Mid$(moi, a + 1, Len(moi) - a - b)
    daDoi = True
End Sub
