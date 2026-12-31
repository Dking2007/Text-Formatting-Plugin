Option Explicit
' Soát mâu thuẫn ngay trong văn bản: số tiền và phần bằng chữ, ngày không có thật, thứ lệch ngày, thời hạn ngược,
' dẫn tới Điều hoặc Phụ lục không có. Chỉ báo, không sửa: máy không biết bên nào đúng.
' Chỗ nào có hai cách hiểu thì bỏ qua, thà sót còn hơn báo oan.
' SoatMauThuan chỉ nhận chữ, không đụng Word, nên thu-nghiem/mau_thuan.py chạy thử được bằng cscript.

Private Function LaSo(ByVal c As String) As Boolean
    LaSo = False
    If Len(c) = 1 Then LaSo = (InStr(1, "0123456789", c, vbBinaryCompare) > 0)
End Function

' Đọc số ở vị trí i, dời i qua số đó. -1 nếu không phải số hoặc dài hơn toiDa chữ số
Private Function LaySo(ByVal s As String, i As Long, ByVal toiDa As Long) As Long
    Dim k As Long
    LaySo = -1
    k = i
    Do While LaSo(Mid$(s, k, 1))
        k = k + 1
    Loop
    If k = i Or k - i > toiDa Then Exit Function
    LaySo = CLng(Mid$(s, i, k - i))
    i = k
End Function

Private Function Qua(ByVal s As String, i As Long, ByVal chu As String) As Boolean
    Qua = False
    If Mid$(s, i, Len(chu)) = chu Then
        i = i + Len(chu)
        Qua = True
    End If
End Function

Private Function DuoiLa(ByVal s As String, ByVal chu As String) As Boolean
    DuoiLa = (Right$(s, Len(chu)) = chu)
End Function

Private Function SoNgay(ByVal m As Long, ByVal y As Long) As Long
    SoNgay = 31
    If m = 4 Or m = 6 Or m = 9 Or m = 11 Then SoNgay = 30
    If m = 2 Then
        SoNgay = 28
        If y = 0 Or (y Mod 4 = 0 And (y Mod 100 <> 0 Or y Mod 400 = 0)) Then SoNgay = 29
    End If
End Function

' Ngày bắt đầu ở chữ số thứ i: "05/3/2026" hoặc "05 tháng 3 [năm 2026]" có chữ "ngày" đứng trước. Trả về vị trí ngay sau ngày, 0 nếu không phải
Private Function LayNgay(ByVal s As String, ByVal i As Long, d As Long, m As Long, y As Long) As Long
    Dim k As Long, k2 As Long
    LayNgay = 0
    k = i
    y = 0
    d = LaySo(s, k, 2)
    If d < 0 Then Exit Function
    If Qua(s, k, "/") Then
        m = LaySo(s, k, 2)
        If m < 0 Then Exit Function
        If Not Qua(s, k, "/") Then Exit Function
        y = LaySo(s, k, 4)
        If y < 1900 Or y > 2100 Or Mid$(s, k, 1) = "/" Then Exit Function
    Else
        If Not DuoiLa(Left$(s, i - 1), "ngày ") Then Exit Function
        If Not Qua(s, k, " tháng ") Then Exit Function
        m = LaySo(s, k, 2)
        If m < 0 Then Exit Function
        k2 = k
        If Qua(s, k2, " năm ") Then
            y = LaySo(s, k2, 4)
            If y < 1900 Or y > 2100 Then
                y = 0
            Else
                k = k2
            End If
        End If
    End If
    LayNgay = k
End Function

Private Function NgayDung(ByVal d As Long, ByVal m As Long, ByVal y As Long) As Boolean
    NgayDung = False
    If m >= 1 And m <= 12 And d >= 1 Then NgayDung = (d <= SoNgay(m, y))
End Function

' 0 là Chủ nhật
Private Function ThuCua(ByVal d As Long, ByVal m As Long, ByVal y As Long) As Long
    If m < 3 Then
        m = m + 12
        y = y - 1
    End If
    ThuCua = (d + (13 * (m + 1)) \ 5 + y + y \ 4 - y \ 100 + y \ 400 + 6) Mod 7
End Function

Private Function TenThu(ByVal n As Long) As String
    TenThu = Split("Chủ nhật,thứ Hai,thứ Ba,thứ Tư,thứ Năm,thứ Sáu,thứ Bảy", ",")(n)
End Function

' Thứ ghi ngay trước ngày. -1 nếu không có, hoặc là số thứ tự như "lần thứ hai"
Private Function ThuTruoc(ByVal goc As String) As Long
    Dim t As String, i As Long, ten As Variant, so As String, truoc As String, bo As Variant
    ThuTruoc = -1
    goc = RTrim$(goc)
    If DuoiLa(LCase$(goc), "ngày") Then goc = Left$(goc, Len(goc) - 4)
    Do While Len(goc) > 0 And InStr(1, " ,(-", Right$(goc, 1), vbBinaryCompare) > 0
        goc = Left$(goc, Len(goc) - 1)
    Loop
    t = LCase$(goc)
    If DuoiLa(t, "chủ nhật") Then
        ThuTruoc = 0
        Exit Function
    End If
    ten = Split("hai,ba,tư,năm,sáu,bảy", ",")
    For i = 0 To 5
        If DuoiLa(t, "thứ " & ten(i)) Or DuoiLa(t, "thứ " & (i + 2)) Then
            so = Right$(goc, Len(ten(i)))
            truoc = Trim$(Left$(t, InStrRev(t, "thứ ") - 1))
            For Each bo In Split("lần,kỳ họp,cuộc họp,phiên họp,buổi họp,khóa,khoá,phiên,đợt,kỳ,quý,điểm,người,văn bản", ",")
                If DuoiLa(truoc, bo) Then Exit Function
            Next
            ' "thứ hai" viết thường mà đứng sau chữ khác thì không chắc là thứ trong tuần
            If truoc <> "" And LCase$(Left$(so, 1)) = Left$(so, 1) And Not LaSo(Right$(t, 1)) Then
                If Not (DuoiLa(truoc, "vào") Or DuoiLa(truoc, "họp") Or DuoiLa(truoc, "sáng") Or DuoiLa(truoc, "chiều") Or DuoiLa(truoc, "tối") Or DuoiLa(truoc, ",")) Then Exit Function
            End If
            ThuTruoc = i + 1
            Exit Function
        End If
    Next
End Function

' "một triệu hai trăm năm mươi nghìn đồng chẵn" -> 1250000. -1 nếu có chữ lạ hoặc nói tắt kiểu "một triệu hai"
Public Function ChuRaSo(ByVal s As String) As Double
    Dim t As Variant, x As Variant, n As Double, nhom As Double, cho As Long, k As Long, bac As Double, bacCu As Double, ty As Double, coLinh As Boolean, coTram As Boolean, co As Boolean
    ChuRaSo = -1
    For Each x In Split("., , ,;,:,/", ",")
        If x <> "" Then s = Replace(s, x, " ")
    Next
    s = Replace(s, ",", " ")
    cho = -1
    bacCu = 1E+15
    For Each t In Split(LCase$(Trim$(s)), " ")
        k = -1
        bac = 0
        Select Case t
            Case "không": k = 0
            Case "một", "mốt": k = 1
            Case "hai": k = 2
            Case "ba": k = 3
            Case "bốn", "tư": k = 4
            Case "năm", "lăm", "nhăm": k = 5
            Case "sáu": k = 6
            Case "bảy", "bẩy": k = 7
            Case "tám": k = 8
            Case "chín": k = 9
            Case "linh", "lẻ"
                coLinh = True
            Case "mười"
                If cho >= 0 Then Exit Function
                nhom = nhom + 10
                coLinh = True
                co = True
            Case "mươi"
                If cho < 1 Then Exit Function
                nhom = nhom + cho * 10
                cho = -1
                coLinh = True
            Case "trăm"
                If cho < 0 Or coTram Then Exit Function
                nhom = nhom + cho * 100
                cho = -1
                coTram = True
            Case "nghìn", "ngàn": bac = 1000
            Case "triệu": bac = 1000000
            Case "tỷ", "tỉ": bac = 1000000000
            Case "", "đồng", "chẵn", "việt", "nam", "vnđ"
            Case Else: Exit Function
        End Select
        If k >= 0 Then
            If cho >= 0 Then Exit Function
            cho = k
            co = True
        ElseIf bac > 0 Then
            If cho >= 0 And coTram And Not coLinh Then Exit Function
            If cho >= 0 Then nhom = nhom + cho
            If bac = 1000000000 Then
                ' "hai nghìn ba trăm tỷ" và "hai nghìn tỷ ba trăm tỷ" là một
                If n >= 1000000 Or (ty > 0 And (n > 0 Or ty < 1000 Or ty Mod 1000 <> 0)) Then Exit Function
                ty = ty + n + nhom
                n = 0
            Else
                If bac >= bacCu Then Exit Function
                n = n + nhom * bac
            End If
            bacCu = bac
            nhom = 0
            cho = -1
            coLinh = False
            coTram = False
        End If
    Next
    If Not co Then Exit Function
    If cho >= 0 Then
        If Not coLinh And (coTram Or bacCu < 1E+15) Then Exit Function
        nhom = nhom + cho
    End If
    ChuRaSo = ty * 1000000000 + n + nhom
End Function

Private Function CoCham(ByVal x As Double) As String
    Dim s As String, kq As String
    s = CStr(x)
    Do While Len(s) > 3
        kq = "." & Right$(s, 3) & kq
        s = Left$(s, Len(s) - 3)
    Loop
    CoCham = s & kq
End Function

' Số đứng ngay trước "(bằng chữ", chỉ cho phép đơn vị đồng ở giữa. batDau là vị trí chữ số đầu. -1 nếu không chắc
Private Function SoTruoc(ByVal s As String, batDau As Long) As Double
    Dim i As Long, k As Long, x As Variant, t As String, m As Variant
    SoTruoc = -1
    t = RTrim$(s)
    For Each x In Split("đồng,vnđ,vnd,đ", ",")
        If DuoiLa(t, x) Then
            t = RTrim$(Left$(t, Len(t) - Len(x)))
            Exit For
        End If
    Next
    i = Len(t)
    Do While i > 0
        If Not (LaSo(Mid$(t, i, 1)) Or Mid$(t, i, 1) = ".") Then Exit Do
        i = i - 1
    Loop
    batDau = i + 1
    t = Mid$(t, batDau)
    If t = "" Or Len(t) > 19 Then Exit Function
    If i > 0 Then
        If InStr(1, ",/-", Mid$(s, i, 1), vbBinaryCompare) > 0 Then Exit Function
    End If
    m = Split(t, ".")
    For k = 0 To UBound(m)
        If m(k) = "" Or (k > 0 And Len(m(k)) <> 3) Then Exit Function
        If UBound(m) > 0 And k = 0 And Len(m(k)) > 3 Then Exit Function
    Next
    SoTruoc = CDbl(Join(m, ""))
End Function

Private Function Dong(ByVal doan As Long, ByVal tu As Long, ByVal den As Long, ByVal ma As String, ByVal ten As String, ByVal dung As String) As String
    Dong = doan & vbTab & tu & vbTab & (den - tu) & vbTab & ma & vbTab & ten & vbTab & dung & vbLf
End Function

Private Function SoatTien(ByVal n As Long, ByVal s As String) As String
    Dim i As Long, j As Long, k As Long, a As Double, b As Double, tu As Long, kq As String
    i = InStr(1, s, "(bằng chữ", vbBinaryCompare)
    Do While i > 0
        j = InStr(i, s, ")", vbBinaryCompare)
        If j = 0 Then Exit Do
        k = i + Len("(bằng chữ")
        a = SoTruoc(Left$(s, i - 1), tu)
        b = ChuRaSo(Mid$(s, k, j - k))
        If a >= 0 And b >= 0 And a <> b Then
            kq = kq & Dong(n, tu, j + 1, "tien_chu", "Số tiền và phần bằng chữ lệch nhau", "Phần số là " & CoCham(a) & ", phần chữ là " & CoCham(b) & ". Xem lại bên nào đúng")
        End If
        i = InStr(j, s, "(bằng chữ", vbBinaryCompare)
    Loop
    SoatTien = kq
End Function

Private Function SoatNgay(ByVal n As Long, ByVal goc As String, ByVal s As String) As String
    Dim i As Long, het As Long, d As Long, m As Long, y As Long, t As Long, kq As String
    Dim cu As Double, hetCu As Long, dauCu As Long, giua As String, nay As Double
    i = 1
    Do While i <= Len(s)
        het = 0
        If LaSo(Mid$(s, i, 1)) Then
            If i = 1 Then
                het = LayNgay(s, i, d, m, y)
            ElseIf InStr(1, "0123456789/.,-", Mid$(s, i - 1, 1), vbBinaryCompare) = 0 Then
                het = LayNgay(s, i, d, m, y)
            End If
        End If
        If het = 0 Then
            i = i + 1
        Else
            nay = 0
            If Not NgayDung(d, m, y) Then
                If m < 1 Or m > 12 Then
                    kq = kq & Dong(n, i, het, "ngay_sai", "Ngày không có thật", "Không có tháng " & m)
                Else
                    kq = kq & Dong(n, i, het, "ngay_sai", "Ngày không có thật", "Tháng " & m & " chỉ có " & SoNgay(m, y) & " ngày")
                End If
            ElseIf y > 0 Then
                nay = y * 10000# + m * 100 + d
                t = ThuTruoc(Left$(goc, i - 1))
                If t >= 0 And t <> ThuCua(d, m, y) Then
                    kq = kq & Dong(n, i, het, "thu_ngay", "Thứ và ngày lệch nhau", "Ngày này là " & TenThu(ThuCua(d, m, y)) & ", văn bản ghi " & TenThu(t))
                End If
                If cu > 0 Then
                    giua = Trim$(Mid$(s, hetCu, i - hetCu))
                    If (giua = "đến" Or giua = "đến ngày" Or giua = "đến hết" Or giua = "đến hết ngày") And nay < cu And (DuoiLa(Left$(s, dauCu - 1), "từ ") Or DuoiLa(Left$(s, dauCu - 1), "từ ngày ")) Then
                        kq = kq & Dong(n, dauCu, het, "han_nguoc", "Ngày kết thúc trước ngày bắt đầu", "Xem lại hai ngày này")
                    End If
                End If
            End If
            cu = nay
            hetCu = het
            dauCu = i
            i = het
        End If
    Loop
    SoatNgay = kq
End Function

' Sau số có phải dẫn tới chính văn bản này không: "Điều 7 Quyết định này", "Phụ lục II ban hành kèm theo Quy chế này"
Private Function TroVeDay(ByVal sau As String) As Boolean
    Dim x As Variant, k As Long
    TroVeDay = False
    k = 1
    If Not Qua(sau, k, " ") Then Exit Function
    If Qua(sau, k, "ban hành ") Then k = k
    If Qua(sau, k, "kèm theo ") Then k = k
    If Qua(sau, k, "của ") Then k = k
    For Each x In Split("quyết định,quy chế,quy định,nghị quyết,điều lệ,nội quy,hợp đồng,thông tư,nghị định,quy trình,kế hoạch,đề án,phương án,hướng dẫn,công văn,báo cáo,thông báo,văn bản", ",")
        If Mid$(sau, k, Len(x) + 4) = x & " này" Then
            TroVeDay = True
            Exit Function
        End If
    Next
End Function

Private Function LayMa(ByVal s As String, i As Long) As String
    Dim k As Long
    k = i
    Do While k <= Len(s)
        If InStr(1, "0123456789ivxlc", Mid$(s, k, 1), vbBinaryCompare) = 0 Then Exit Do
        k = k + 1
    Loop
    LayMa = Mid$(s, i, k - i)
    ' "Phụ lục là": chữ l của một từ, không phải số La Mã
    If k <= Len(s) Then
        If InStr(1, " .,;:)/" & Chr(34), Mid$(s, k, 1), vbBinaryCompare) = 0 Then LayMa = ""
    End If
    If LayMa <> "" Then i = k
End Function

Private Function SoatDan(ByVal n As Long, ByVal s As String, ByVal loai As String, ByVal co As String, ByVal ma As String, ByVal ten As String) As String
    Dim i As Long, k As Long, so As String, kq As String
    i = InStr(1, s, loai, vbBinaryCompare)
    Do While i > 0
        k = i + Len(loai)
        so = LayMa(s, k)
        If so <> "" And InStr(1, co, "," & so & ",", vbBinaryCompare) = 0 Then
            If TroVeDay(Mid$(s, k)) Then kq = kq & Dong(n, i, k, ma, ten, "Văn bản chỉ có: " & UCase$(Replace(Mid$(co, 2, Len(co) - 2), ",", ", ")))
        End If
        i = InStr(k, s, loai, vbBinaryCompare)
    Loop
    SoatDan = kq
End Function

' ds: chữ của từng đoạn. Mỗi dòng trả về: số thứ tự đoạn, vị trí (từ 1), độ dài, mã, tên lỗi, lời nhắc; cách nhau bằng tab
Public Function SoatMauThuan(ds As Variant) As String
    Dim i As Long, k As Long, s As String, kq As String, dieu As String, phu As String, so As String, thuong() As String
    ReDim thuong(UBound(ds))
    dieu = ","
    phu = ","
    For i = LBound(ds) To UBound(ds)
        s = LCase$(Replace(Replace(Replace(ds(i), ChrW(160), " "), vbTab, " "), Chr(11), " "))
        thuong(i) = s
        k = 1
        If Left$(s, 5) = "điều " Then
            k = 6
            so = LayMa(s, k)
            If so <> "" And (Left$(LTrim(Mid$(s, k)), 1) = "." Or Left$(LTrim(Mid$(s, k)), 1) = ":") Then dieu = dieu & so & ","
        ElseIf Left$(s, 8) = "phụ lục " Then
            k = 9
            so = LayMa(s, k)
            If so <> "" And Not TroVeDay(Mid$(s, k)) Then phu = phu & so & ","
        End If
    Next
    For i = LBound(ds) To UBound(ds)
        s = thuong(i)
        If Len(s) = Len(ds(i)) Then
            kq = kq & SoatTien(i, s) & SoatNgay(i, ds(i), s)
            If dieu <> "," Then kq = kq & SoatDan(i, s, "điều ", dieu, "dan_dieu", "Dẫn tới Điều không có trong văn bản")
            If phu <> "," Then kq = kq & SoatDan(i, s, "phụ lục ", phu, "dan_phu_luc", "Dẫn tới Phụ lục không có trong văn bản")
        End If
    Next
    SoatMauThuan = kq
End Function

' ---------- Phần dùng Word ----------

Public Sub KiemMauThuan(kq As Collection, doc As Document)
    Dim ds() As String, cho As New Collection, p As Paragraph, n As Long, x As Variant, m() As String, r As Range, s As String
    ReDim ds(doc.Paragraphs.Count)
    For Each p In doc.Paragraphs
        s = p.Range.Text
        Do While Len(s) > 0 And (Right$(s, 1) = vbCr Or Right$(s, 1) = Chr$(7))
            s = Left$(s, Len(s) - 1)
        Loop
        ds(n) = s
        cho.Add p.Range
        n = n + 1
    Next
    For Each x In Split(SoatMauThuan(ds), vbLf)
        If x <> "" Then
            m = Split(x, vbTab)
            s = Mid$(ds(CLng(m(0))), CLng(m(1)), CLng(m(2)))
            Set r = cho.Item(CLng(m(0)) + 1).Duplicate
            ' Đoạn có trường ẩn thì vị trí chữ lệch, khi đó chỉ vào cả đoạn
            If doc.Range(r.Start + CLng(m(1)) - 1, r.Start + CLng(m(1)) - 1 + CLng(m(2))).Text = s Then r.SetRange r.Start + CLng(m(1)) - 1, r.Start + CLng(m(1)) - 1 + CLng(m(2))
            ThemLoi kq, "xem", m(3), m(4) & ": " & Left$(s, 40), Left$(s, 60), m(5), 0, "than", r
        End If
    Next
End Sub
