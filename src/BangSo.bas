Option Explicit
' Soát số trong bảng: dòng tổng, cột tổng, số lượng nhân đơn giá. Chỉ báo, không sửa: máy không biết số nào đúng.
' Bảng nào không chắc cách cộng thì bỏ qua, trừ khi cột khác hoặc hàng khác cộng đúng theo cùng cách.
' SoatBangSo và LuoiXml chỉ nhận chữ, không đụng Word, nên thu-nghiem/bang_so.py chạy thử được bằng cscript.

Private Function ToanSo(ByVal s As String) As Boolean
    Dim i As Long
    ToanSo = (Len(s) > 0)
    For i = 1 To Len(s)
        If InStr("0123456789", Mid(s, i, 1)) = 0 Then ToanSo = False
    Next
End Function

Private Function GonO(ByVal s As String) As String
    Dim x As Variant
    For Each x In Array(7, 9, 10, 11, 13, 160)
        s = Replace(s, ChrW(x), " ")
    Next
    s = Replace(Replace(s, ChrW(8211), "-"), ChrW(8722), "-")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    GonO = LCase(Trim(s))
End Function

' kieu 0: 1.234,5  kieu 1: 1,234.5. Trả về 0: không phải số, 1: số, 2: ô trống hoặc gạch ngang. le: số chữ số sau dấu thập phân
Private Function DocO(ByVal s As String, ByVal kieu As Long, gt As Double, le As Long) As Long
    Dim m As Variant, g As Variant, am As Boolean, i As Long, t As String
    DocO = 0
    gt = 0: le = 0
    s = GonO(s)
    If s = "" Or s = "-" Then
        DocO = 2
        Exit Function
    End If
    If Right(s, 5) = " đồng" Then s = Left(s, Len(s) - 5)
    s = Replace(s, " ", "")
    If Left(s, 1) = "(" And Right(s, 1) = ")" Then
        s = Mid(s, 2, Len(s) - 2)
        am = True
    ElseIf Left(s, 1) = "-" Then
        s = Mid(s, 2)
        am = True
    End If
    If s = "" Or Len(s) > 20 Then Exit Function
    If kieu = 1 Then s = Replace(Replace(Replace(s, ".", "_"), ",", "."), "_", ",")
    m = Split(s, ",")
    If UBound(m) > 1 Then Exit Function
    If UBound(m) = 1 Then
        If Not ToanSo(m(1)) Then Exit Function
        le = Len(m(1))
        t = m(1)
    End If
    g = Split(m(0), ".")
    If UBound(g) < 0 Then Exit Function
    For i = 0 To UBound(g)
        If Not ToanSo(g(i)) Then Exit Function
        If i > 0 And Len(g(i)) <> 3 Then Exit Function
        If i = 0 And UBound(g) > 0 And (Len(g(0)) > 3 Or Left(g(0), 1) = "0") Then Exit Function
    Next
    If Len(Join(g, "")) + le > 15 Then Exit Function
    gt = CDbl(Join(g, "") & t) / 10 ^ le
    If am Then gt = -gt
    DocO = 1
End Function

Private Function SoRa(ByVal gt As Double, ByVal le As Long) As String
    Dim s As String, n As String, i As Long
    s = CStr(Int(Abs(gt) * 10 ^ le + 0.5))
    Do While Len(s) <= le
        s = "0" & s
    Loop
    n = Left(s, Len(s) - le)
    For i = Len(n) - 3 To 1 Step -3
        n = Left(n, i) & "." & Mid(n, i + 1)
    Next
    If le > 0 Then n = n & "," & Right(s, le)
    If gt < 0 Then n = "-" & n
    SoRa = n
End Function

' 0: không phải dòng tổng, 1: dòng tổng, 2: có chữ tổng nhưng không chắc
Private Function LaTong(ByVal s As String) As Long
    Dim x As Variant
    LaTong = 0
    s = GonO(s)
    Do While Len(s) > 0 And InStr(":.;,*", Right(" " & s, 1)) > 0
        s = Left(s, Len(s) - 1)
    Loop
    s = Trim(s)
    If s = "tổng" Or s = "cộng" Then LaTong = 1
    For Each x In Array("tổng cộng", "tổng số", "tổng (", "cộng (", "cộng:", "tổng:", "tổng kinh phí", "tổng dự toán", "tổng tiền", "tổng giá trị", "tổng chi phí", "cộng mục", "cộng phần", "cộng nhóm")
        If Left(s, Len(x)) = x Then LaTong = 1
    Next
    If LaTong = 0 And (Left(s, 5) = "tổng " Or Left(s, 5) = "cộng ") Then LaTong = 2
End Function

Private Function CoChu(ByVal s As String, ds As Variant) As Boolean
    Dim x As Variant
    CoChu = False
    For Each x In ds
        If InStr(s, x) > 0 Then CoChu = True
    Next
End Function

' Bậc của hàng, đọc từ ô đầu: 1, 2 | I, II, A | 1.1 | a), gạch đầu dòng, để trống | chữ
Private Function BacHang(ByVal s As String) As String
    Dim g As String, i As Long
    g = GonO(s)
    Do While Len(g) > 0 And InStr(".)", Right(" " & g, 1)) > 0
        g = Left(g, Len(g) - 1)
    Loop
    BacHang = "chu"
    If ToanSo(g) Then
        BacHang = "so"
    ElseIf g = "" Or g = "-" Or g = "+" Or g = "*" Then
        BacHang = "con"
    ElseIf Len(g) = 1 And LCase(Left(Trim(s), 1)) = Left(Trim(s), 1) And g <> "i" Then
        BacHang = "con"
    ElseIf ToanSo(Replace(g, ".", "")) Then
        BacHang = "cham"
    ElseIf Len(g) <= 5 Then
        BacHang = "la"
        For i = 1 To Len(g)
            If InStr("ivxlc", Mid(g, i, 1)) = 0 And Len(g) > 1 Then BacHang = "chu"
        Next
    End If
End Function

' Hàng đánh số cột (1) (2) (3) hoặc hàng ghi năm, nằm ngay dưới tiêu đề
Private Function HangPhu(o As Variant, ByVal r As Long, ByVal sc As Long) As Boolean
    Dim c As Long, s As String, n As Long, tt As Long, nam As Long, k As Long
    HangPhu = False
    For c = 0 To sc - 1
        s = GonO(o(r, c))
        If s <> "" Then
            n = n + 1
            k = InStr(s, "=")
            If k > 0 Then s = Trim(Left(s, k - 1))
            s = Replace(Replace(s, "(", ""), ")", "")
            If ToanSo(s) And Len(s) < 5 Then
                If CLng(s) = c + 1 Or CLng(s) = c Then tt = tt + 1
                If CLng(s) > 1900 And CLng(s) < 2100 Then nam = nam + 1
            ElseIf Len(s) = 1 Then
                tt = tt + 1
            End If
        End If
    Next
    If n > 1 And tt = n And GonO(o(r + 1, 0)) <> "2" Then HangPhu = True      ' hàng sau là số 2 thì đây là hàng số liệu đầu tiên
    If nam > 0 And nam = n Then HangPhu = True
End Function

' o(hàng, cột): chữ của ô. Ô bị ô bên trái gộp sang thì ghi ChrW(1) rồi tới chữ của ô gộp.
' Mỗi dòng trả về: hàng, cột, mã, tên lỗi, lời nhắc
Public Function SoatBangSo(o As Variant, ByVal sh As Long, ByVal sc As Long) As String
    Dim loai As Variant, bac As Variant, dau As Variant, nhan As Variant, r As Long, c As Long, k As Long, i As Long, dl As Long, gt As Double, le As Long, phuc As Boolean, bac1 As String, s As String, kq As String
    If sh < 3 Or sc < 2 Then Exit Function
    ReDim loai(sh)
    ReDim bac(sh)
    ReDim dau(sc)
    ReDim nhan(sc)
    dl = -1
    For r = 0 To sh - 1
        loai(r) = 0
        If r > 0 Then
            For c = 1 To sc - 1
                If DocO(o(r, c), 0, gt, le) = 1 Or DocO(o(r, c), 1, gt, le) = 1 Then loai(r) = 1
            Next
            If dl < 0 And loai(r) = 1 And r < 5 Then
                If HangPhu(o, r, sc) Then loai(r) = 0
            End If
        End If
        If loai(r) = 1 Then
            If dl < 0 Then dl = r
            k = 0: i = 0
            For c = 0 To sc - 1
                s = GonO(Replace(o(r, c), ChrW(1), ""))
                If s <> "" And i < 2 Then
                    i = i + 1
                    If k <> 1 And LaTong(s) > 0 Then k = LaTong(s)
                End If
            Next
            If k = 1 Then loai(r) = 2
            If k = 2 Then phuc = True
            bac(r) = BacHang(Replace(o(r, 0), ChrW(1), ""))
            If loai(r) = 1 Then
                If bac1 = "" Then bac1 = bac(r)
                If bac(r) <> bac1 Then
                    If loai(r - 1) = 2 And GonO(o(r, 0)) = "" Then bac(r) = bac1 Else phuc = True      ' dòng thuế nằm dưới dòng Cộng
                End If
            End If
        End If
        If dl >= 0 Then
            For c = 0 To 1
                If CoChu(GonO(o(r, c)), Array("trong đó", "bao gồm", "giảm", "trừ", "chiết khấu", "khấu hao", "còn lại", "chênh lệch", "tồn")) Then phuc = True
            Next
        End If
    Next
    If dl < 0 Then Exit Function
    For c = 0 To sc - 1
        For r = 0 To dl - 1
            s = GonO(Replace(o(r, c), ChrW(1), ""))
            If s <> "" And Not (r > 0 And HangPhu(o, r, sc)) Then
                dau(c) = dau(c) & " " & s
                nhan(c) = s
            End If
        Next
    Next
    For r = dl To sh - 1
        If loai(r) = 2 Then kq = kq & SoatDongTong(o, r, sh, sc, loai, bac, dau, nhan, phuc)
    Next
    SoatBangSo = kq & SoatTich(o, sh, sc, loai, dau) & SoatCotTong(o, sh, sc, loai, dau, nhan)
End Function

' Các hàng cộng vào dòng tổng d theo cách h: 0 từ dòng tổng trước tới đây, 1 mọi hàng, 2 các dòng tổng trước, 3 dòng tổng trước và các hàng sau nó, từ 4 là mọi hàng cùng một bậc
Private Function TrongCach(ByVal h As Long, ByVal r As Long, ByVal d As Long, ByVal truoc As Long, ByVal xuoi As Boolean, loai As Variant, bac As Variant) As Boolean
    Dim x As Variant
    TrongCach = False
    If loai(r) = 0 Or r = d Or (r < d) <> xuoi Then Exit Function
    Select Case h
        Case 0: TrongCach = (loai(r) = 1 And ((xuoi And r > truoc) Or (Not xuoi And r < truoc)))
        Case 1: TrongCach = (loai(r) = 1)
        Case 2: TrongCach = (loai(r) = 2)
        Case 3: TrongCach = (r = truoc) Or (loai(r) = 1 And ((xuoi And r > truoc) Or (Not xuoi And r < truoc)))
        Case Else
            x = Array("so", "la", "cham", "con", "chu")
            TrongCach = (loai(r) = 1 And bac(r) = x(h - 4))
    End Select
End Function

Private Function SoatDongTong(o As Variant, ByVal d As Long, ByVal sh As Long, ByVal sc As Long, loai As Variant, bac As Variant, dau As Variant, nhan As Variant, ByVal phuc As Boolean) As String
    Dim c As Long, h As Long, r As Long, xuoi As Boolean, truoc As Long, sauCon As Boolean, kieu As Long, gt As Double, le As Long, vT As Double, leDong As Long, tong As Double, v2 As Variant, leM As Long, n As Long, doc As Long
    Dim khop As Variant, kqH As Variant, duoc As Variant, leC As Variant, soH As Variant, ghi As Variant, chon As Long, demC As Long, kq As String, lech As Double
    xuoi = False
    For r = 0 To d - 1
        If loai(r) = 1 Then xuoi = True
    Next
    truoc = IIf2(xuoi, -1, sh)
    For r = 0 To sh - 1
        If loai(r) = 2 And r <> d And (r < d) = xuoi Then
            If xuoi Or truoc = sh Then truoc = r
        End If
        If loai(r) = 2 And r > d Then sauCon = True
    Next
    ReDim khop(8)
    ReDim duoc(sc)
    ReDim kqH(sc, 8)
    ReDim soH(sc, 8)
    ReDim leC(sc)
    ReDim ghi(sc)
    For c = 1 To sc - 1
        duoc(c) = 0              ' 0: bỏ qua, 1: cộng đúng theo một cách, 2: không cách nào đúng
        If Not CoChu(dau(c), Array("đơn giá", "tỷ lệ", "tỉ lệ", "%", "bình quân", "trung bình", "tốc độ", "hệ số", "điểm", "so sánh", "so với", "lũy kế", "luỹ kế", "định mức", "tỷ trọng", "tỉ trọng", "ghi chú")) Then
            For kieu = 1 To 0 Step -1
                If duoc(c) <> 1 And DocO(o(d, c), kieu, vT, leDong) = 1 Then
                    doc = 1
                    leM = 0
                    For r = 0 To sh - 1
                        If loai(r) <> 0 Then
                            If DocO(o(r, c), kieu, gt, le) = 0 Then doc = 0
                            If le > leM Then leM = le
                        End If
                    Next
                    If doc = 1 Then
                        duoc(c) = 2
                        ghi(c) = vT
                        leC(c) = leM
                        For h = 0 To 8
                            tong = 0: n = 0
                            For r = 0 To sh - 1
                                If TrongCach(h, r, d, truoc, xuoi, loai, bac) Then
                                    If DocO(o(r, c), kieu, gt, le) = 1 Then
                                        tong = tong + gt
                                        n = n + 1
                                    End If
                                End If
                            Next
                            kqH(c, h) = tong
                            soH(c, h) = n
                            If n > 0 And Abs(tong - vT) <= DungSai(leM, leDong, n) Then
                                duoc(c) = 1
                                If n > 1 And vT <> 0 Then khop(h) = khop(h) + 1
                            End If
                        Next
                    End If
                End If
            Next
        End If
    Next
    ' Cách cộng: theo cách mà cột khác cộng đúng, không có thì chỉ dám kết luận với bảng một bậc
    chon = -1
    For Each v2 In Array(1, 0, 3, 2, 4, 5, 6, 7, 8)
        If khop(v2) > demC Then
            demC = khop(v2)
            chon = v2
        End If
    Next
    If chon < 0 Then
        If phuc Then Exit Function
        chon = 1
        If sauCon And xuoi Then chon = 0
    End If
    For c = 1 To sc - 1
        If duoc(c) = 2 Then
            If soH(c, chon) > 1 Then
                lech = ghi(c) - kqH(c, chon)
                kq = kq & d & vbTab & c & vbTab & "bang_tong" & vbTab & "Dòng tổng lệch, cột " & (c + 1) & vbTab & "Cộng lại được " & SoRa(kqH(c, chon), leC(c)) & ", lệch " & SoRa(Abs(lech), leC(c))
                If Abs(lech) * 10 ^ leC(c) <= soH(c, chon) / 2 Then kq = kq & ", có thể do làm tròn"
                kq = kq & vbLf
            End If
        End If
    Next
    SoatDongTong = kq
End Function

Private Function DungSai(ByVal leM As Long, ByVal leDong As Long, ByVal n As Long) As Double
    DungSai = 0.001
    If leM > 0 Then DungSai = 0.5 * 10 ^ -leDong + 0.5 * n * 10 ^ -leM + 0.0000001
End Function

Private Function IIf2(ByVal dung As Boolean, ByVal a As Long, ByVal b As Long) As Long
    If dung Then IIf2 = a Else IIf2 = b
End Function

' Số lượng x đơn giá = thành tiền. Chỉ báo khi phần lớn các hàng khác nhân đúng, tức là hiểu đúng cột và đơn vị tính.
Private Function SoatTich(o As Variant, ByVal sh As Long, ByVal sc As Long, loai As Variant, dau As Variant) As String
    Dim c As Long, r As Long, kieu As Long, a As Long, b As Long, t As Long, x As Double, y As Double, z As Double, lx As Long, ly As Long, lz As Long, dung As Long, sai As Long, kq As String, s As String
    a = -1: b = -1: t = -1
    For c = 0 To sc - 1
        s = Trim(dau(c))
        If CoChu(s, Array("số lượng", "khối lượng")) Or s = "sl" Then a = IIf2(a = -1, c, -2)
        If CoChu(s, Array("đơn giá")) Then b = IIf2(b = -1, c, -2)
        If CoChu(s, Array("thành tiền")) Then t = IIf2(t = -1, c, -2)
    Next
    If a < 0 Or b < 0 Or t < 0 Then Exit Function
    For c = 0 To t - 1                  ' còn nhân thêm số tháng, thuế... thì không phải chỉ số lượng nhân đơn giá
        If c <> a And c <> b And CoChu(dau(c), Array("tháng", "ngày", "buổi", "tiết", "đêm", "giờ", "số lần", "số người", "thời gian", "hệ số", "thuế", "vat", "chiết khấu", "giảm")) Then Exit Function
    Next
    For kieu = 0 To 1
        dung = 0: sai = 0: kq = ""
        For r = 1 To sh - 1
            If loai(r) = 1 Then
                If DocO(o(r, a), kieu, x, lx) = 1 And DocO(o(r, b), kieu, y, ly) = 1 And DocO(o(r, t), kieu, z, lz) = 1 Then
                    If Abs(x * y - z) <= 0.5 * 10 ^ -lz + 0.0001 Then
                        dung = dung + 1
                    ElseIf lx > 0 And Abs(x * y - z) <= 0.5 * 10 ^ -lx * Abs(y) + 1 Then      ' số lượng ghi đã làm tròn
                        dung = dung + 0
                    Else
                        sai = sai + 1
                        kq = kq & r & vbTab & t & vbTab & "bang_tich" & vbTab & "Thành tiền lệch, hàng " & (r + 1) & vbTab & "Số lượng nhân đơn giá được " & SoRa(x * y, lz) & vbLf
                    End If
                End If
            End If
        Next
        If dung > sai Then
            SoatTich = kq
            Exit Function
        End If
    Next
End Function

' Cột "Tổng số" bằng tổng các cột bên phải hoặc bên trái nó, tới cột tổng khác. Chỉ báo khi có từ hai hàng cộng đúng và không ít hơn số hàng lệch.
Private Function SoatCotTong(o As Variant, ByVal sh As Long, ByVal sc As Long, loai As Variant, dau As Variant, nhan As Variant) As String
    Dim t As Long, huong As Long, c As Long, r As Long, kieu As Long, x As Double, le As Long, z As Double, lz As Long, leM As Long, n As Long, tong As Double, dung As Long, sai As Long, kq As String, k As Long, hong As Boolean
    Dim het As String
    For c = 0 To sc - 1
        het = het & " " & dau(c)
    Next
    ' Nữ, đảng viên là một phần của tổng, không cộng lại thành tổng
    If CoChu(het, Array("đảng viên", "đoàn viên")) Or (InStr(het & " ", " nữ ") > 0 And InStr(het & " ", " nam ") = 0) Then Exit Function
    For t = 1 To sc - 1
        If LaTong(nhan(t)) = 1 Then
            For huong = 1 To -1 Step -2
                For kieu = 0 To 1
                    dung = 0: sai = 0: kq = ""
                    For r = 1 To sh - 1
                        If loai(r) > 0 And DocO(o(r, t), kieu, z, lz) = 1 Then
                            tong = 0: n = 0: leM = lz: hong = False
                            c = t + huong
                            Do While c > 0 And c < sc
                                If LaTong(nhan(c)) = 1 Then Exit Do
                                If Not CoChu(dau(c), Array("đơn giá", "ghi chú", "%", "tỷ lệ", "tỉ lệ")) Then
                                    k = DocO(o(r, c), kieu, x, le)
                                    If k = 1 Then
                                        tong = tong + x
                                        n = n + 1
                                        If le > leM Then leM = le
                                    End If
                                    If k = 0 And huong = 1 Then hong = True
                                End If
                                c = c + huong
                            Loop
                            If n > 1 And Not hong Then
                                If Abs(tong - z) <= DungSai(leM, lz, n) Then
                                    dung = dung + 1
                                Else
                                    sai = sai + 1
                                    kq = kq & r & vbTab & t & vbTab & "bang_ngang" & vbTab & "Cột tổng lệch, hàng " & (r + 1) & vbTab & "Cộng ngang được " & SoRa(tong, leM) & ", lệch " & SoRa(Abs(tong - z), leM) & vbLf
                                End If
                            End If
                        End If
                    Next
                    If dung >= 2 And dung >= sai Then
                        SoatCotTong = SoatCotTong & kq
                        huong = -1
                        kieu = 1
                    End If
                Next
            Next
        End If
    Next
End Function

' Cách ghi trong bảng: tên cột và ô viết thường chữ đầu, số lẫn kiểu 3000 với 3.200, số thứ tự lẫn kiểu 1, 2., 03.
' Mỗi dòng trả về: hàng, cột, mã
Public Function SoatO(o As Variant, ByVal sh As Long, ByVal sc As Long) As String
    Dim r As Long, c As Long, s As String, g As String, hoa As Long, thuong As Long, kq As String, gt As Double, le As Long, coCham As Boolean, chamCot As Boolean, dau As String, n As Long, a As Long, b As Long, d As Long
    If sh < 2 Or sc < 2 Then Exit Function
    For c = 0 To sc - 1                          ' hàng đầu có số liệu thì không phải hàng tiêu đề
        If DocO(o(0, c), 0, gt, le) = 1 Or Len(o(0, c)) > 80 Then Exit Function
    Next
    For c = 0 To sc - 1
        g = GonO(o(0, c))
        If (g = "stt" Or g = "tt") And Trim(o(0, c)) <> UCase(g) Then
            kq = kq & "0" & vbTab & c & vbTab & "o_hoa" & vbLf
        ElseIf ThuongDau(o(0, c)) Then
            kq = kq & "0" & vbTab & c & vbTab & "o_hoa" & vbLf
        End If
        hoa = 0: thuong = 0
        For r = 1 To sh - 1
            s = Trim(o(r, c))
            If ThuongDau(s) Then
                thuong = thuong + 1
            ElseIf Len(s) > 1 And UCase(Left(s, 1)) = Left(s, 1) And LCase(Left(s, 1)) <> Left(s, 1) Then
                hoa = hoa + 1
            End If
        Next
        If hoa > 1 And hoa > thuong And thuong > 0 Then
            For r = 1 To sh - 1
                If ThuongDau(o(r, c)) Then kq = kq & r & vbTab & c & vbTab & "o_hoa" & vbLf
            Next
        End If
    Next
    ' Có ô nào dùng dấu chấm, dấu phẩy theo kiểu khác thì không biết bảng ghi theo kiểu nào, nên thôi
    For r = 1 To sh - 1
        For c = 1 To sc - 1
            g = GonO(o(r, c))
            If InStr(g, ".") > 0 Then
                If DocO(g, 0, gt, le) = 1 Then
                    coCham = True
                ElseIf ToanSo(Replace(Replace(g, ".", ""), ",", "")) Then
                    d = d + 1
                End If
            ElseIf InStr(g, ",") > 0 And ToanSo(Replace(g, ",", "")) Then
                If DocO(g, 1, gt, le) = 1 And Len(g) - InStr(g, ",") = 3 Then d = d + 1
            End If
        Next
    Next
    If coCham And d = 0 Then
        For c = 1 To sc - 1
            dau = " " & GonO(o(0, c))
            If Not CoChu(dau, Array(" năm", " mã", "số hiệu", "tài khoản", "điện thoại", "cccd", "cmnd", "định danh", " sđt", "số quyết định", "số văn bản", "số tờ", "số thửa", "số nhà", "serial", "số phiếu", "số hóa đơn")) Then
                chamCot = False
                For r = 1 To sh - 1
                    If InStr(o(r, c), ".") > 0 Then chamCot = True
                Next
                For r = 1 To sh - 1
                    g = GonO(o(r, c))
                    If ToanSo(g) And Len(g) > 3 And Len(g) < 13 And Left(g, 1) <> "0" Then
                        If chamCot Or Len(g) > 4 Or Left(g, 2) <> "19" And Left(g, 2) <> "20" Then kq = kq & r & vbTab & c & vbTab & "o_so" & vbLf
                    End If
                Next
            End If
        Next
    End If
    g = GonO(o(0, 0))
    If g = "stt" Or g = "tt" Or g = "số tt" Or g = "số thứ tự" Then
        d = 0                                    ' a: số ô ghi 1, b: ghi 1., d: ghi 01
        For r = 1 To sh - 1
            g = GonO(o(r, 0))
            s = g
            If Right(s, 1) = "." Then s = Left(s, Len(s) - 1)
            If ToanSo(s) Then
                n = n + 1
                If Len(s) > 3 Then Exit Function
                If CLng(s) <> n Then n = -999
                If g = CStr(CLng(s)) Then a = a + 1
                If g = CStr(CLng(s)) & "." Then b = b + 1
                If g = Right("0" & CLng(s), 2) Or (CLng(s) > 99 And g = s) Then d = d + 1
            End If
        Next
        If n > 1 And a < n And b < n And d < n Then
            For r = 1 To sh - 1
                g = GonO(o(r, 0))
                s = Replace(g, ".", "")
                If ToanSo(s) Then
                    If g <> CStr(CLng(s)) Then kq = kq & r & vbTab & "0" & vbTab & "o_stt" & vbLf
                End If
            Next
        End If
    End If
    SoatO = kq
End Function

' "nội dung", "giải": mở đầu bằng chữ thường. Đơn vị đo như kg, m2, kWh thì không tính.
Private Function ThuongDau(ByVal s As String) As Boolean
    Dim t As String, i As Long
    ThuongDau = False
    s = Trim(s)
    If Len(s) < 3 Then Exit Function
    t = Split(s, " ")(0)
    If LCase(Left(t, 1)) <> Left(t, 1) Or UCase(Left(t, 1)) = Left(t, 1) Then Exit Function
    If LCase(t) <> t Then Exit Function
    For i = 1 To Len(t)
        If InStr("0123456789/.²³", Mid(t, i, 1)) > 0 Then Exit Function
    Next
    ThuongDau = Len(t) > 2 Or Len(s) > Len(t)
End Function

' vị trí thật của từng ô trong bảng có ô gộp, đọc từ XML: "hàng,cột,số cột chiếm;" cho mỗi ô, đúng thứ tự Word liệt kê ô
Public Function LuoiXml(ByVal x As String) As String
    Dim h As Variant, o As Variant, i As Long, j As Long, k As Long, c As Long, rong As Long, kq As String, dau As String
    i = InStr(x, "<w:tbl>")
    j = InStr(x, "</w:tbl>")
    If i = 0 Or j = 0 Then Exit Function
    x = Mid(x, i + 7, j - i - 7)
    If InStr(x, "<w:tbl>") > 0 Then Exit Function       ' bảng lồng nhau
    h = Split(Replace(x, "<w:tr>", "<w:tr "), "<w:tr ")
    For i = 1 To UBound(h)
        o = Split(h(i), "<w:tc>")
        c = ThuocTinh(o(0), "<w:gridBefore w:val=""", 0)
        For j = 1 To UBound(o)
            k = InStr(o(j), "</w:tcPr>")
            dau = Left(o(j), k)
            rong = ThuocTinh(dau, "<w:gridSpan w:val=""", 1)
            If InStr(dau, "<w:vMerge/>") = 0 And InStr(dau, "<w:vMerge w:val=""continue""") = 0 Then kq = kq & (i - 1) & "," & c & "," & rong & ";"
            c = c + rong
        Next
    Next
    LuoiXml = kq
End Function

Private Function ThuocTinh(ByVal s As String, ByVal ten As String, ByVal khong As Long) As Long
    Dim i As Long
    ThuocTinh = khong
    i = InStr(s, ten)
    If i > 0 Then ThuocTinh = CLng(Mid(s, i + Len(ten), InStr(i + Len(ten), s, """") - i - Len(ten)))
End Function

' ---------- Phần dùng Word ----------

Public Sub KiemBangSo(kq As Collection, doc As Document)
    Dim t As Table, s As String, o() As Variant, m() As String, x As Variant, y() As String, g() As String, i As Long, k As Long, r As Long, c As Long, sh As Long, sc As Long, n As Long, dem As Object, gt As Range, coTong As Boolean, soLieu As Boolean
    For Each t In doc.Tables
        s = LCase$(t.Range.Text)
        n = t.Range.Cells.Count
        coTong = (InStr(1, s, "tổng", vbBinaryCompare) > 0 Or InStr(1, s, "cộng", vbBinaryCompare) > 0 Or InStr(1, s, "thành tiền", vbBinaryCompare) > 0)
        soLieu = LaBangSoLieu(t)
        If (coTong Or soLieu) And n > 5 Then
            Set dem = CreateObject("Scripting.Dictionary")      ' "hàng,cột" -> thứ tự ô trong t.Range.Cells
            sh = 0: sc = 0
            If t.Tables.Count > 0 Or t.Range.Revisions.Count > 0 Then      ' chữ đã xóa còn nằm lẫn trong ô
            ElseIf t.Uniform And n = t.Rows.Count * t.Columns.Count Then
                sh = t.Rows.Count: sc = t.Columns.Count
                m = Split(t.Range.Text, vbCr & Chr$(7))
                ReDim o(sh, sc)
                If UBound(m) + 1 >= sh * (sc + 1) Then
                    For i = 0 To n - 1
                        r = i \ sc: c = i Mod sc
                        o(r, c) = m(r * (sc + 1) + c)
                        dem.Add r & "," & c, i + 1
                    Next
                Else
                    sh = 0
                End If
            ElseIf n < 1500 And coTong Then
                soLieu = False                 ' bảng có ô gộp thì chỉ soát số
                g = Split(LuoiXml(t.Range.WordOpenXML), ";")
                If UBound(g) = n Then
                    For i = 0 To n - 1
                        y = Split(g(i), ",")
                        If CLng(y(0)) + 1 > sh Then sh = CLng(y(0)) + 1
                        If CLng(y(1)) + CLng(y(2)) > sc Then sc = CLng(y(1)) + CLng(y(2))
                    Next
                    ReDim o(sh, sc)
                    For i = 0 To n - 1
                        y = Split(g(i), ",")
                        r = CLng(y(0)): c = CLng(y(1))
                        s = t.Range.Cells(i + 1).Range.Text
                        o(r, c) = Left$(s, Len(s) - 2)
                        For k = 1 To CLng(y(2)) - 1
                            o(r, c + k) = ChrW(1) & o(r, c)
                        Next
                        dem.Add r & "," & c, i + 1
                    Next
                    For r = 1 To sh - 1                 ' ô đầu gộp dọc thì các hàng dưới cùng một mục
                        If Not dem.Exists(r & ",0") And o(r, 0) = "" Then o(r, 0) = ChrW(1) & Replace(o(r - 1, 0), ChrW(1), "")
                    Next
                End If
            End If
            If sh > 0 And soLieu Then
                For Each x In Split(SoatO(o, sh, sc), vbLf)
                    If x <> "" Then
                        y = Split(x, vbTab)
                        Set gt = t.Cell(CLng(y(0)) + 1, CLng(y(1)) + 1).Range
                        gt.MoveEnd wdCharacter, -1
                        s = IIf(y(2) = "o_hoa", "Bảng: ô chưa viết hoa chữ đầu", IIf(y(2) = "o_so", "Bảng: số thiếu dấu chấm phân cách nghìn", "Bảng: số thứ tự lẫn kiểu"))
                        ThemLoi kq, "xem", y(2), s, Trim$(gt.Text), ChuDung("ND30", y(2), gt.Text), 0, "than", gt
                    End If
                Next
            End If
            If sh > 0 And coTong Then
                For Each x In Split(SoatBangSo(o, sh, sc), vbLf)
                    If x <> "" Then
                        y = Split(x, vbTab)
                        Set gt = t.Range.Cells(dem.Item(y(0) & "," & y(1))).Range
                        gt.MoveEnd wdCharacter, -1
                        ThemLoi kq, "xem", y(2), y(3) & ": " & Trim$(gt.Text), Trim$(gt.Text), y(4), 0, "than", gt
                    End If
                Next
            End If
        End If
    Next
End Sub
