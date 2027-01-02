Option Explicit
' Sửa các mục "Xem lại" chỉ có một đáp án đúng. Có đổi chữ nên chỉ chạy khi người dùng bấm, nút Chuẩn hóa không gọi tới.

Public Function CoTheSua(ByVal he As String, l As clsLoi) As Boolean
    If l.Loai = "sai" Then
        CoTheSua = True
    ElseIf l.Ma = "ke" Or l.Ma = "so_trang" Or l.Ma = "bang" Or l.Ma = "phong_cu" Or l.Ma = "tu_dong" Or l.Ma = "ngat_dong" Or l.Ma = "trang_trang" _
        Or l.Ma = "diem" Or l.Ma = "so_muc" Or l.Ma = "so_dieu" Or l.Ma = "nhu_tren" Or l.Ma = "to_sang" Then
        CoTheSua = (l.GiaTri > 0)
    Else
        CoTheSua = (ChuDung(he, l.Ma, Loi1(l.Vung(1))) <> "")
    End If
End Function

' Chữ của đoạn, không kể dấu hết đoạn hay hết ô
Public Function Loi1(r As Range) As String
    Loi1 = Replace(Replace(r.Text, vbCr, ""), Chr$(7), "")
End Function

' "KT.GIÁM ĐỐC": dấu chấm dính liền chức vụ
Public Function KyDinh(ByVal s As String) As Boolean
    KyDinh = UCase$(s) Like "T[LM].[! ]*" Or UCase$(s) Like "KT.[! ]*" Or UCase$(s) Like "TUQ.[! ]*"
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
        Case "so_cach": kq = GonSo(s)
        Case "so_0"
            kq = GonSo(s)
            For i = 1 To Len(kq)
                If Mid$(kq, i, 1) Like "#" Then
                    kq = Left$(kq, i - 1) & "0" & Mid$(kq, i)
                    Exit For
                End If
            Next
        Case "so_cv": kq = Replace(GonSo(s), "/CV-", "/", 1, 1, vbBinaryCompare)
        Case "ngay": kq = Them0(Them0(s, "ngày ", 9), "tháng ", 2)
        Case "thang_0": kq = Replace(s, "tháng 0", "tháng ", 1, 1, vbBinaryCompare)
        Case "phay"
            i = InStr(1, s, "ngày ", vbBinaryCompare)
            If i > 1 Then
                k = BoDuoi(Left$(s, i - 1), " ,.;")
                If k <> "" Then kq = k & ", " & Mid$(s, i)
            End If
        Case "dia_danh": kq = DiaDanhHoa(s)
        Case "kinh_gui": kq = KinhGuiDung(s)
        Case "ky_cham"
            i = InStr(Len(s) - Len(LTrim$(s)) + 1, s, " ")
            If KyDinh(s) Then
                kq = Replace(s, ".", ". ", 1, 1, vbBinaryCompare)
            ElseIf i > 1 Then
                kq = Left$(s, i - 1) & "." & Mid$(s, i)
            End If
        Case "nhan_phay": kq = BoDuoi(s, " ,.") & ";"
        Case "diem_a": kq = Replace(s, "A.", "a)", 1, 1, vbBinaryCompare)
        Case "cach_muc"
            i = InStr(1, s, ".", vbBinaryCompare)
            If i > 1 And Mid$(s, i + 1, 1) <> " " Then kq = Left$(s, i) & " " & Mid$(s, i + 1)
        Case "vv": kq = "V/v" & Mid$(s, 4)
        Case "can_cu": kq = BoDuoi(s, " ,:.") & ";"
        Case "can_cu_luat"
            For i = 1 To 9
                k = Split("luật|bộ luật|nghị định|nghị quyết|thông tư|quyết định|pháp lệnh|hiến pháp|chỉ thị", "|")(i - 1)
                If Left$(s, 8 + Len(k)) = "Căn cứ " & k & " " And Mid$(s, 8, 9) <> "luật định" Then kq = "Căn cứ " & UCase$(Left$(k, 1)) & Mid$(s, 9)
            Next
        Case "can_cu_cuoi": kq = BoDuoi(s, " ;") & "."
        Case "ten_hoa"
            m = Split(s, " ")
            For i = 0 To UBound(m)
                If Right$(m(i), 1) <> "." Then m(i) = UCase$(Left$(m(i), 1)) & LCase$(Mid$(m(i), 2))      ' giữ ThS., TS.
            Next
            kq = Join(m, " ")
        Case "luu"
            i = InStr(1, k, "luu", vbBinaryCompare)
            If i > 0 And Len(k) = Len(Trim$(s)) Then kq = "- Lưu: " & LTrim$(Mid$(Trim$(s), i + 3))
        Case "luu_vt"
            If LCase$(s) Like "*lưu: vt[,.; ]*" Or LCase$(s) Like "*lưu: vt" Then
                i = InStr(1, LCase$(s), ": vt", vbBinaryCompare)
                kq = Left$(s, i + 1) & "VT" & Mid$(s, i + 4)
            End If
        Case "trich_hoa": kq = HaTrich(s, thanBai)
            If kq = "" Then kq = s
        Case "gach_dau": kq = "- " & LTrim$(Replace(Mid$(LTrim$(s), 2), vbTab, " "))
        Case "bang_ten"
            i = InStr(1, s, ":", vbBinaryCompare)
            If i = 0 Then i = InStr(1, s, ".", vbBinaryCompare)
            If i > 0 Then kq = "Bảng " & Trim$(Mid$(s, 6, i - 6)) & Mid$(s, i, 1) & " " & UCase$(Left$(LTrim$(Mid$(s, i + 1)), 1)) & Mid$(LTrim$(Mid$(s, i + 1)), 2)
        Case "o_hoa"
            i = Len(s) - Len(LTrim$(s)) + 1
            kq = Left$(s, i - 1) & UCase$(Mid$(s, i, 1)) & Mid$(s, i + 1)
            If k = "stt" Or k = "tt" Then kq = UCase$(s)
        Case "o_stt": kq = CStr(CLng(Replace(k, ".", "")))
        Case "o_so"
            kq = Trim$(s)
            For i = Len(kq) - 3 To 1 Step -3
                kq = Left$(kq, i) & "." & Mid$(kq, i + 1)
            Next
        Case "hoc_vi": kq = BoHocVi(s)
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
        Case "chua_hoa"
            If InStr(1, s, "[", vbBinaryCompare) = 0 Then kq = Replace(UCase$(s), " :", ":")       ' ô chờ điền thì để nguyên
        Case "so_hoa": kq = KyHieuHoa(s)
        Case "nhan_de": If k = "noi nhan" Or k = "noi nhan:" Or k = "noi nhan :" Then kq = "Nơi nhận:"
        Case "nhan_gach"
            If k Like "nhu *" Then kq = "- " & LTrim$(s)
            If k Like "[+*] ?*" Or Left$(k, 2) = ChrW(8211) & " " Then kq = "- " & LTrim$(Mid$(LTrim$(s), 3))
        Case "can_cu_gach": If k Like "[-+] *" Then kq = LTrim$(Mid$(LTrim$(s), 2))
        Case "trich_yeu"
            kq = Trim$(s)
            If k Like "v/v ?*" Then kq = "Về việc " & LTrim$(Mid$(kq, 5))
            If Right$(kq, 1) = "." And Right$(kq, 2) <> ".." Then kq = BoDuoi(kq, " .")
        Case "dieu_cham"
            If k Like "dieu #*" And Left$(s, 1) <> " " Then
                i = 6
                Do While Mid$(s, i, 1) Like "#"
                    i = i + 1
                Loop
                k = LTrim$(Mid$(s, i))
                If Left$(k, 1) = ":" Or (Left$(k, 1) = "." And Mid$(s, i, 1) = " ") Then kq = Left$(s, i - 1) & ". " & LTrim$(Mid$(k, 2))
            End If
        Case "dau_muc"
            k = DauMuc(s)
            If k <> "" Then
                If Mid$(s, Len(k) + 1, 1) <> "." Then kq = k & ". " & LTrim$(Mid$(s, Len(k) + 2))
            End If
        Case "dau_diem"
            If Len(s) > 6 And InStr(1, "abcdđeghik", Left$(s, 1), vbBinaryCompare) > 0 And Mid$(s, 2, 2) Like "[./:] " Then kq = Left$(s, 1) & ")" & Mid$(s, 3)
        Case "dau_khoan"
            If k Like "#) ?*" Then kq = Replace(s, ")", ".", 1, 1, vbBinaryCompare)
            If k Like "[a-z], ?*" Then kq = Replace(s, ",", ")", 1, 1, vbBinaryCompare)
    End Select
    If kq <> s Then ChuDung = kq
End Function

' "Số:  7 / CV-STD" thành "Số: 7/CV-STD". Chưa có số thì khoảng trống là chỗ chờ điền, để nguyên.
Public Function GonSo(ByVal s As String) As String
    Dim t As String, x As Variant
    GonSo = s
    t = Trim$(Replace(s, ChrW(160), " "))
    Do While InStr(1, t, "  ", vbBinaryCompare) > 0
        t = Replace(t, "  ", " ")
    Loop
    For Each x In Array("/", "-")
        t = Replace(Replace(t, " " & x, x), x & " ", x)
    Next
    t = Replace(t, " :", ":")
    If KhongDau(t) Like "so[: ]*#*/*" And Not t Like "*..*" Then GonSo = t
End Function

' "05/qđ-svt" thành "05/QĐ-SVT". Cụm nào đã có chữ hoa thì giữ, vì có thể là TTr, TTg, NĐ-CP viết đúng.
Public Function KyHieuHoa(ByVal s As String) As String
    Dim i As Long, c As String, w As String, kq As String
    KyHieuHoa = s
    i = InStr(1, s, "/", vbBinaryCompare)
    If i = 0 Or InStr(1, s, "[", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, Left$(s, i), "-", vbBinaryCompare) > 0 Then i = InStr(1, s, "-", vbBinaryCompare)       ' văn bản Đảng: 12-NQ/TU
    kq = Left$(s, i)
    For i = i + 1 To Len(s) + 1
        c = Mid$(s, i, 1)
        If c <> "" And InStr(1, "/- .", c, vbBinaryCompare) = 0 Then
            w = w & c
        Else
            If w = LCase$(w) Then
                Select Case w
                    Case "ttr": w = "TTr"
                    Case "ttg": w = "TTg"
                    Case "ctr": w = "CTr"
                    Case Else: w = UCase$(w)
                End Select
            End If
            kq = kq & w & c
            w = ""
        End If
    Next
    KyHieuHoa = kq
End Function

' "hà nội, ngày..." thành "Hà Nội, ngày..."
Public Function DiaDanhHoa(ByVal s As String) As String
    Dim i As Long, j As Long, m() As String, c As String, truoc As String
    DiaDanhHoa = s
    i = InStr(1, LCase$(s), "ngày ", vbBinaryCompare)
    If i < 2 Or InStr(1, s, "[", vbBinaryCompare) > 0 Then Exit Function
    m = Split(Left$(s, i - 1), " ")
    For j = 0 To UBound(m)
        c = LCase$(m(j))
        If c <> "" And Not (truoc = "thành" And c = "phố") And Not (truoc = "thị" And (c = "xã" Or c = "trấn")) Then
            m(j) = UCase$(Left$(m(j), 1)) & Mid$(m(j), 2)
        End If
        If c <> "" Then truoc = c
    Next
    DiaDanhHoa = Join(m, " ") & Mid$(s, i)
End Function

' "KÍNH GỬI:  Các phòng" thành "Kính gửi: Các phòng"
Public Function KinhGuiDung(ByVal s As String) As String
    Dim i As Long, k As String, sau As String
    KinhGuiDung = s
    i = InStr(1, s, ":", vbBinaryCompare)
    If i = 0 Then Exit Function
    k = LCase$(Trim$(Left$(s, i - 1)))
    If k <> "kính gửi" And k <> "kính trình" Then Exit Function
    sau = Mid$(s, i + 1)
    If Trim$(sau) <> "" And Left$(sau, 1) <> vbTab And Left$(sau, 1) <> Chr$(11) Then sau = " " & LTrim$(sau)
    KinhGuiDung = IIf(k = "kính gửi", "Kính gửi:", "Kính trình:") & sau
End Function

' "PGS.TS NGUYỄN VĂN A", "Tiến sĩ Nguyễn Văn A" thành họ tên. Còn lại dưới hai tiếng thì thôi, vì có thể là tên thật.
Public Function BoHocVi(ByVal s As String) As String
    Dim x As Variant, k As String, con As String, bo As Boolean
    s = Trim$(s)
    Do
        bo = False
        k = KhongDau(s) & " "
        If Len(k) <> Len(s) + 1 Then Exit Do          ' có dấu rời thì vị trí không khớp
        For Each x In Split("pho giao su|giao su|tien si|thac si|bac si|duoc si|luat su|kien truc su|ky su|cu nhan|nha giao nhan dan|nha giao uu tu|" & _
                "thay thuoc nhan dan|thay thuoc uu tu|p.gs|pgs|g.s|gs|tskh|t.s|ts|th.s|ths|bsckii|bscki|bs|ckii|cki|cn|kts|ks|ds|ls|ngnd|ngut|ttnd|ttut", "|")
            If Left$(k, Len(x)) = x And InStr(1, " .,-", Mid$(k, Len(x) + 1, 1), vbBinaryCompare) > 0 Then
                con = Mid$(s, Len(x) + 1)
                Do While con <> "" And InStr(1, " .,-", Left$(con, 1), vbBinaryCompare) > 0
                    con = Mid$(con, 2)
                Loop
                If InStr(1, con, " ", vbBinaryCompare) > 0 Then
                    s = con
                    bo = True
                End If
                Exit For
            End If
        Next
    Loop While bo
    BoHocVi = s
End Function

' Đánh lại a), b), c) hoặc 1., 2., 3. hoặc Điều 1, Điều 2 cho liền nhau. sua = False thì chỉ tính, trả về "d) thành c)...".
' Kết quả bắt đầu bằng "!" nếu văn bản có chỗ viện dẫn tới số sắp đổi, khi đó không sửa.
Public Function DanhLai(doc As Document, ByVal ma As String, ByVal sua As Boolean, dai As Long, m As Double) As String
    Dim p As Paragraph, s As String, t As String, loai As String, bang As String, cu As Long, moi As Long, c As Long, i As Long, cap As Long
    Dim cuT(1) As Long, moiT(1) As Long, cho As New Collection, nhan As New Collection, x As Variant, chu As String, r As Range, chuTruoc As Variant, chuSau As Variant, duoi As String
    bang = "abcdđeghiklmnopqrstuvxy"
    For Each p In doc.Paragraphs
        loai = Mid$(CStr(p.Style), 6)
        If InStr(1, ",NoiDung,Dieu,KhoanTieuDe,Chuong,MucLaMa,", "," & loai & ",", vbBinaryCompare) > 0 Then
            t = p.Range.Text
            s = LTrim$(Replace(t, ChrW(160), " "))
            c = Len(t) - Len(s)
            i = 1
            Do While Mid$(s, i, 1) Like "#"
                i = i + 1
            Loop
            cap = IIf(loai = "KhoanTieuDe", 1, 0)
            If ma = "so_dieu" Then
                If KhongDau(Left$(s, 9)) Like "dieu #*" Then
                    cu = Val(Mid$(s, 6))
                    moi = cu
                    If cuT(0) > 0 And cu > cuT(0) Then moi = moiT(0) + 1
                    If moi <> cu Then
                        cho.Add doc.Range(p.Range.Start + c + 5, p.Range.Start + c + 5 + Len(CStr(cu)))
                        nhan.Add Array(CStr(cu), CStr(moi))
                    End If
                    cuT(0) = cu: moiT(0) = moi
                End If
            ElseIf loai = "Dieu" Or loai = "Chuong" Or loai = "MucLaMa" Or KhongDau(Left$(s, 7)) Like "dieu #*" Then
                Erase cuT: Erase moiT
            ElseIf i > 1 And i < 4 And Mid$(s, i, 2) Like ".[!0-9]" Then
                If ma = "diem" Then
                    cuT(0) = 0
                Else
                    cu = CLng(Left$(s, i - 1))
                    moi = cu
                    If cuT(cap) > 0 And cu > cuT(cap) And cu < cuT(cap) + 5 Then moi = moiT(cap) + 1
                    If moi <> cu Then
                        cho.Add doc.Range(p.Range.Start + c, p.Range.Start + c + i - 1)
                        nhan.Add Array(CStr(cu), CStr(moi))
                    End If
                    cuT(cap) = cu: moiT(cap) = moi
                    If cap = 1 Then cuT(0) = 0
                End If
            ElseIf ma = "diem" And LCase$(s) Like "?) *" Then
                cu = InStr(1, bang, LCase$(Left$(s, 1)), vbBinaryCompare)
                If cu > 0 Then
                    moi = cu
                    If cuT(0) > 0 And cu > cuT(0) Then moi = moiT(0) + 1
                    If moi <> cu Then
                        chu = Mid$(bang, moi, 1)
                        cho.Add doc.Range(p.Range.Start + c, p.Range.Start + c + 1)
                        nhan.Add Array(Left$(s, 1), IIf(Left$(s, 1) = LCase$(Left$(s, 1)), chu, UCase$(chu)))
                    End If
                    cuT(0) = cu: moiT(0) = moi
                End If
            End If
        End If
    Next
    t = LCase$(Replace(doc.Content.Text, ChrW(160), " "))
    duoi = IIf(ma = "diem", ")", IIf(ma = "so_muc", ".", ""))
    For Each x In nhan
        DanhLai = DanhLai & IIf(DanhLai = "", "", ", ") & x(0) & duoi & " thành " & x(1) & duoi
        For Each chuTruoc In Split(IIf(ma = "diem", "điểm ", IIf(ma = "so_muc", "khoản |mục ", " điều ")), "|")
            For Each chuSau In Array(" ", ")", ",", ".", ";", vbCr)
                If InStr(1, t, chuTruoc & LCase$(x(0)) & chuSau, vbBinaryCompare) > 0 Then
                    DanhLai = "!" & DanhLai
                    Exit Function
                End If
            Next
        Next
    Next
    If Not sua Then Exit Function
    For i = cho.Count To 1 Step -1
        Set r = cho(i)
        If r.Text <> nhan(i)(0) Then Err.Raise 1000, , "Số thứ tự có trường hoặc ký tự ẩn, bạn tự sửa giúp."
        r.Text = nhan(i)(1)
        dai = dai + Len(nhan(i)(1)) - Len(nhan(i)(0))
        m = m + TongMa(nhan(i)(1)) - TongMa(nhan(i)(0))
        daDoi = True
    Next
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
    Dim l As clsLoi, i As Long, dai As Long, moi As String, cu As String, ke As Boolean, loi As String, ma As Double, boQua As Long, boCuc As New Collection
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
                If l.Ma = "nhu_tren" And l.GiaTri > 0 Then moi = "- Như Điều " & l.GiaTri & ";"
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
        If l.Ma = "ngat_dong" And l.GiaTri > 0 And Not doc.TrackRevisions Then
            For i = l.Vung.Count To 1 Step -1
                If l.Vung(i).Start > 0 Then
                    If doc.Range(l.Vung(i).Start - 1, l.Vung(i).Start).Text = vbCr Then
                        doc.Range(l.Vung(i).Start - 1, l.Vung(i).Start).Text = " "
                        ma = ma + 32 - 13
                        daDoi = True
                    End If
                End If
            Next
        End If
    Next
    For Each l In ds
        If (l.Ma = "diem" Or l.Ma = "so_muc" Or l.Ma = "so_dieu") And l.GiaTri > 0 And Not doc.TrackRevisions Then cu = DanhLai(doc, l.Ma, True, dai, ma)
        If l.Ma = "to_sang" Then
            For i = 1 To l.Vung.Count
                l.Vung(i).HighlightColorIndex = 0
                daDoi = True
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
    For Each l In ds
        If l.Ma = "trang_trang" And Not doc.TrackRevisions Then
            cu = TatCaChu(doc)
            moi = doc.Content.Text
            XoaTrangTrang doc
            If Rut("trang_trang", doc.Content.Text) <> Rut("trang_trang", moi) Then Err.Raise 1000, , "Chữ bị đổi ngoài ý muốn."
            moi = TatCaChu(doc)
            dai = dai + Len(moi) - Len(cu)
            ma = ma + TongMa(moi) - TongMa(cu)
        End If
    Next
    If ke Then DuyetKe doc, he, Nothing, ds.Count > 1      ' vẽ thêm đường kẻ đẩy dòng dưới xuống, phải căn lại hai cột
    If ds.Count > 1 Then                                    ' chữ thêm bớt có thể vừa đẩy khối ký sang trang khác
        DuyetKe doc, he, boCuc, True
        If CoMuc(boCuc, "bo_cuc|Khối ký: tách khỏi lời văn") Then GiuChuKy doc
    End If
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
    ElseIf a + b = Len(moi) And moi <> "" Then       ' xóa trơn trong ô điền thì Word tự chèn chữ nhắc, nên thay kèm chữ đứng cạnh
        If b > 0 Then b = b - 1 Else a = a - 1
    End If
    Set t = doc.Range(r.Characters(a + 1).Start, r.Characters(Len(cu) - b).End)
    If t.Text <> Mid$(cu, a + 1, Len(cu) - a - b) Then Err.Raise 1000, , "Đoạn này có trường hoặc ký tự ẩn, bạn tự sửa giúp."
    t.Text = Mid$(moi, a + 1, Len(moi) - a - b)
    daDoi = True
End Sub
