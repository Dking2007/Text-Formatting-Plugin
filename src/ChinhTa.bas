Option Explicit
' Soát chính tả theo luật ghép âm tiết, chạy offline. Bảng vần và cụm hay nhầm sinh từ src/chinh_ta.py.
' Chỉ sửa khi người dùng bấm. Chữ không có gợi ý chắc thì không bao giờ tự sửa.
Private bang As Collection       ' phụ âm đầu -> " vần vần vần "
Private daXet As Collection      ' tiếng đã xét: True là đúng
Private nham As String
Private lap As String
Private rieng As String
Private sauDung As String
Private tenHoa() As String, tenThuong() As String, loaiSo() As String      ' tên phải viết hoa, và bản chữ thường của nó
Private bo(5) As String          ' nguyên âm mang từng thanh
Private nguyenAm As String

Private Sub NapBang()
    Dim x As Variant
    If Not bang Is Nothing Then Exit Sub
    Set bang = New Collection
    Set daXet = New Collection
    For Each x In Split("0 b c ch d dd g gh gi h k kh l m n ng ngh nh p ph qu r s t th tr v x", " ")
        bang.Add " " & VanCho(CStr(x)) & " ", CStr(x)
    Next
    tenHoa = Split(TenVietHoa(), "|")
    tenThuong = Split(LCase$(TenVietHoa()), "|")
    loaiSo = Split(LoaiCoSo(), "|")
    nham = CumNham()
    lap = TuLap()
    rieng = TenRieng()
    sauDung = TiengSau()
    ' Thứ tự trong 6 chuỗi này phải khớp nhau
    nguyenAm = "aăâeêioôơuưy"
    bo(1) = "àằầèềìòồờùừỳ"
    bo(2) = "áắấéếíóốớúứý"
    bo(3) = "ảẳẩẻểỉỏổởủửỷ"
    bo(4) = "ãẵẫẽễĩõỗỡũữỹ"
    bo(5) = "ạặậẹệịọộợụựỵ"
End Sub

' Khóa của Collection không phân biệt hoa thường và có thể gộp chữ có dấu, nên dùng mã số
Private Function Khoa(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        Khoa = Khoa & Hex$(AscW(Mid$(s, i, 1)) And &HFFFF&) & "."
    Next
End Function

Private Function LaChu(ByVal c As String) As Boolean
    Dim m As Long
    m = AscW(c) And &HFFFF&
    LaChu = (LCase$(c) <> UCase$(c)) Or (m >= &H300 And m <= &H36F)
End Function

' "đựơc" -> trả "đươc", thanh = 5, viTri = 2 (chữ mang thanh, đếm từ 1). thanh = -1 nếu có hai thanh.
Private Function TachDau(ByVal tu As String, thanh As Long, viTri As Long) As String
    Dim i As Long, j As Long, t As Long, m As Long, c As String, kq As String, thay As String
    thanh = 0: viTri = 0
    tu = LCase$(tu)
    For i = 1 To Len(tu)
        c = Mid$(tu, i, 1)
        t = 0
        thay = ""
        m = AscW(c) And &HFFFF&
        Select Case m
            Case &H300: t = 1
            Case &H301: t = 2
            Case &H309: t = 3
            Case &H303: t = 4
            Case &H323: t = 5
            Case &H302, &H306, &H31B
                thay = GhepMu(Right$(kq, 1), m)
                If thay <> "" Then kq = Left$(kq, Len(kq) - 1) & thay
            Case Else
                For j = 1 To 5
                    If InStr(1, bo(j), c, vbBinaryCompare) > 0 Then
                        t = j
                        kq = kq & Mid$(nguyenAm, InStr(1, bo(j), c, vbBinaryCompare), 1)
                    End If
                Next
                If t = 0 Then kq = kq & c
        End Select
        If t > 0 Then
            If thanh > 0 Then
                thanh = -1
                Exit Function
            End If
            thanh = t
            viTri = Len(kq)
        End If
    Next
    TachDau = kq
End Function

' Dấu mũ, dấu trăng, dấu móc gõ rời (Unicode tổ hợp)
Private Function GhepMu(ByVal c As String, ByVal m As Long) As String
    Select Case Hex$(m) & c
        Case "302a": GhepMu = "â"
        Case "302e": GhepMu = "ê"
        Case "302o": GhepMu = "ô"
        Case "306a": GhepMu = "ă"
        Case "31Bo": GhepMu = "ơ"
        Case "31Bu": GhepMu = "ư"
    End Select
End Function

Private Function PhuAm(ByVal goc As String) As String
    Dim n As Long, d As String
    For n = 3 To 1 Step -1
        d = Left$(goc, n)
        If Len(d) = n And InStr(1, " b c ch d đ g gh gi h k kh l m n ng ngh nh p ph qu r s t th tr v x ", " " & d & " ", vbBinaryCompare) > 0 Then
            PhuAm = d
            Exit Function
        End If
    Next
End Function

Private Function GhepDuoc(ByVal dau As String, ByVal van As String) As Boolean
    Dim k As String
    k = dau
    If dau = "" Then k = "0"
    If dau = "đ" Then k = "dd"
    If van = "" Then
        GhepDuoc = (dau = "gi")
    Else
        GhepDuoc = InStr(1, bang.Item(k), " " & van & " ", vbBinaryCompare) > 0
    End If
End Function

' Vị trí nên đặt thanh, đếm từ 1. haiCach: oa, oe, uy đặt ở chữ nào cũng được.
Private Function ChoDat(ByVal dau As String, ByVal van As String, haiCach As Boolean) As Long
    Dim i As Long, n As Long
    haiCach = False
    If dau = "gi" And (van = "" Or van = "n") Then
        ChoDat = 2
        Exit Function
    End If
    For i = Len(van) To 1 Step -1
        If InStr(1, "ăâêôơư", Mid$(van, i, 1), vbBinaryCompare) > 0 Then
            ChoDat = Len(dau) + i
            Exit Function
        End If
    Next
    Do While n < Len(van)
        If InStr(1, "aeiouy", Mid$(van, n + 1, 1), vbBinaryCompare) = 0 Then Exit Do
        n = n + 1
    Loop
    If n = 1 Or (n = 2 And Len(van) = 2) Then
        ChoDat = Len(dau) + 1
        haiCach = (van = "oa" Or van = "oe" Or van = "uy")
    Else
        ChoDat = Len(dau) + 2
    End If
End Function

Private Function HopLe(ByVal tu As String) As Boolean
    Dim goc As String, thanh As Long, viTri As Long, dau As String, van As String, hai As Boolean, i As Long
    NapBang
    goc = TachDau(tu, thanh, viTri)
    If thanh < 0 Then Exit Function
    dau = PhuAm(goc)
    van = Mid$(goc, Len(dau) + 1)
    If Not GhepDuoc(dau, van) Then Exit Function
    If van <> "" Then
        If InStr(1, "cpt", Right$(van, 1), vbBinaryCompare) > 0 Or Right$(van, 2) = "ch" Then
            If thanh <> 2 And thanh <> 5 Then Exit Function
        End If
    End If
    If thanh = 0 Then
        HopLe = True
    Else
        i = ChoDat(dau, van, hai)
        HopLe = (viTri = i) Or (hai And viTri = i + 1)
    End If
End Function

Private Function GoiY(ByVal tu As String) As String
    Dim goc As String, thanh As Long, viTri As Long, dau As String, van As String, hai As Boolean
    Dim x As Variant, m() As String, moi As String, i As Long, j As Long
    NapBang
    goc = TachDau(tu, thanh, viTri)
    If thanh < 0 Then Exit Function
    For Each x In Split("> ngh>ng ng>ngh gh>g g>gh k>c c>k dd>đ ưo>ươ uơ>ươ", " ")
        m = Split(x, ">")
        moi = ""
        If m(0) = "" Then
            moi = goc
        ElseIf m(1) = "ươ" Then
            If InStr(1, goc, m(0), vbBinaryCompare) > 0 Then moi = Replace(goc, m(0), m(1), 1, 1)
        ElseIf Left$(goc, Len(m(0))) = m(0) Then
            moi = m(1) & Mid$(goc, Len(m(0)) + 1)
        End If
        If moi <> "" Then
            dau = PhuAm(moi)
            van = Mid$(moi, Len(dau) + 1)
            If GhepDuoc(dau, van) Then
                If thanh > 0 Then
                    i = ChoDat(dau, van, hai)
                    j = InStr(1, nguyenAm, Mid$(moi, i, 1), vbBinaryCompare)
                    If j > 0 Then moi = Left$(moi, i - 1) & Mid$(bo(thanh), j, 1) & Mid$(moi, i + 1)
                End If
                If moi <> LCase$(tu) Then
                    If HopLe(moi) Then
                        GoiY = moi
                        Exit Function
                    End If
                End If
            End If
        End If
    Next
End Function

Private Function TraNham(ByVal cum As String) As String
    Dim i As Long, j As Long
    i = InStr(1, nham, "|" & LCase$(cum) & ">", vbBinaryCompare)
    If i = 0 Then Exit Function
    i = InStr(i, nham, ">", vbBinaryCompare) + 1
    j = InStr(i, nham, "|", vbBinaryCompare)
    TraNham = Mid$(nham, i, j - i)
End Function

Private Function LaAscii(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If (AscW(Mid$(s, i, 1)) And &HFFFF&) > 127 Then Exit Function
    Next
    LaAscii = True
End Function

' Trong các tiếng có ký tự ngoài ASCII: tong tiếng, dung tiếng đúng luật âm tiết. Để biết chữ có bị vỡ không.
Public Sub DemTieng(ByVal s As String, dung As Long, tong As Long)
    Dim x As Variant
    dung = 0: tong = 0
    For Each x In Array(".", ",", ";", ":", "!", "?", "(", ")", "[", "]", "/", "-", """", "'", vbTab, vbCr, Chr$(7), Chr$(11), ChrW(160), _
            ChrW(8220), ChrW(8221), ChrW(8216), ChrW(8217), ChrW(8211), ChrW(8212), ChrW(8230))
        s = Replace(s, x, " ")
    Next
    For Each x In Split(s, " ")
        If x <> "" Then
            If Not LaAscii(x) Then
                tong = tong + 1
                If DungHoa(x) Then dung = dung - (HopLe(LCase$(x)) Or (x = UCase$(x) And LaAscii(Replace(x, "Đ", ""))))
                If tong = 60 Then Exit Sub
            End If
        End If
    Next
End Sub

' Không lẫn hoa thường giữa chữ: đọc sai bảng mã hay ra kiểu NƯi, nhỈn
Private Function DungHoa(ByVal s As String) As Boolean
    DungHoa = (s = UCase$(s)) Or (Mid$(s, 2) = LCase$(Mid$(s, 2)))
End Function

' Chữ nước ngoài, viết tắt, tên riêng: luật âm tiết không kết luận được
Private Function BoQua(ByVal tu As String, ByVal dauCau As Boolean) As Boolean
    Dim a As Long, b As Long, g As String
    If Len(tu) = 1 Or LaAscii(tu) Or InStr(1, rieng, " " & LCase$(tu) & " ", vbBinaryCompare) > 0 Then
        BoQua = True
    ElseIf UCase$(tu) = tu Then
        BoQua = LaAscii(Replace(Replace(tu, "Đ", ""), "Ư", ""))
    ElseIf UCase$(Left$(tu, 1)) = Left$(tu, 1) And Not dauCau Then
        g = GoiY(tu)
        BoQua = True
        If g <> "" Then BoQua = (TachDau(g, a, b) <> TachDau(tu, a, b))
    End If
End Function

' Giữ kiểu viết hoa của chữ gốc
Private Function TheoHoa(ByVal goc As String, ByVal moi As String) As String
    If moi = "" Then
        TheoHoa = ""
    ElseIf UCase$(goc) = goc Then
        TheoHoa = UCase$(moi)
    ElseIf UCase$(Left$(goc, 1)) = Left$(goc, 1) Then
        TheoHoa = UCase$(Left$(moi, 1)) & Mid$(moi, 2)
    Else
        TheoHoa = moi
    End If
End Function

' Mỗi mục trả về: "vị trí|chỗ sai|gợi ý". Vị trí đếm từ 0. Bỏ qua chữ có trong tuDien (dạng "|a|b|").
Public Function SoatDoan(ByVal s As String, ByVal tuDien As String) As Collection
    Dim kq As New Collection, i As Long, dauCum As Long, c As String, cum As String
    Dim truoc As String, viTriTruoc As Long, dauCau As Boolean
    NapBang
    dauCau = True
    s = s & " "
    dauCum = 1
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (AscW(c) And &HFFFF&) <= 32 Or c = ChrW(160) Then
            If i > dauCum Then
                cum = Mid$(s, dauCum, i - dauCum)
                If Len(cum) > 3 And Right$(cum, 3) = "./." Then cum = Left$(cum, Len(cum) - 3)      ' dấu hết văn bản dính vào chữ cuối
                If (cum = "." Or cum = "./.") And truoc <> "" And viTriTruoc > 0 Then Ghi kq, viTriTruoc, Mid$(s, viTriTruoc, dauCum - viTriTruoc + 1), truoc & "."
                If cum Like "*[0-9@/\_]*" Then
                    truoc = ""
                    dauCau = False
                Else
                    SoatCum kq, s, cum, dauCum, tuDien, truoc, viTriTruoc, dauCau
                End If
            End If
            If c = vbCr Or c = Chr$(11) Or c = Chr$(7) Then
                truoc = ""
                dauCau = True
            End If
            dauCum = i + 1
        End If
    Next
    Set SoatDoan = kq
End Function

' Chữ thường, đúng luật âm tiết. Loại tr., tp., và chữ nước ngoài.
Private Function TiengThuong(ByVal tu As String) As Boolean
    If tu = "" Then Exit Function
    If LCase$(tu) = tu And UCase$(tu) <> tu Then TiengThuong = TiengDung(tu)
End Function

' Chữ liền nhau bắt đầu ở vị trí i
Private Function TuTai(ByVal s As String, ByVal i As Long) As String
    Dim j As Long
    j = i
    Do While j <= Len(s)
        If Not LaChu(Mid$(s, j, 1)) Then Exit Do
        j = j + 1
    Loop
    TuTai = Mid$(s, i, j - i)
End Function

Private Function LaRanh(ByVal s As String, ByVal i As Long) As Boolean
    If i < 1 Or i > Len(s) Then LaRanh = True Else LaRanh = Not LaChu(Mid$(s, i, 1))
End Function

Private Function HoaDau(ByVal s As String) As String
    HoaDau = UCase$(Left$(s, 1)) & Mid$(s, 2)
End Function

' Chỗ phải viết hoa theo Phụ lục II Nghị định 30: tên riêng, đầu câu, đầu đoạn. Bản Python là viet_hoa() trong chinh_ta.py.
' tren: đoạn đứng trên, "" thì không xét đầu đoạn.
Public Function SoatHoa(ByVal s As String, ByVal tren As String) As Collection
    Dim kq As New Collection, t As String, goc As String, dung As String, a As String, b As String, c As String
    Dim i As Long, j As Long, k As Long, n As Long, danh As Boolean
    NapBang
    t = LCase$(s)
    For k = 0 To UBound(tenHoa)
        n = Len(tenThuong(k))
        i = InStr(1, t, tenThuong(k), vbBinaryCompare)
        Do While i > 0
            If LaRanh(t, i - 1) And LaRanh(t, i + n) Then
                j = IIf(Left$(tenThuong(k), 5) = "tỉnh ", 5, 0)
                goc = Mid$(s, i + j, n - j)
                dung = Mid$(tenHoa(k), j + 1)
                Mid$(t, i, n) = String$(n, "#")
                danh = False
                If dung = "Chính phủ" And i > 4 Then danh = (Mid$(t, i - 4, 4) = "phi ")
                If goc <> dung And UCase$(goc) <> goc And Not danh Then Ghi kq, i + j, goc, dung
            End If
            i = InStr(i + n, t, tenThuong(k), vbBinaryCompare)
        Loop
    Next
    If s Like "* số #*" Then
        For k = 0 To UBound(loaiSo)
            a = loaiSo(k) & " số "
            i = InStr(1, s, a, vbBinaryCompare)
            Do While i > 0
                If LaRanh(s, i - 1) And Mid$(s, i + Len(a), 1) Like "#" Then Ghi kq, i, RTrim$(a), HoaDau(RTrim$(a))
                i = InStr(i + 1, s, a, vbBinaryCompare)
            Loop
        Next
    End If
    For i = 3 To Len(s) - 3                       ' "báo cáo. văn phòng"
        c = Mid$(s, i, 1)
        If (c = "." Or c = "?" Or c = "!") And Mid$(s, i + 1, 1) = " " Then
            j = i
            Do While j > 1
                If Not LaChu(Mid$(s, j - 1, 1)) Then Exit Do
                j = j - 1
            Loop
            a = Mid$(s, j, i - j)
            b = TuTai(s, i + 2)
            danh = False
            If j > 1 Then danh = (Mid$(s, j - 1, 1) Like "[.0-9_]")      ' v.v., 5a.
            If Len(a) > 1 And Not danh And InStr(1, " ,", Mid$(s & vbCr, i + 2 + Len(b), 1), vbBinaryCompare) > 0 Then
                If TiengThuong(a) And TiengThuong(b) Then Ghi kq, j, a & c & " " & b, a & c & " " & HoaDau(b)
            End If
        End If
    Next
    i = 1
    Do While i < Len(s) And InStr(1, " " & vbTab & ChrW(160), Mid$(s, i, 1), vbBinaryCompare) > 0
        i = i + 1
    Loop
    a = Mid$(s, i, 5)
    danh = True
    If a Like "[a-z]) *" Or a Like "đ) *" Or a Like "#[.)] *" Then
        i = i + 3
    ElseIf a Like "##[.)] *" Then
        i = i + 4
    ElseIf a Like "[-+] *" Then
        i = i + 2
    Else
        danh = False
        If tren <> "" Then danh = InStr(1, ".;:!?/", Right$(tren, 1), vbBinaryCompare) > 0
    End If
    If danh Then
        a = TuTai(s, i)
        If a <> "" And Mid$(s, i + Len(a), 1) = " " Then
            If TiengThuong(a) Then Ghi kq, i, a, HoaDau(a)
        End If
    End If
    Set SoatHoa = kq
End Function

' "giám sát nhập khẩu", "lịch sử lý luận": tiếng đứng sau cho biết cụm này đúng
Private Function CumDung(ByVal s As String, ByVal i As Long) As Boolean
    Dim j As Long
    If Mid$(s, i, 1) <> " " Then Exit Function
    Do While Mid$(s, i, 1) = " " And i < Len(s)
        i = i + 1
    Loop
    j = i
    Do While LaChu(Mid$(s & " ", j, 1))
        j = j + 1
        If j > Len(s) Then Exit Do
    Loop
    CumDung = (j > i) And InStr(1, sauDung, " " & LCase$(Mid$(s, i, j - i)) & " ", vbBinaryCompare) > 0
End Function

Private Sub Ghi(kq As Collection, ByVal viTri As Long, ByVal chu As String, ByVal goi As String)
    kq.Add CStr(viTri - 1) & "|" & chu & "|" & goi
End Sub

' ".Các": dấu chấm rồi tới tiếng viết hoa chữ đầu, khác với ".NET", ".docx"
Private Function DauCauDinh(ByVal cum As String) As Boolean
    Dim a As String, b As String
    a = Mid$(cum & "  ", 2, 1)       ' And tính cả hai vế nên hàm này được gọi cả khi cum chỉ có một chữ, mà AscW("") thì Word báo lỗi
    b = Mid$(cum & "  ", 3, 1)
    DauCauDinh = LaChu(a) And LaChu(b) And UCase$(a) = a And LCase$(b) = b
End Function

Private Sub SoatCum(kq As Collection, ByVal s As String, ByVal cum As String, ByVal dauCum As Long, ByVal tuDien As String, _
        truoc As String, viTriTruoc As Long, dauCau As Boolean)
    Dim i As Long, c As String, tu As String, t As String, g As String, cap As String, p As Long, n As Long
    c = Left$(cum, 1)
    If InStr(",;:!?", c) > 0 And truoc <> "" And viTriTruoc > 0 Then
        cap = Mid$(s, viTriTruoc, dauCum - viTriTruoc + 1)
        Ghi kq, viTriTruoc, cap, truoc & c
    ElseIf cum Like ".[!.][!.]*" And truoc <> "" And viTriTruoc > 0 And DauCauDinh(cum) Then       ' "nhà nước .Các đơn vị"
        Ghi kq, viTriTruoc, Mid$(s, viTriTruoc, dauCum - viTriTruoc + 1), truoc & ". "
    ElseIf (InStr(",;", c) > 0 Or cum = ".") And dauCum > 2 Then          ' "31/4/2026 ," và "(để báo cáo) ;"
        cap = Mid$(s, dauCum - 2, 1)
        If (cap = ")" Or cap Like "#") And Mid$(s, dauCum - 1, 1) = " " Then Ghi kq, dauCum - 2, cap & " " & c, cap & c
    End If
    For i = 1 To Len(cum) + 1
        c = Mid$(cum & " ", i, 1)
        If LaChu(c) Then
            tu = tu & c
        Else
            If tu <> "" Then
                p = dauCum + i - 1 - Len(tu)
                t = LCase$(tu)
                cap = ""
                If truoc <> "" Then cap = Mid$(s, viTriTruoc, p + Len(tu) - viTriTruoc)
                If InStr(1, tuDien, "|" & t & "|", vbBinaryCompare) > 0 Then
                    ' người dùng đã cho là đúng
                ElseIf TraNham(t) <> "" Then
                    Ghi kq, p, tu, TheoHoa(tu, TraNham(t))
                ElseIf cap <> "" And TraNham(truoc & " " & t) <> "" And Not CumDung(s, p + Len(tu)) Then
                    Ghi kq, viTriTruoc, cap, TheoHoa(cap, TraNham(truoc & " " & t))
                ElseIf cap <> "" And LCase$(truoc) = t And InStr(1, lap, " " & t & " ", vbBinaryCompare) > 0 Then
                    Ghi kq, viTriTruoc, cap, truoc
                ElseIf Not TiengDung(tu) Then
                    ' Mát-xcơ-va: tiếng nối bằng gạch ngang thường là tên nước ngoài
                    If Not BoQua(tu, dauCau) And c <> "-" And Mid$(" " & s, p, 1) <> "-" Then
                        g = TheoHoa(tu, GoiY(tu))
                        Ghi kq, p, tu, g
                    End If
                End If
                truoc = tu
                viTriTruoc = p
                tu = ""
                dauCau = False
            End If
            If i <= Len(cum) Then
                ' "Nội,ngày": thiếu dấu cách sau dấu phẩy
                If (c = "," Or c = ";") And truoc <> "" And i < Len(cum) Then
                    n = 1
                    Do While LaChu(Mid$(cum & " ", i + n, 1))
                        n = n + 1
                    Loop
                    If n > 1 And Not LaAscii(truoc & Mid$(cum, i + 1, n - 1)) Then
                        Ghi kq, viTriTruoc, truoc & c & Mid$(cum, i + 1, n - 1), truoc & c & " " & Mid$(cum, i + 1, n - 1)
                    End If
                End If
                truoc = ""
            End If
        End If
    Next
    If InStr(".:!?", Right$(cum, 1)) > 0 Then dauCau = True
End Sub

Private Function TiengDung(ByVal tu As String) As Boolean
    Dim k As String, dung As Boolean
    k = Khoa(LCase$(tu))
    If CoMuc(daXet, k) Then
        dung = daXet.Item(k)
    Else
        dung = HopLe(tu)
        daXet.Add dung, k
    End If
    TiengDung = dung
End Function

' ---------- Trên văn bản ----------
Public Function SoatVanBan(doc As Document, ByVal tuDien As String) As Collection
    Dim kq As New Collection, p As Paragraph, x As Variant, m() As String, l As clsLoi, k As String, s As String, tu As Long
    Dim cho As Collection, tren As String, hoa As Collection, trongBang As Boolean
    For Each p In doc.Paragraphs
        s = p.Range.Text
        tu = p.Range.Start
        If Len(s) > 1 Then
            Set cho = SoatDoan(s, tuDien)
            Set hoa = SoatHoa(s, tren)
            If hoa.Count > 0 Then trongBang = p.Range.Information(wdWithInTable)
            For Each x In hoa
                ' ô bảng, khối đầu, khối ký hay viết ngắn không đủ câu, nên chỉ xét tên riêng
                If Not trongBang Or InStr(1, x, " ", vbBinaryCompare) > 0 Then cho.Add x
            Next
            tren = RTrim$(Replace(Replace(s, vbCr, ""), Chr$(7), ""))
            For Each x In cho
                m = Split(x, "|")
                k = Khoa(m(1) & ">" & m(2))
                If InStr(1, tuDien, "|" & LCase$(m(1)) & "|", vbBinaryCompare) > 0 Then
                    ' cụm đã bấm Bỏ qua
                    Set l = New clsLoi
                ElseIf CoMuc(kq, k) Then
                    Set l = kq(k)
                Else
                    Set l = New clsLoi
                    l.Loai = "xem": l.Ma = "chinh_ta": l.Ten = m(1): l.Dung = m(2)
                    kq.Add l, k
                End If
                l.Vung.Add VungCua(doc, p, CLng(m(0)), m(1), tu)
            Next
        End If
    Next
    Set SoatVanBan = kq
End Function

' Như SoatVanBan nhưng cho một đoạn
Public Function SoatMotDoan(p As Paragraph, ByVal tuDien As String) As Collection
    Dim kq As New Collection, cho As Collection, x As Variant, m() As String, l As clsLoi, s As String, tu As Long, k As String, tren As String
    s = p.Range.Text
    tu = p.Range.Start
    If Len(s) > 1 Then
        If Not p.Previous Is Nothing Then tren = RTrim$(Replace(Replace(p.Previous.Range.Text, vbCr, ""), Chr$(7), ""))
        Set cho = SoatDoan(s, tuDien)
        For Each x In SoatHoa(s, tren)
            If InStr(1, x, " ", vbBinaryCompare) > 0 Then
                cho.Add x
            ElseIf Not p.Range.Information(wdWithInTable) Then
                cho.Add x
            End If
        Next
        For Each x In cho
            m = Split(x, "|")
            k = Khoa(m(1) & ">" & m(2))
            If InStr(1, tuDien, "|" & LCase$(m(1)) & "|", vbBinaryCompare) = 0 Then
                If CoMuc(kq, k) Then
                    Set l = kq(k)
                Else
                    Set l = New clsLoi
                    l.Loai = "xem": l.Ma = "chinh_ta": l.Ten = m(1): l.Dung = m(2)
                    kq.Add l, k
                End If
                l.Vung.Add VungCua(p.Range.Document, p, CLng(m(0)), m(1), tu)
            End If
        Next
    End If
    Set SoatMotDoan = kq
End Function

' Ô điền và trường làm lệch vị trí, nên đoán vị trí trước rồi so lại chữ, lệch thì tìm. tu: chỗ bắt đầu tìm.
Private Function VungCua(doc As Document, p As Paragraph, ByVal cach As Long, ByVal chu As String, tu As Long) As Range
    Dim r As Range
    Set r = doc.Range(p.Range.Start + cach, p.Range.Start + cach + Len(chu))
    If r.Text <> chu Then
        Set r = doc.Range(tu, p.Range.End)
        r.Find.ClearFormatting
        If r.Find.Execute(FindText:=chu, MatchCase:=True, MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop) Then
            tu = r.End
        Else
            Set r = p.Range      ' không tìm được thì chỉ tới đoạn, ThayChu sẽ không sửa chỗ này
        End If
    End If
    Set VungCua = r
End Function

' Thay một chỗ (cho > 0) hoặc mọi chỗ (cho = 0) của một mục. Chỗ nào chữ đã đổi từ lúc soát thì bỏ qua.
Public Function ThayChu(doc As Document, l As clsLoi, ByVal moi As String, ByVal cho As Long, n As Long) As String
    Dim i As Long, r As Range, dai As Long, loi As String
    dai = Len(TatCaChu(doc))
    MoDau doc, "Sửa chính tả"
    On Error GoTo Hong
    For i = l.Vung.Count To 1 Step -1
        If cho = 0 Or i = cho Then
            Set r = l.Vung.Item(i)
            If r.Text = l.Ten Then
                r.Text = moi
                daDoi = True
                n = n + 1
            End If
            l.Vung.Remove i
        End If
    Next
    ThayChu = KetThucThay(doc, "", dai + n * (Len(moi) - Len(l.Ten)))
    Exit Function
Hong:
    loi = Err.Description
    ThayChu = KetThucThay(doc, loi, -1)
End Function

' Sửa một lượt mọi chữ có gợi ý chắc, gộp thành một bước Ctrl+Z. da: các dòng "sai → đúng" đã sửa.
Public Function SuaHetChu(doc As Document, ByVal ds As Collection, ByVal tuDien As String, da As String) As String
    Dim l As clsLoi, r As Range, dai As Long, ma As Double, loi As String, n As Long, s As String, lanSoat As Long
    s = TatCaChu(doc)
    dai = Len(s)
    ma = TongMa(s)
    MoDau doc, "Sửa chính tả"
    On Error GoTo Hong
    For lanSoat = 1 To 2            ' hai lỗi dính nhau ("chậm chễ ,") thì lượt sau mới sửa được lỗi thứ hai
        If lanSoat = 2 Then Set ds = SoatVanBan(doc, tuDien)
        For Each l In ds
            If l.Dung <> "" Then
                n = 0
                For Each r In l.Vung
                    If r.Text = l.Ten Then
                        r.Text = l.Dung
                        daDoi = True
                        n = n + 1
                    End If
                Next
                dai = dai + n * (Len(l.Dung) - Len(l.Ten))
                ma = ma + n * (TongMa(l.Dung) - TongMa(l.Ten))
                If n > 0 Then da = da & IIf(da = "", "", vbLf) & l.Ten & " " & ChrW(&H2192) & " " & l.Dung & IIf(n > 1, " (" & n & " chỗ)", "")
            End If
        Next
    Next
    SuaHetChu = KetThucThay(doc, "", dai, ma)
    Exit Function
Hong:
    loi = Err.Description
    SuaHetChu = KetThucThay(doc, loi, -1)
End Function
