Option Explicit
' So hai bản của cùng một văn bản, chỉ ra chữ, số, ngày nào đã đổi. Không xét định dạng.
' Hai bản đều đọc từ bản sao trong bộ nhớ, không file nào bị đổi.
' Phần chữ dưới đây cũng chạy được bằng VBScript để thử ngoài Word: python -X utf8 thu-nghiem/so_sanh.py
Private tepSs(1) As String              ' 0: bản trước, 1: bản sau
Private soSua(1) As Long                ' số chỗ theo dõi thay đổi còn treo trong từng bản
Private kqSs As Document                ' bảng kết quả

' Bỏ những khác biệt mắt không thấy: khoảng trắng, gạch nối dài ngắn, nháy cong thẳng, ký tự ẩn
Public Function GonChu(ByVal s As String) As String
    Dim x As Variant
    For Each x In Array(9, 10, 11, 12, 13, 160, 8239)
        s = Replace(s, ChrW(x), " ")
    Next
    For Each x In Array(1, 2, 5, 7, 31, 173, 8203, 8204, 8205, -257)
        s = Replace(s, ChrW(x), "")
    Next
    For Each x In Array(30, 8209, 8211, 8212, 8722)
        s = Replace(s, ChrW(x), "-")
    Next
    s = Replace(Replace(s, ChrW(8220), """"), ChrW(8221), """")
    s = Replace(Replace(s, ChrW(8216), "'"), ChrW(8217), "'")
    s = Replace(s, ChrW(8230), "...")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    GonChu = Trim(s)
End Function

' Dãy con chung dài nhất. kh(i) là phần tử của b khớp với a(i), -1 là không khớp.
Private Sub Khop(a As Variant, ByVal na As Long, b As Variant, ByVal nb As Long, kh As Variant)
    Dim d As Long, ca As Long, cb As Long, i As Long, j As Long, h() As Long
    ReDim kh(na)
    For i = 0 To na
        kh(i) = -1
    Next
    Do While d < na And d < nb
        If a(d) <> b(d) Then Exit Do
        kh(d) = d
        d = d + 1
    Loop
    ca = na: cb = nb
    Do While ca > d And cb > d
        If a(ca - 1) <> b(cb - 1) Then Exit Do
        ca = ca - 1: cb = cb - 1
        kh(ca) = cb
    Loop
    If ca = d Or cb = d Then Exit Sub
    ' shortcut: phần khác nhau quá 9 triệu ô (khoảng 3.000 đoạn mỗi bên) thì coi như thay hết, khi có văn bản dài vậy thì đổi sang thuật toán Myers
    If CDbl(ca - d) * (cb - d) > 9000000 Then Exit Sub
    ReDim h(ca - d, cb - d)
    For i = ca - d - 1 To 0 Step -1
        For j = cb - d - 1 To 0 Step -1
            If a(d + i) = b(d + j) Then
                h(i, j) = h(i + 1, j + 1) + 1
            ElseIf h(i + 1, j) >= h(i, j + 1) Then
                h(i, j) = h(i + 1, j)
            Else
                h(i, j) = h(i, j + 1)
            End If
        Next
    Next
    i = 0: j = 0
    Do While i < ca - d And j < cb - d
        If a(d + i) = b(d + j) Then
            kh(d + i) = d + j
            i = i + 1: j = j + 1
        ElseIf h(i + 1, j) >= h(i, j + 1) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
End Sub

' Đổi mỗi chuỗi thành một số để so cho nhanh
Private Sub DanhSo(ds As Variant, ByVal n As Long, td As Object, so As Variant)
    Dim i As Long
    ReDim so(n)
    For i = 0 To n - 1
        If Not td.Exists(ds(i)) Then td.Add ds(i), td.Count
        so(i) = td.Item(ds(i))
    Next
End Sub

' Hai đoạn giống nhau bao nhiêu, từ 0 đến 1
Private Function DoGiong(ByVal a As String, ByVal b As String) As Double
    Dim x As Variant, y As Variant, dem As Object, w As Variant, n As Long, i As Long
    x = Split(a, " "): y = Split(b, " ")
    If UBound(x) + 1 > 5 * (UBound(y) + 1) Or UBound(y) + 1 > 5 * (UBound(x) + 1) Then Exit Function
    Set dem = CreateObject("Scripting.Dictionary")
    For Each w In y
        If dem.Exists(w) Then dem.Item(w) = dem.Item(w) + 1 Else dem.Add w, 1
    Next
    For Each w In x
        If dem.Exists(w) Then
            If dem.Item(w) > 0 Then
                n = n + 1
                dem.Item(w) = dem.Item(w) - 1
            End If
        End If
    Next
    DoGiong = 2 * n / (UBound(x) + UBound(y) + 2)
    If DoGiong >= 0.4 Or UBound(x) > 5 Then Exit Function
    For i = 0 To 9                      ' ô số trong bảng, dòng "Số: 12/KH": chỉ khác con số thì vẫn là một chỗ
        a = Replace(a, CStr(i), "0"): b = Replace(b, CStr(i), "0")
    Next
    Do While InStr(a & " " & b, "00") > 0
        a = Replace(a, "00", "0"): b = Replace(b, "00", "0")
    Loop
    a = Replace(a, "0.0", "0"): b = Replace(b, "0.0", "0")
    a = Replace(a, "0.0", "0"): b = Replace(b, "0.0", "0")
    If a = b Then DoGiong = 0.5
End Function

' Trong một quãng khác nhau, đoạn nào của bản trước ứng với đoạn nào của bản sau. ia, ib: số thứ tự các đoạn trong quãng.
Private Sub GhepDoan(a As Variant, b As Variant, ia As Variant, ByVal na As Long, ib As Variant, ByVal nb As Long, kh As Variant)
    Dim i As Long, j As Long, g() As Double, h() As Double
    If na = 0 Or nb = 0 Then Exit Sub
    If na = 1 And nb = 1 Then
        If DoGiong(a(ia(0)), b(ib(0))) >= 0.4 Or (UBound(Split(a(ia(0)), " ")) < 8 And UBound(Split(b(ib(0)), " ")) < 8) Then kh(ia(0)) = ib(0)
        Exit Sub
    End If
    ' shortcut: quãng quá 40.000 cặp thì không ghép, ghi thành bớt và thêm; hai bản khác nhau cỡ đó thì so từng chữ cũng không còn ích
    If CDbl(na) * nb > 40000 Then Exit Sub
    ReDim g(na, nb)
    ReDim h(na, nb)
    For i = na - 1 To 0 Step -1
        For j = nb - 1 To 0 Step -1
            g(i, j) = DoGiong(a(ia(i)), b(ib(j)))
            If h(i + 1, j) >= h(i, j + 1) Then h(i, j) = h(i + 1, j) Else h(i, j) = h(i, j + 1)
            If g(i, j) >= 0.4 Then
                If h(i + 1, j + 1) + g(i, j) >= h(i, j) Then h(i, j) = h(i + 1, j + 1) + g(i, j) Else g(i, j) = 0
            Else
                g(i, j) = 0
            End If
        Next
    Next
    i = 0: j = 0
    Do While i < na And j < nb
        If g(i, j) > 0 Then
            kh(ia(i)) = ib(j)
            i = i + 1: j = j + 1
        ElseIf h(i + 1, j) >= h(i, j + 1) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
End Sub

' Ghép các từ thành câu, chỗ đổi nằm giữa hai dấu E000 và E001, quãng giống nhau dài thì rút gọn
Private Function GhepTu(tu As Variant, ByVal n As Long, doi As Variant) As String
    Dim i As Long, j As Long, k As Long, s As String
    Do While i < n
        j = i
        Do While j < n
            If doi(j) <> doi(i) Then Exit Do
            j = j + 1
        Loop
        If s <> "" Then s = s & " "
        If doi(i) Then s = s & ChrW(-8192)
        For k = i To j - 1
            If Not doi(i) And j - i > 16 And k >= i + 7 And k < j - 7 Then
                If k = i + 7 Then s = s & " " & ChrW(8230)
            Else
                If k > i Then s = s & " "
                s = s & tu(k)
            End If
        Next
        If doi(i) Then s = s & ChrW(-8191)
        i = j
    Loop
    GhepTu = s
End Function

Private Function BoDau(ByVal s As String) As String
    Do While Len(s) > 0 And InStr(".,;:!?/()""'", Left(s & ".", 1)) > 0
        s = Mid(s, 2)
    Loop
    Do While Len(s) > 0 And InStr(".,;:!?/()""'", Right("." & s, 1)) > 0
        s = Left(s, Len(s) - 1)
    Loop
    BoDau = s
End Function

' Các từ đã đổi: so (số, ngày, đơn vị tiền), nho (chỉ chữ hoa hoặc dấu câu), chu (còn lại)
Private Function LoaiDoi(x As Variant, ByVal nx As Long, dx As Variant, y As Variant, ByVal ny As Long, dy As Variant) As String
    Dim so(1) As String, chu(1) As String, i As Long
    For i = 0 To nx - 1
        If dx(i) Then GomTu x(i), so(0), chu(0)
    Next
    For i = 0 To ny - 1
        If dy(i) Then GomTu y(i), so(1), chu(1)
    Next
    LoaiDoi = "chu"
    If chu(0) = chu(1) Then LoaiDoi = "nho"
    If so(0) <> so(1) Then LoaiDoi = "so"
End Function

Private Sub GomTu(ByVal tu As String, so As String, chu As String)
    Dim i As Long, coSo As Boolean
    tu = LCase(BoDau(tu))
    If tu = "" Or tu = "-" Then Exit Sub
    chu = chu & " " & tu
    For i = 0 To 9
        If InStr(tu, CStr(i)) > 0 Then coSo = True
    Next
    If coSo Or InStr(" % tỷ tỉ triệu nghìn ngàn trăm ", " " & tu & " ") > 0 Then so = so & " " & tu
End Sub

' da, db: các đoạn đã qua GonChu, không có đoạn rỗng. Mỗi dòng trả về: loại, đoạn bản trước, đoạn bản sau (-1 là không có), chữ trước, chữ sau.
' Loại: so, chu, nho, them, bot, chuyen
Public Function SoHaiBan(da As Variant, ByVal na As Long, db As Variant, ByVal nb As Long) As String
    Dim td As Object, sa As Variant, sb As Variant, kh As Variant, nguoc As Variant, choB As Object, chuyen As Variant, i As Long, j As Long, k As Long, m As Long
    Dim ia As Variant, ib As Variant, ma As Long, mb As Long, kq As String
    Set td = CreateObject("Scripting.Dictionary")
    DanhSo da, na, td, sa
    DanhSo db, nb, td, sb
    Khop sa, na, sb, nb, kh
    ReDim nguoc(nb)
    ReDim chuyen(nb)
    For j = 0 To nb
        nguoc(j) = -1
        chuyen(j) = -1
    Next
    For i = 0 To na - 1
        If kh(i) >= 0 Then nguoc(kh(i)) = i
    Next
    ' Đoạn y nguyên nhưng nằm chỗ khác. Đoạn ngắn thì bỏ qua, vì "Như trên" hay ô số trùng nhau là chuyện thường.
    Set choB = CreateObject("Scripting.Dictionary")
    For j = nb - 1 To 0 Step -1
        If nguoc(j) < 0 And UBound(Split(db(j), " ")) > 3 Then choB.Item(sb(j)) = j
    Next
    For i = 0 To na - 1
        If kh(i) < 0 Then
            If choB.Exists(sa(i)) Then
                chuyen(choB.Item(sa(i))) = i
                kh(i) = -2
                choB.Remove sa(i)
            End If
        End If
    Next
    i = 0: j = 0
    Do While i < na Or j < nb
        ReDim ia(na)
        ReDim ib(nb)
        ma = 0: mb = 0
        k = i
        Do While k < na
            If kh(k) >= 0 Then Exit Do
            If kh(k) = -1 Then
                ia(ma) = k
                ma = ma + 1
            End If
            k = k + 1
        Loop
        m = j
        Do While m < nb
            If nguoc(m) >= 0 Then Exit Do
            If chuyen(m) < 0 Then
                ib(mb) = m
                mb = mb + 1
            End If
            m = m + 1
        Loop
        GhepDoan da, db, ia, ma, ib, mb, kh
        kq = kq & VietQuang(da, db, i, k, j, m, kh, chuyen)
        i = k + 1: j = m + 1
    Loop
    SoHaiBan = kq
End Function

' Ghi các khác biệt của một quãng theo thứ tự của bản sau, đoạn bị bớt nằm trước đoạn kế tiếp còn giữ
Private Function VietQuang(da As Variant, db As Variant, ByVal i As Long, ByVal hetA As Long, ByVal j As Long, ByVal hetB As Long, kh As Variant, chuyen As Variant) As String
    Dim kq As String, t As String
    t = vbTab
    Do While i < hetA Or j < hetB
        If i < hetA Then
            Do While i < hetA
                If kh(i) >= 0 Then Exit Do
                If kh(i) = -1 Then kq = kq & "bot" & t & i & t & "-1" & t & ChrW(-8192) & da(i) & ChrW(-8191) & t & vbLf
                i = i + 1
            Loop
        End If
        Do While j < hetB
            If i < hetA Then
                If kh(i) = j Then Exit Do
            End If
            If chuyen(j) >= 0 Then
                kq = kq & "chuyen" & t & chuyen(j) & t & j & t & db(j) & t & db(j) & vbLf
            Else
                kq = kq & "them" & t & "-1" & t & j & t & t & ChrW(-8192) & db(j) & ChrW(-8191) & vbLf
            End If
            j = j + 1
        Loop
        If i < hetA Then
            kq = kq & SoDoan(da(i), db(j), i, j)
            i = i + 1: j = j + 1
        End If
    Loop
    VietQuang = kq
End Function

Private Function SoDoan(ByVal a As String, ByVal b As String, ByVal i As Long, ByVal j As Long) As String
    Dim x As Variant, y As Variant, nx As Long, ny As Long, td As Object, sx As Variant, sy As Variant, kh As Variant, dx As Variant, dy As Variant, k As Long
    x = Split(a, " "): y = Split(b, " ")
    nx = UBound(x) + 1: ny = UBound(y) + 1
    Set td = CreateObject("Scripting.Dictionary")
    DanhSo x, nx, td, sx
    DanhSo y, ny, td, sy
    Khop sx, nx, sy, ny, kh
    ReDim dx(nx)
    ReDim dy(ny)
    For k = 0 To ny
        dy(k) = True
    Next
    For k = 0 To nx - 1
        dx(k) = (kh(k) < 0)
        If kh(k) >= 0 Then dy(kh(k)) = False
    Next
    SoDoan = LoaiDoi(x, nx, dx, y, ny, dy) & vbTab & i & vbTab & j & vbTab & GhepTu(x, nx, dx) & vbTab & GhepTu(y, ny, dy) & vbLf
End Function

' ---------- Phần dùng Word ----------

Public Sub MoSoSanh()
    Dim s As String
    tepSs(0) = "": tepSs(1) = ""
    If Documents.Count > 0 Then
        If Len(ActiveDocument.Content.Text) > 1 Then tepSs(1) = ActiveDocument.FullName
    End If
    s = HopSoSanh()
    If s <> "" Then Bao s
End Sub

Public Function SoSanhHai(ByVal truoc As String, ByVal sau As String) As String
    tepSs(0) = truoc: tepSs(1) = sau
    SoSanhHai = HopSoSanh()
End Function

' Trả về lời báo khi không có bảng để mở
Private Function HopSoSanh() As String
    Dim f As New frmHop, c As Object, i As Long
    f.Tag = "sosanh"
    f.DatKho 420, 214
    Set c = f.Them("Label", "tong", 18, 16, 384, 22, "So hai bản của một văn bản")
    c.Font.Size = 12.75
    c.Font.Bold = True
    For i = 0 To 1
        f.Them "Label", "vai" & i, 18, 50 + i * 38, 96, 16, Choose(i + 1, "Bản dự thảo", "Bản trình ký")
        f.Them "Label", "ten" & i, 114, 50 + i * 38, 204, 30
        f.Nut "chon" & i, 326, 44 + i * 38, 76, 26, "Chọn..."
    Next
    f.Them "Label", "ct", 18, 128, 384, 32, "Tìm chữ, số, ngày đã đổi, không xét định dạng. Không sửa file nào."
    Set c = f.Nut("het", 18, 168, 384, 30, "So hai bản", "chinh")
    c.Default = True
    NutEsc f
    VeTep f
    Set kqSs = Nothing
    f.Mo
    HopSoSanh = f.Controls("ct").Tag
    f.Thao
    Unload f
    If Not kqSs Is Nothing Then kqSs.Activate
    Set kqSs = Nothing
End Function

Private Sub VeTep(f As frmHop)
    Dim i As Long, s As String
    For i = 0 To 1
        s = Mid$(tepSs(i), InStrRev(tepSs(i), "\") + 1)
        If s = "" Then s = "Chưa chọn"
        If Len(s) > 70 Then s = Left$(s, 45) & ChrW(8230) & Right$(s, 20)
        f.Controls("ten" & i).Caption = s
        f.Controls("ten" & i).ControlTipText = tepSs(i)
    Next
    f.DatNut "het", "So hai bản", tepSs(0) <> "" And tepSs(1) <> ""
End Sub

Public Sub SuKienSoSanh(f As frmHop, ByVal ten As String)
    Dim h As Object, s As String, duoc As Boolean
    Select Case ten
        Case "chon0", "chon1"
            Set h = Application.FileDialog(3)
            h.Title = IIf(ten = "chon0", "Chọn bản dự thảo", "Chọn bản trình ký")
            h.AllowMultiSelect = False
            h.Filters.Clear
            h.Filters.Add "Văn bản Word", "*.docx;*.doc;*.docm"
            If h.Show = -1 Then tepSs(Val(Right$(ten, 1))) = h.SelectedItems(1)
            VeTep f
        Case "het"
            If LCase$(tepSs(0)) = LCase$(tepSs(1)) Then
                f.Controls("ct").Caption = "Hai ô đang chọn cùng một file. Chọn lại một bản khác."
                Exit Sub
            End If
            f.DatNut "het", "Đang so...", False
            f.Repaint
            s = ChaySo(duoc)
            f.DatNut "het", "So hai bản", True
            If duoc Then
                f.Controls("ct").Tag = s
                f.Hide
            Else
                f.Controls("ct").Caption = s
            End If
        Case "huy": f.Hide
    End Select
End Sub

' duoc: đã so được. Trả về lời báo, rỗng là đã mở bảng kết quả.
Private Function ChaySo(duoc As Boolean) As String
    Dim d(1) As Document, chu(1) As Variant, cho(1) As Collection, n(1) As Long, i As Long, s As String, loi As String
    TatVe
    On Error GoTo Hong
    For i = 0 To 1
        Set cho(i) = New Collection
        Set d(i) = MoBan(tepSs(i), True)
        If d(i) Is Nothing Then
            loi = "Không mở được " & Choose(i + 1, "bản dự thảo", "bản trình ký") & ". File hỏng, có mật khẩu hoặc Word không đọc được."
            GoTo Xong
        End If
        DonTam
        soSua(i) = d(i).Revisions.Count
        If soSua(i) > 0 Then ChapNhanHet d(i)
        loi = ChuyenPhong(d(i), 0)
        If loi <> "" Then
            loi = "Không đọc được chữ phông cũ trong " & Choose(i + 1, "bản dự thảo", "bản trình ký") & ". " & loi
            GoTo Xong
        End If
        LayChu d(i), chu(i), cho(i), n(i)
    Next
    s = SoHaiBan(chu(0), n(0), chu(1), n(1))
    duoc = True
    If s = "" Then
        loi = "Hai bản giống nhau về chữ, số và dấu câu, đã so " & n(1) & " đoạn." & NoiSua()
    Else
        BangSoSanh s, chu, cho, n
    End If
Xong:
    On Error Resume Next
    For i = 0 To 1
        Set cho(i) = Nothing
        If Not d(i) Is Nothing Then d(i).Close SaveChanges:=wdDoNotSaveChanges
    Next
    DonTam
    BatVe
    ChaySo = loi
    Exit Function
Hong:
    loi = "Chưa so xong. Word báo: " & Err.Description
    duoc = False
    Resume Xong
End Function

Private Function NoiSua() As String
    Dim i As Long
    For i = 0 To 1
        If soSua(i) > 0 Then NoiSua = NoiSua & " " & Choose(i + 1, "Bản dự thảo", "Bản trình ký") & " còn " & soSua(i) & " chỗ theo dõi thay đổi chưa chấp nhận, tool so như đã chấp nhận hết."
    Next
End Function

' Chữ của từng đoạn, kể cả bảng, chú thích, hộp chữ, đầu trang, chân trang. Số đánh tự động được ghi kèm vì nó không nằm trong chữ.
Private Sub LayChu(doc As Document, chu As Variant, cho As Collection, n As Long)
    Dim r As Range, x As Range, p As Paragraph, s As String, i As Long
    ReDim chu(100)
    For Each r In doc.StoryRanges
        If r.StoryType <> wdCommentsStory And r.StoryType <= wdFirstPageFooterStory Then
            Set x = r
            Do While Not x Is Nothing
                For Each p In x.Paragraphs
                    s = p.Range.Text
                    If p.Range.ListFormat.ListType <> 0 Then
                        If p.Range.ListFormat.ListType = 2 Then s = "- " & s Else s = p.Range.ListFormat.ListString & " " & s
                    End If
                    If r.StoryType >= wdEvenPagesHeaderStory Then
                        If p.Range.Fields.Count > 0 Then      ' số trang do Word tự điền
                            For i = 0 To 9
                                s = Replace(s, CStr(i), "")
                            Next
                        End If
                    End If
                    s = GonChu(s)
                    If s <> "" And s <> "-" Then
                        If n > UBound(chu) Then ReDim Preserve chu(2 * n)
                        chu(n) = s
                        n = n + 1
                        cho.Add p.Range
                    End If
                Next
                Set x = x.NextStoryRange
            Loop
        End If
    Next
End Sub

' "Trang 2, Điều 3" để người đọc tìm được chỗ trong bản giấy
Private Function NoiCho(r As Range, chu As Variant, ByVal k As Long) As String
    Dim m() As String
    Select Case r.StoryType
        Case wdMainTextStory
            NoiCho = "Trang " & r.Information(wdActiveEndPageNumber)
            If r.Information(wdWithInTable) Then
                NoiCho = NoiCho & ", bảng, hàng " & r.Cells(1).RowIndex & " cột " & r.Cells(1).ColumnIndex
            Else
                Do While k >= 0
                    If chu(k) Like "Điều #*" Then
                        m = Split(chu(k), " ")
                        NoiCho = NoiCho & ", Điều " & Replace(Replace(m(1), ".", ""), ":", "")
                        Exit Do
                    End If
                    k = k - 1
                Loop
            End If
        Case 2, 3: NoiCho = "Chú thích"
        Case 5: NoiCho = "Hộp chữ"
        Case 6, 7, 10: NoiCho = "Đầu trang"
        Case Else: NoiCho = "Chân trang"
    End Select
End Function

Private Sub BangSoSanh(ByVal kq As String, chu() As Variant, cho() As Collection, n() As Long)
    Dim x As Variant, m() As String, hang As String, t As Table, i As Long, j As Long, k As Long, dem(5) As Long, tong As String, ten As Variant, ma As Variant, bang1 As String, noi1 As String
    ma = Array("so", "chu", "them", "bot", "chuyen", "nho")
    ten = Array("Đổi số, ngày", "Đổi chữ", "Thêm đoạn", "Bớt đoạn", "Chuyển chỗ", "Chữ hoa, dấu câu")
    For Each x In Split(kq, vbLf)
        If x <> "" Then
            m = Split(x, vbTab)
            For k = 0 To 5
                If ma(k) = m(0) Then Exit For
            Next
            dem(k) = dem(k) + 1
            i = i + 1
            If CLng(m(2)) >= 0 Then noi1 = NoiCho(cho(1)(CLng(m(2)) + 1), chu(1), CLng(m(2))) Else noi1 = "Bản dự thảo: " & NoiCho(cho(0)(CLng(m(1)) + 1), chu(0), CLng(m(1)))
            If m(0) = "chuyen" Then noi1 = noi1 & ". Trước ở " & LCase$(Left$(NoiCho(cho(0)(CLng(m(1)) + 1), chu(0), CLng(m(1))), 1)) & Mid$(NoiCho(cho(0)(CLng(m(1)) + 1), chu(0), CLng(m(1))), 2)
            hang = hang & vbCr & i & vbTab & noi1 & vbTab & ten(k) & vbTab & vbTab
        End If
    Next
    For k = 0 To 5
        If dem(k) > 0 Then tong = tong & " " & ten(k) & ": " & dem(k) & "."
    Next
    Set t = BangNgang("KẾT QUẢ SO HAI BẢN" & vbCr & "Bản dự thảo: " & tepSs(0) & Chr$(11) & "Bản trình ký: " & tepSs(1) & vbCr & _
        "Có " & i & " chỗ khác nhau, ngày so " & Format$(Now, "dd\/mm\/yyyy") & "." & tong & NoiSua() & vbCr & _
        "Chữ gạch ngang là chữ bị bỏ, chữ đậm là chữ mới. Không xét định dạng, hình ảnh, khoảng trắng, kiểu dấu nháy và gạch nối. Không file nào bị sửa.", _
        "TT" & vbTab & "Chỗ" & vbTab & "Loại" & vbTab & "Bản dự thảo" & vbTab & "Bản trình ký" & hang, Array(28, 100, 72, 278, 278), 3)
    Set kqSs = t.Range.Document
    i = 1
    For Each x In Split(kq, vbLf)
        If x <> "" Then
            m = Split(x, vbTab)
            i = i + 1
            For j = 0 To 1
                GhiO t.Cell(i, 4 + j).Range, m(3 + j), j = 1
            Next
            If m(0) = "so" Then
                t.Cell(i, 3).Range.Font.Bold = True
                t.Cell(i, 3).Range.Font.Color = MauSai()
            End If
        End If
    Next
End Sub

' Chữ nằm giữa hai dấu E000 và E001 là chữ đã đổi
Private Sub GhiO(o As Range, ByVal s As String, ByVal moi As Boolean)
    Dim i As Long, d As Long, dau As Long, r As Range
    o.Text = Replace(Replace(s, ChrW(-8192), ""), ChrW(-8191), "")
    dau = o.Cells(1).Range.Start
    i = InStr(1, s, ChrW(-8192), vbBinaryCompare)
    Do While i > 0
        d = InStr(i, s, ChrW(-8191), vbBinaryCompare)
        Set r = o.Document.Range(dau + i - 1, dau + d - 2)
        If moi Then r.Font.Bold = True Else r.Font.StrikeThrough = True
        r.Font.Color = IIf(moi, RGB(0, 84, 166), MauSai())
        s = Left$(s, i - 1) & Mid$(s, i + 1, d - i - 1) & Mid$(s, d + 1)
        i = InStr(1, s, ChrW(-8192), vbBinaryCompare)
    Loop
End Sub
