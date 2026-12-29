Option Explicit
' "Bộ chuẩn": đo các văn bản đã đúng ý người dùng, lấy điểm chung làm luật cho loại văn bản đó.
' Chỉ giữ số đo và vài dòng chữ lặp lại (người ký, nơi nhận) trong registry của máy này, không giữ bản sao văn bản.
' Mỗi bộ ứng với một hệ, một loại văn bản, một cơ quan. Mỗi file một khóa f_<tên file>, nội dung là các dòng "khóa=giá trị".
' Nghị định 30 đứng trước: luật nằm ngoài khoảng quy định chỉ dùng khi người dùng tự bật.
Private Const UNGDUNG As String = "ND30-AddIn"
Private Const NHIEU As Long = 9999999
Private Const LOI_5 As String = ",NoiDung,CanCu,Dieu,KhoanTieuDe,MucLaMa,"
' Có hay không là tùy nội dung từng văn bản, nên không coi là phần bắt buộc
Private Const TUY_CO As String = ",NoiDung,KhoanTieuDe,MucLaMa,Dieu,Chuong,TenChuong,KinhGuiMuc,QuyenHan,ChuKy,NamGach,DauSao,KemTheo,XacNhan,"
Private luat As Object                 ' các luật đang áp cho văn bản đang xét, Nothing là theo Nghị định
Private tenBo As String
Public boThu As String                 ' lúc tự kiểm chỉ thấy bộ này, không đụng tới bộ của người dùng

' ---------- Số ----------
' Máy đặt tiếng Việt thì CStr(14.5) ra "14,5" và Val đọc thành 14, nên chỗ lưu luôn dùng dấu chấm
Public Function SoMay(ByVal x As Double) As String
    SoMay = Trim$(Str$(Round(x, 1)))
End Function

' Số để hiện cho người đọc, theo dấu thập phân của máy
Public Function SoGon(ByVal x As Double) As String
    SoGon = CStr(Round(x, 1))
End Function

' Giãn dòng gọn thành một số: dương là kiểu dòng (12 là dòng đơn, 18 là 1,5 dòng), âm là chính xác bao nhiêu pt
Public Function DongCua(f As ParagraphFormat) As Double
    DongCua = f.LineSpacing
    If f.LineSpacingRule = wdLineSpaceExactly Or f.LineSpacingRule = wdLineSpaceAtLeast Then DongCua = -f.LineSpacing
End Function

' Phụ lục I: tối thiểu dòng đơn, tối đa 1,5 dòng. Hướng dẫn 05 của Đảng: chính xác 18 đến 22 pt.
Public Function DongDat(ByVal he As String, ByVal x As Double, ByVal co As Double) As Boolean
    If he = "DANG" Then
        DongDat = (-x >= 17.9 And -x <= 22.1)
    ElseIf x < 0 Then
        DongDat = (-x >= co * 1.14 - 0.1 And -x <= co * 1.74 + 0.1)      ' một dòng đơn của Times New Roman cao khoảng 1,15 cỡ chữ
    Else
        DongDat = (x >= 11.9 And x <= 18.1)
    End If
End Function

Public Function CachCua(f As ParagraphFormat) As String
    CachCua = SoMay(Round(f.SpaceBefore)) & "/" & SoMay(f.SpaceAfter)
End Function

' Hai đoạn kề đều là lời văn. Đoạn đầu và đoạn cuối còn phải chừa chỗ cho khối bên cạnh nên không tính.
Public Function GiuaLoiVan(p As Paragraph) As Boolean
    If LaLoiVan(p.Previous) Then GiuaLoiVan = LaLoiVan(p.Next)
End Function

Private Function LaLoiVan(p As Paragraph) As Boolean
    If p Is Nothing Then Exit Function
    If p.Range.Tables.Count > 0 Then Exit Function
    LaLoiVan = InStr(1, LOI_5, "," & Mid$(CStr(p.Style), 6) & ",", vbBinaryCompare) > 0
End Function

' ---------- Đo một văn bản ----------
Private Sub Cong(d As Object, ByVal khoa As String, ByVal gt As String, ByVal n As Long)
    d(khoa & "=" & gt) = d(khoa & "=" & gt) + n
End Sub

' Mỗi khóa giữ giá trị có nhiều chữ nhất
Private Function ChotNhieu(d As Object) As Object
    Dim kq As Object, lon As Object, x As Variant, i As Long, k As String
    Set kq = CreateObject("Scripting.Dictionary")
    Set lon = CreateObject("Scripting.Dictionary")
    For Each x In d.Keys
        i = InStr(1, x, "=", vbBinaryCompare)
        k = Left$(x, i - 1)
        If d(x) > lon(k) Then
            lon(k) = d(x)
            kq(k) = Mid$(x, i + 1)
        End If
    Next
    Set ChotNhieu = kq
End Function

' Văn bản phải nhận diện rồi. Trả về các dòng "khóa=giá trị".
Public Function DoVanBan(doc As Document) As String
    Dim d As Object, p As Paragraph, r As Range, f As Font, pf As ParagraphFormat, he As String, ten As String, loai As String
    Dim n As Long, x As Variant, s As String, sec As Section, ky As String, hoTen As String, xong As Boolean
    he = HeCua(doc)
    Set d = CreateObject("Scripting.Dictionary")
    For Each sec In doc.Sections
        If Not xong And sec.PageSetup.PageWidth < sec.PageSetup.PageHeight Then
            xong = True
            Cong d, "le.tren", SoMay(Mm(sec.PageSetup.TopMargin)), 1
            Cong d, "le.duoi", SoMay(Mm(sec.PageSetup.BottomMargin)), 1
            Cong d, "le.trai", SoMay(Mm(sec.PageSetup.LeftMargin)), 1
            Cong d, "le.phai", SoMay(Mm(sec.PageSetup.RightMargin)), 1
        End If
    Next
    For Each p In DoanVan(doc)
        ten = CStr(p.Style)
        If Left$(ten, 5) = he & " " And Not KhongCoChu(p) Then
            loai = Mid$(ten, 6)
            Set r = p.Range
            r.MoveEnd wdCharacter, -1
            Set f = r.Font
            Set pf = p.Format
            n = r.End - r.Start
            s = Replace(ChuTrong(Replace(r.Text, Chr$(11), ", ")), "=", "")
            Cong d, "phan." & loai, "1", 1
            If QuyTacCua(ten) <> "" Then
                If f.Size <> NHIEU Then Cong d, loai & ".co", SoMay(f.Size), n
                Cong d, loai & ".can", CStr(pf.Alignment), n
                If loai <> "NoiDung" Then
                    If f.Bold <> NHIEU Then Cong d, loai & ".dam", IIf(f.Bold <> 0, "1", "0"), n
                    If f.Italic <> NHIEU Then Cong d, loai & ".ng", IIf(f.Italic <> 0, "1", "0"), n
                ElseIf p.Range.Tables.Count = 0 Then
                    Cong d, "NoiDung.thut", SoMay(Mm(pf.FirstLineIndent)), n
                    Cong d, "NoiDung.dong", SoMay(DongCua(pf)), n
                    If GiuaLoiVan(p) Then Cong d, "NoiDung.cach", CachCua(pf), n
                End If
            End If
            Select Case loai
                Case "QuyenHan", "ChucVu": If hoTen = "" Then ky = ky & IIf(ky = "", "", ", ") & s
                Case "HoTen": If hoTen = "" Then hoTen = s
                Case "NoiNhanMuc"
                    s = GotMuc(s)
                    If s <> "" And Not KhongDau(s) Like "nhu *" And Not KhongDau(s) Like "luu*" Then d("nhan." & s & "=1") = 1
                Case "CoQuanBanHanh", "CoQuanChuQuan": Cong d, "chu." & loai, s, n
                Case "DiaDanh": If InStr(1, s, ",", vbBinaryCompare) > 1 Then Cong d, "chu.DiaDanh", Left$(s, InStr(1, s, ",", vbBinaryCompare) - 1), n
            End Select
        End If
    Next
    If hoTen <> "" And ky <> "" Then Cong d, "chu.KyTen", ky & ": " & hoTen, 1
    Set d = ChotNhieu(d)
    For Each x In d.Keys
        DoVanBan = DoVanBan & IIf(DoVanBan = "", "", vbLf) & x & "=" & d(x)
    Next
End Function

Private Function GotMuc(ByVal s As String) As String
    s = Trim$(s)
    If Left$(s, 1) = "-" Then s = Trim$(Mid$(s, 2))
    Do While Right$(s, 1) = ";" Or Right$(s, 1) = "."
        s = Trim$(Left$(s, Len(s) - 1))
    Loop
    GotMuc = Replace(s, ";", ",")
End Function

' "cong van", "quyet dinh"... "" là chưa biết loại
Public Function LoaiCuaVb(doc As Document) As String
    LoaiCuaVb = KhongDau(ChuCua(doc, "TenLoai"))
    If LoaiCuaVb = "" And ChuCua(doc, "TrichYeuCongVan") <> "" Then LoaiCuaVb = "cong van"
End Function

' ---------- Kho ----------
' Mỗi file đã học có một mã riêng đi theo số đo, để gộp kết quả của nhiều người mà không đếm một file hai lần
Public Function MaFile(ByVal ten As String, ByVal soDo As String) As String
    Dim x As Variant, i As Long, a As Double
    For Each x In Split(soDo, vbLf)
        If Left$(x, 8) = "id.file=" Then MaFile = Mid$(x, 9)
    Next
    If MaFile <> "" Then Exit Function
    For i = 1 To Len(ten & soDo)         ' học từ bản cũ chưa có mã: tính từ tên và số đo, lần nào cũng ra một mã
        a = a * 31 + (AscW(Mid$(ten & soDo, i, 1)) And &HFFFF&)
        a = a - Int(a / 999999999989#) * 999999999989#
    Next
    MaFile = "h" & Format$(a, "0")
End Function

' Học lại cùng tên file thì giữ mã cũ
Public Sub GhiSoDo(ByVal id As String, ByVal tepGoc As String, ByVal soDo As String)
    Dim x As Variant, ma As String, i As Long
    For Each x In FileCuaBo(id)
        If x(0) = tepGoc Then ma = MaFile(x(0), x(1))
    Next
    If ma = "" Then
        Randomize
        For i = 1 To 16
            ma = ma & Mid$("abcdefghijkmnpqrstuvwxyz23456789", Int(Rnd * 32) + 1, 1)
        Next
    End If
    GhiO id, "f_" & tepGoc, soDo & vbLf & "id.file=" & ma
End Sub

Public Function DocO(ByVal id As String, ByVal o As String) As String
    DocO = V(GetSetting(UNGDUNG, "bo_" & id, MaHoa(o), ""))
End Function

Public Sub GhiO(ByVal id As String, ByVal o As String, ByVal s As String)
    SaveSetting UNGDUNG, "bo_" & id, MaHoa(o), MaHoa(s)
End Sub

' Mỗi mục là Array(mã, tên, hệ, loại, cơ quan, "1" nếu đang tắt)
Public Function DsBo() As Collection
    Dim a As Variant, i As Long, m() As String, kq As New Collection
    a = GetAllSettings(UNGDUNG, "bochuan")
    If Not IsEmpty(a) Then
        For i = LBound(a, 1) To UBound(a, 1)
            m = Split(V(a(i, 1)) & vbLf & vbLf & vbLf & vbLf, vbLf)
            If Not dangThu Or a(i, 0) = boThu Then kq.Add Array(CStr(a(i, 0)), m(0), m(1), m(2), m(3), m(4))
        Next
    End If
    Set DsBo = kq
End Function

Public Sub GhiBo(ByVal id As String, ByVal ten As String, ByVal he As String, ByVal loai As String, ByVal cq As String, ByVal tat As String)
    SaveSetting UNGDUNG, "bochuan", id, MaHoa(ten & vbLf & he & vbLf & loai & vbLf & cq & vbLf & tat)
End Sub

Public Sub BatTatBo(ByVal id As String)
    Dim x As Variant
    For Each x In DsBo()
        If x(0) = id Then GhiBo id, x(1), x(2), x(3), x(4), IIf(x(5) = "1", "", "1")
    Next
End Sub

Public Sub XoaBo(ByVal id As String)
    On Error Resume Next             ' chưa có khóa nào thì lệnh này báo lỗi
    DeleteSetting UNGDUNG, "bochuan", id
    DeleteSetting UNGDUNG, "bo_" & id
    QuenBia
End Sub

' Các file của bộ, mỗi mục là Array(tên file, số đo)
Public Function FileCuaBo(ByVal id As String) As Collection
    Dim a As Variant, i As Long, s As String, kq As New Collection
    a = GetAllSettings(UNGDUNG, "bo_" & id)
    If Not IsEmpty(a) Then
        For i = LBound(a, 1) To UBound(a, 1)
            s = V(a(i, 0))
            If Left$(s, 2) = "f_" Then kq.Add Array(Mid$(s, 3), V(a(i, 1)))
        Next
    End If
    Set FileCuaBo = kq
End Function

Public Function MaBoMoi() As String
    MaBoMoi = Format$(Now, "yymmddhhnnss")
    Do While GetSetting(UNGDUNG, "bochuan", MaBoMoi, "") <> ""      ' hai bộ trong cùng một giây
        MaBoMoi = MaBoMoi & "1"
    Loop
    If dangThu Then boThu = MaBoMoi
End Function

' Đưa số đo của một văn bản đã nhận diện vào đúng bộ, chưa có bộ thì lập. Trả về mã bộ, "" là không rõ loại.
' File trùng tên thì thay số đo cũ, tức là học lại.
Public Function HocTep(doc As Document, ByVal tenTep As String) As String
    Dim he As String, loai As String, cq As String, x As Variant, id As String, ten As String
    he = HeCua(doc)
    loai = LoaiCuaVb(doc)
    If he = "" Or he = "KHAC" Or loai = "" Then Exit Function
    cq = ChuCua(doc, "CoQuanBanHanh")
    For Each x In DsBo()
        If x(2) = he And x(3) = loai And KhongDau(x(4)) = KhongDau(cq) Then id = x(0)
    Next
    If id = "" Then
        id = MaBoMoi()
        ten = ChuCua(doc, "TenLoai")
        If ten = "" Then ten = "Công văn" Else ten = UCase$(Left$(ten, 1)) & LCase$(Mid$(ten, 2))
        GhiBo id, Left$(ten, 40) & IIf(cq = "", "", " của " & TenThuong(cq)), he, loai, cq, ""
    End If
    GhiSoDo id, tenTep, DoVanBan(doc)
    HocTep = id
End Function

' ---------- Rút luật ----------
' Mỗi mục là Array(khóa, giá trị, số file giống nhau, số file có, đúng khoảng Nghị định, đang dùng, các file thống nhất).
' Dùng mặc định khi ít nhất hai phần ba số file giống nhau và nằm trong khoảng quy định.
Public Function LuatCua(ByVal id As String, ByVal he As String) As Collection
    Dim d As Object, dem As Object, chot As Object, chinh As Object, x As Variant, y As Variant, i As Long, soFile As Long
    Dim kq As New Collection, k As String, gt As String, du As Boolean, hop As Boolean, dung As Boolean, co As Double, m() As String, tong As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set dem = CreateObject("Scripting.Dictionary")
    For Each x In FileCuaBo(id)
        soFile = soFile + 1
        For Each y In Split(x(1), vbLf)
            i = InStr(1, y, "=", vbBinaryCompare)
            If i > 1 Then
                Cong d, Left$(y, i - 1), Mid$(y, i + 1), 1
                dem(Left$(y, i - 1)) = dem(Left$(y, i - 1)) + 1
            End If
        Next
    Next
    Set chot = ChotNhieu(d)
    Set chinh = DocChinh(id)
    co = 14
    If chot.Exists("NoiDung.co") Then co = Val(chot("NoiDung.co"))
    For Each x In chot.Keys
        k = x
        If DangXet(he, k) Then
            gt = chot(k)
            i = d(k & "=" & gt)
            tong = dem(k)
            If k Like "phan.*" Or k Like "nhan.*" Or k Like "neo#.*" Then tong = soFile      ' file không có phần này cũng là một ý kiến
            du = (i * 3 >= tong * 2)
            If k Like "phan.*" Then du = (i = soFile)
            If k Like "phan.*" Or k Like "nhan.*" Or k Like "chu.*" Or k Like "neo#.*" Then du = du And soFile > 1
            If gt = "?" Then du = False                   ' chữ người gửi bộ khung không gửi kèm
            If he = "KHAC" And k Like "*.co" And i < tong Then
                gt = KhoangCo(d, k)
                du = True
            End If
            dung = du
            If chinh.Exists(k) Then
                m = Split(chinh(k), "|")
                dung = (m(0) = "1")
                If m(1) <> "" Then gt = m(1)
            End If
            hop = HopNghiDinh(he, k, gt, co)
            If Not chinh.Exists(k) Then dung = dung And hop
            kq.Add Array(k, gt, i, tong, hop, dung, du)
        End If
    Next
    Set LuatCua = kq
End Function

' Bỏ những số đo không có ý nghĩa làm luật
Private Function DangXet(ByVal he As String, ByVal k As String) As Boolean
    Dim loai As String, q As String
    loai = Left$(k, InStr(1, k, ".", vbBinaryCompare) - 1)
    If loai = "id" Then Exit Function
    If he = "KHAC" Then
        DangXet = Not (k Like "*.cot" Or k Like "*.nhieu" Or k Like "*.cao")
        Exit Function
    End If
    Select Case loai
        Case "le", "nhan", "chu": DangXet = True
        Case "phan": DangXet = InStr(1, TUY_CO, "," & Mid$(k, 6) & ",", vbBinaryCompare) = 0 And QuyTacCua(he & " " & Mid$(k, 6)) <> ""
        Case Else
            q = QuyTacCua(he & " " & loai)
            If q = "" Then Exit Function
            ' cỡ chữ các phần của lời văn phải bằng nhau nên chỉ học ở Nội dung
            DangXet = Not (loai <> "NoiDung" And k Like "*.co" And InStr(1, LOI_5, "," & loai & ",", vbBinaryCompare) > 0)
    End Select
End Function

' gt có nằm trong khoảng Nghị định 30 hay Hướng dẫn 05 cho phép không
Public Function HopNghiDinh(ByVal he As String, ByVal k As String, ByVal gt As String, ByVal co As Double) As Boolean
    Dim m() As String, loai As String, x As Double, y As Double, i As Long
    If he = "KHAC" Then                  ' ngoài Nghị định 30, không có khoảng nào để so
        HopNghiDinh = True
        Exit Function
    End If
    i = InStr(1, k, ".", vbBinaryCompare)
    loai = Left$(k, i - 1)
    x = Val(gt)
    If loai = "phan" Or loai = "nhan" Or loai = "chu" Then
        HopNghiDinh = True
        Exit Function
    ElseIf loai = "le" Then
        m = Split(LeCuaHe(he, Mid$(k, 4)), "|")
        HopNghiDinh = (x >= Val(m(0)) - 0.2 And x <= Val(m(1)) + 0.2)
        Exit Function
    End If
    m = Split(QuyTacCua(he & " " & loai), "|")
    Select Case Mid$(k, i + 1)
        Case "co": HopNghiDinh = (x >= Val(m(0)) And x <= Val(m(1)))
        Case "dam": HopNghiDinh = (Val(m(2)) < 0 Or Val(m(2)) = x)
        Case "ng": HopNghiDinh = (Val(m(3)) < 0 Or Val(m(3)) = x)
        Case "can": HopNghiDinh = (Val(m(4)) < 0 Or Val(m(4)) = x)
        Case "thut": HopNghiDinh = (x >= 9.8 And x <= 12.9)
        Case "dong": HopNghiDinh = DongDat(he, x, co)
        Case "cach"
            y = Val(Mid$(gt, InStr(1, gt, "/", vbBinaryCompare) + 1))
            HopNghiDinh = (x <= 14 And y <= 14 And x + y >= 5.9)
    End Select
End Function

' Luật người dùng tự bật, tắt, đổi số: khóa -> "1|giá trị mới" hoặc "0|"
Private Function DocChinh(ByVal id As String) As Object
    Dim x As Variant, i As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each x In Split(DocO(id, "chinh"), vbLf)
        i = InStr(1, x, "=", vbBinaryCompare)
        If i > 1 Then d(Left$(x, i - 1)) = Mid$(x, i + 1)
    Next
    Set DocChinh = d
End Function

Public Sub ChinhLuat(ByVal id As String, ByVal k As String, ByVal dung As Boolean, ByVal gt As String)
    Dim d As Object, x As Variant, s As String
    Set d = DocChinh(id)
    d(k) = IIf(dung, "1", "0") & "|" & gt
    For Each x In d.Keys
        s = s & IIf(s = "", "", vbLf) & x & "=" & d(x)
    Next
    GhiO id, "chinh", s
End Sub

' ---------- Áp ----------
' Cùng loại và cùng cơ quan thì lấy bộ đó, không thì lấy bộ cùng loại nếu chỉ có một
Private Function TimBo(ByVal he As String, ByVal loai As String, ByVal cq As String) As Variant
    Dim x As Variant, n As Long, kq As Variant
    For Each x In DsBo()
        If x(2) = he And x(5) <> "1" And (x(3) = loai Or loai Like x(3) & " *") Then
            If KhongDau(x(4)) = KhongDau(cq) And cq <> "" Then
                TimBo = x
                Exit Function
            End If
            n = n + 1
            kq = x
        End If
    Next
    If n = 1 Then TimBo = kq
End Function

Private Sub DatBo(ByVal he As String, ByVal loai As String, ByVal cq As String)
    Dim b As Variant
    Set luat = Nothing
    tenBo = ""
    If he = "" Or loai = "" Then Exit Sub
    b = TimBo(he, loai, cq)
    If Not IsEmpty(b) Then NapBo b
End Sub

Private Sub NapBo(b As Variant)
    Dim x As Variant
    tenBo = b(1)
    Set luat = CreateObject("Scripting.Dictionary")
    For Each x In LuatCua(b(0), b(2))
        If x(5) Then luat(x(0)) = x(1)
    Next
End Sub

' KiemTraVanBan gọi trước khi xét, nên mọi lệnh kiểm và sửa đều theo đúng bộ của văn bản đó
Public Sub ChonBo(doc As Document, ByVal he As String)
    Dim id As String, x As Variant
    If he = "KHAC" Then
        DatBo "", "", ""
        id = BoCuaBia(doc)
        For Each x In DsBo()
            If x(0) = id Then NapBo x
        Next
    ElseIf he = "" Or DsBo().Count = 0 Then
        DatBo "", "", ""
    Else
        DatBo he, LoaiCuaVb(doc), ChuCua(doc, "CoQuanBanHanh")
    End If
End Sub

Public Function BoDangDung() As String
    BoDangDung = tenBo
End Function

Public Function LuatGt(ByVal k As String) As String
    If luat Is Nothing Then Exit Function
    If luat.Exists(k) Then LuatGt = luat(k)
End Function

' Như QuyTacCua nhưng số của bộ chuẩn đè lên khoảng của Nghị định
Public Function QuyTac(ByVal tenStyle As String) As String
    Dim m() As String, n() As String, loai As String, x As String
    QuyTac = QuyTacCua(tenStyle)
    If QuyTac = "" Or luat Is Nothing Then Exit Function
    m = Split(QuyTac, "|")
    loai = Mid$(tenStyle, 6)
    x = LuatGt(IIf(InStr(1, LOI_5, "," & loai & ",", vbBinaryCompare) > 0, "NoiDung", loai) & ".co")
    If x <> "" Then
        n = Split(x & "-" & x, "-")          ' bìa có thể cho một khoảng "20-24"
        m(0) = n(0): m(1) = n(1): m(5) = n(0)
    End If
    x = LuatGt(loai & ".dam")
    If x <> "" Then m(2) = x
    x = LuatGt(loai & ".ng")
    If x <> "" Then m(3) = x
    x = LuatGt(loai & ".can")
    If x <> "" Then m(4) = x
    QuyTac = Join(m, "|")
End Function

Public Function LeApDung(ByVal he As String, ByVal ma As String) As String
    LeApDung = LuatGt("le." & ma)
    If LeApDung = "" Then LeApDung = LeCuaHe(he, ma) Else LeApDung = LeApDung & "|" & LeApDung & "|" & LeApDung
End Function

' Các phần mà văn bản chuẩn nào của bộ cũng có
Public Function PhanBatBuoc() As Collection
    Dim x As Variant
    Set PhanBatBuoc = New Collection
    If luat Is Nothing Then Exit Function
    For Each x In luat.Keys
        If x Like "phan.*" Then PhanBatBuoc.Add Mid$(x, 6)
    Next
End Function

' Văn bản vừa tạo từ khung: đưa về đúng bộ chuẩn của loại đó
Public Sub ApBo(doc As Document)
    Dim ds As Collection, s As String
    ChonBo doc, HeCua(doc)
    If tenBo = "" Then Exit Sub
    Set ds = KiemTraVanBan(doc)
    s = SuaLoi(doc, ds)
    If s <> "" Then Application.StatusBar = "Chưa áp được bộ chuẩn " & tenBo & "."
End Sub

' Chữ điền sẵn khi tạo văn bản. ten: KyTen, NoiNhan. tenLoai: tên hiện của khung, ví dụ "Công văn".
Public Function ChuSan(ByVal he As String, ByVal tenLoai As String, ByVal ten As String) As String
    Dim x As Variant
    DatBo he, KhongDau(tenLoai), DocDonVi(he, "ban_hanh")
    If ten <> "NoiNhan" Then
        ChuSan = LuatGt("chu." & ten)
    ElseIf Not luat Is Nothing Then
        For Each x In luat.Keys
            If x Like "nhan.*" Then ChuSan = ChuSan & IIf(ChuSan = "", "", "; ") & Mid$(x, 6)
        Next
    End If
End Function

' ---------- Lời cho người đọc ----------
Public Function TenLuat(ByVal he As String, ByVal k As String) As String
    Dim i As Long, loai As String, duoi As String
    i = InStr(1, k, ".", vbBinaryCompare)
    loai = Left$(k, i - 1)
    duoi = Mid$(k, i + 1)
    Select Case loai
        Case "le"
            Select Case duoi
                Case "tren": TenLuat = "Lề trên"
                Case "duoi": TenLuat = "Lề dưới"
                Case "trai": TenLuat = "Lề trái"
                Case Else: TenLuat = "Lề phải"
            End Select
        Case "phan": TenLuat = "Phải có: " & Split(QuyTacCua(he & " " & duoi), "|")(6)
        Case "nhan": TenLuat = "Nơi nhận điền sẵn"
        Case "vien": TenLuat = IIf(duoi = "kieu", "Khung viền trang", "Độ dày khung viền")
        Case "neo1", "neo2", "neo3", "neo4", "neo5", "neo6", "neo7", "neo8", "neo9": TenLuat = "Chữ cố định, " & Split(QuyTacCua(he & " " & duoi), "|")(6)
        Case "chu"
            Select Case duoi
                Case "KyTen": TenLuat = "Người ký điền sẵn"
                Case "DiaDanh": TenLuat = "Địa danh điền sẵn"
                Case "CoQuanChuQuan": TenLuat = "Cơ quan chủ quản"
                Case Else: TenLuat = "Cơ quan ban hành"
            End Select
        Case Else
            TenLuat = IIf(loai = "NoiDung", "Lời văn", Split(QuyTacCua(he & " " & loai), "|")(6))
            Select Case duoi
                Case "co": TenLuat = TenLuat & ": cỡ chữ"
                Case "dam": TenLuat = TenLuat & ": chữ đậm"
                Case "ng": TenLuat = TenLuat & ": chữ nghiêng"
                Case "can": TenLuat = TenLuat & ": căn lề"
                Case "thut": TenLuat = TenLuat & ": thụt đầu dòng"
                Case "dong": TenLuat = TenLuat & ": giãn dòng"
                Case "cach": TenLuat = TenLuat & ": cách đoạn"
                Case "phong": TenLuat = TenLuat & ": phông chữ"
                Case "trai": TenLuat = TenLuat & ": thụt lề"
                Case "truoc": TenLuat = TenLuat & ": khoảng cách trên"
                Case "trong": TenLuat = TenLuat & ": dòng trống ở trên"
                Case "rong": TenLuat = TenLuat & ": chiều rộng"
            End Select
    End Select
End Function

Public Function ChuLuat(ByVal k As String, ByVal gt As String) As String
    Dim i As Long, x As Double
    i = InStr(1, k, ".", vbBinaryCompare)
    x = Val(gt)
    ChuLuat = gt
    If k Like "le.*" Or k Like "*.thut" Or k Like "*.trai" Or k Like "*.rong" Then
        ChuLuat = SoGon(x) & " mm"
    ElseIf k Like "phan.*" Then
        ChuLuat = "Có"
    ElseIf k Like "nhan.*" Then
        ChuLuat = Mid$(k, 6)
    ElseIf k = "vien.kieu" Then
        ChuLuat = IIf(gt = "0", "Không có", "Có")
    ElseIf k = "vien.day" Then
        ChuLuat = SoGon(x / 8) & " pt"
    ElseIf k Like "chu.*" Or k Like "neo#.*" Then
        ' giữ nguyên chữ
    Else
        Select Case Mid$(k, i + 1)
            Case "co": ChuLuat = "Cỡ " & SoGon(x) & IIf(InStr(2, gt, "-", vbBinaryCompare) > 0, " đến " & SoGon(Val(Mid$(gt, InStr(2, gt, "-", vbBinaryCompare) + 1))), "")
            Case "truoc": ChuLuat = SoGon(x) & " pt"
            Case "trong": ChuLuat = gt & " dòng"
            Case "dam": ChuLuat = IIf(x = 1, "Đậm", "Không đậm")
            Case "ng": ChuLuat = IIf(x = 1, "Nghiêng", "Đứng")
            Case "can": ChuLuat = TenCan(x)
            Case "dong": ChuLuat = IIf(x < 0, "Chính xác " & SoGon(-x) & " pt", CStr(Round(x / 12, 2)) & " dòng")
            Case "cach": ChuLuat = "Trước " & SoGon(x) & ", sau " & SoGon(Val(Mid$(gt, InStr(1, gt, "/", vbBinaryCompare) + 1))) & " pt"
        End Select
    End If
End Function

' Đúng quy định và quy định không cho chọn khác: hiện ra chỉ thêm rối
Public Function HienNhien(ByVal he As String, ByVal k As String, ByVal hop As Boolean) As Boolean
    Dim m() As String, i As Long
    If he = "KHAC" Or Not hop Or k Like "phan.*" Or k Like "nhan.*" Or k Like "chu.*" Then Exit Function
    i = InStr(1, k, ".", vbBinaryCompare)
    If k Like "le.*" Then
        m = Split(LeCuaHe(he, Mid$(k, 4)), "|")
        HienNhien = (m(0) = m(1))
        Exit Function
    End If
    m = Split(QuyTacCua(he & " " & Left$(k, i - 1)), "|")
    Select Case Mid$(k, i + 1)
        Case "co": HienNhien = (m(0) = m(1))
        Case "dam": HienNhien = (Val(m(2)) >= 0)
        Case "ng": HienNhien = (Val(m(3)) >= 0)
        Case "can": HienNhien = (Val(m(4)) >= 0)
    End Select
End Function

' Người dùng gõ được số mới cho luật này không
Public Function DoiDuocSo(ByVal k As String) As Boolean
    DoiDuocSo = k Like "le.*" Or k Like "*.thut" Or k Like "*.co"
End Function
