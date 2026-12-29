Option Explicit
' Hộp đặt tên cho từng dòng của trang bìa. Dùng cho ba việc:
' "hoc": học một bìa chuẩn, "gan": gắn loại cho bìa đang mở, "loi": sửa lời hướng dẫn của một bộ.
Private viecBia As String
Private dsDong As Collection           ' các dòng, hoặc các thành phần khi sửa lời hướng dẫn
Private tenD() As String               ' tên thành phần của từng dòng
Private loiD As Object                 ' mã thành phần -> Array(cách viết, ví dụ)
Private dongNay As Long                ' dòng đang hiện ở phần dưới
Private xongB As String

' ---------- Học ----------
' Bìa nào bộ đang có nhận ra hết thì học luôn, không hỏi. idCuoi: bộ vừa thêm sau cùng.
Public Function HocCacBia(tep As Collection, idCuoi As String) As String
    Dim x As Variant, d As Document, ten As String, hong As String, boQua As Long, n As Long, ds As Collection, id As String, loi As String
    For Each x In tep
        ten = Mid$(x, InStrRev(x, "\") + 1)
        loi = ""
        id = ""
        Set d = MoBia(x)
        If d Is Nothing Then
            loi = "không mở được"
        Else
            On Error GoTo Hong               ' một file hỏng không được làm dừng các file sau
            Set ds = DongBia(d)
            If ds.Count < 3 Then
                loi = IIf(BiaHopChu(d), "bìa làm bằng hộp chữ, chưa hỗ trợ", "trang đầu có ít hơn ba dòng")
            ElseIf Not HocMotBia(d, ds, ten, idCuoi, id) Then
                boQua = boQua + 1
            Else
                n = n + 1
                idCuoi = id
            End If
Tiep:
            On Error GoTo 0
            d.Close SaveChanges:=wdDoNotSaveChanges
            DonTam
        End If
        If loi <> "" Then hong = hong & IIf(hong = "", "", ", ") & ten & " (" & loi & ")"
    Next
    HocCacBia = "Đã học " & n & " trang bìa." & IIf(boQua > 0, " Bỏ qua " & boQua & " file.", "") & IIf(n = 1, " Thêm vài bìa nữa để tool biết câu nào cố định.", "") & IIf(hong = "", "", " Chưa học được: " & Left$(hong, 150) & ".")
    Exit Function
Hong:
    loi = Err.Description
    Resume Tiep
End Function

' File người dùng đang mở thì đọc trên bản sao, để không đóng mất của họ
Private Function MoBia(ByVal tep As String) As Document
    Dim x As Document
    For Each x In Documents
        If LCase$(x.FullName) = LCase$(tep) Then
            Set MoBia = BanSao(x)
            Exit Function
        End If
    Next
    Set MoBia = MoKin(tep, True)
End Function

Private Function DuTen(ma() As String) As Boolean
    Dim i As Long
    DuTen = True
    For i = 1 To UBound(ma)
        If ma(i) = "" Then DuTen = False
    Next
End Function

Private Function HocMotBia(d As Document, ds As Collection, ByVal tenTep As String, ByVal idGan As String, id As String) As Boolean
    Dim khop As Collection, ma() As String, i As Long, tenBo As String
    Set khop = BoKhop(ds)
    If khop.Count = 1 Then idGan = khop(1)
    id = idGan
    If id <> "" Then
        ma = KhopBia(ds, id)
        If khop.Count = 1 And DuTen(ma) Then
            HocBia d, ds, ma, New Collection, tenTep, id, ""
            HocMotBia = True
            Exit Function
        End If
    End If
    viecBia = "hoc"
    Set dsDong = ds
    If id = "" Then
        tenD = DoanTenBia(ds)
    Else
        tenD = ma
        For i = 1 To ds.Count
            If ma(i) <> "" Then tenD(i) = Split(QuyTacBia(ma(i)), "|")(6)
        Next
    End If
    NapLoi id
    tenBo = MoHopBia("Đặt tên các dòng của " & tenTep, "Tool đoán sẵn, bạn xem lại từng dòng. Dòng không muốn tính thì để trống tên.", id)
    If xongB <> "ok" Then Exit Function
    id = IdTheoTen(tenBo)
    ma = MaCacDong()
    id = HocBia(d, ds, ma, TpTuHop(), tenTep, id, tenBo)
    HocMotBia = True
End Function

Private Function IdTheoTen(ByVal ten As String) As String
    Dim b As Variant
    For Each b In DsBo()
        If b(2) = "KHAC" And LCase$(b(1)) = LCase$(ten) Then IdTheoTen = b(0)
    Next
End Function

Private Function MaCacDong() As String()
    Dim i As Long, kq() As String
    ReDim kq(0 To dsDong.Count)
    For i = 1 To dsDong.Count
        kq(i) = MaTp(tenD(i))
    Next
    MaCacDong = kq
End Function

' Các thành phần theo thứ tự trên trang, kèm lời hướng dẫn vừa gõ
Private Function TpTuHop() As Collection
    Dim i As Long, ma As String, m As Variant, kq As New Collection
    For i = 1 To dsDong.Count
        ma = MaTp(tenD(i))
        If ma <> "" And Not CoMuc(kq, ma) Then
            m = Array("", "")
            If loiD.Exists(ma) Then m = loiD(ma)
            kq.Add Array(ma, Trim$(tenD(i)), m(0), m(1)), ma
        End If
    Next
    Set TpTuHop = kq
End Function

Private Sub NapLoi(ByVal id As String)
    Dim x As Variant
    Set loiD = CreateObject("Scripting.Dictionary")
    If id = "" Then Exit Sub
    For Each x In DsTp(id)
        loiD(x(0)) = Array(x(2), x(3))
    Next
End Sub

' ---------- Gắn loại cho bìa đang mở ----------
Public Sub GanBiaDangMo(doc As Document)
    Dim ds As Collection, id As String, tenBo As String, ma() As String, i As Long, n As Long, loi As String, khop As Collection, b As Variant, he As String
    If BiKhoa(doc) Then Exit Sub
    he = HeCua(doc)
    If he = "ND30" Or he = "DANG" Then
        Bao "Văn bản này đã nhận ra là văn bản " & IIf(he = "DANG", "Đảng", "hành chính") & ", không phải trang bìa."
        Exit Sub
    End If
    If Not CoBoBia() Then
        Bao "Chưa có bộ trang bìa nào. Vào Mẫu của tôi, Bộ chuẩn, rồi bấm Thêm trang bìa chuẩn hoặc Nhập bộ khung."
        Exit Sub
    End If
    Set ds = DongBia(doc)
    If ds.Count = 0 Then
        Bao IIf(BiaHopChu(doc), "Bìa này làm bằng hộp chữ, tool chưa hỗ trợ.", "Trang đầu chưa có chữ nào.")
        Exit Sub
    End If
    id = BoCuaBia(doc)
    If id = "" Then
        For Each b In DsBo()
            If b(2) = "KHAC" And b(5) <> "1" And id = "" Then id = b(0)
        Next
    End If
    viecBia = "gan"
    Set dsDong = ds
    ma = KhopBia(ds, id)
    tenD = ma
    For i = 1 To ds.Count
        If ma(i) <> "" Then tenD(i) = Split(QuyTacBia(ma(i)), "|")(6)
    Next
    NapLoi id
    tenBo = MoHopBia("Các phần của trang bìa", "Chọn tên cho những dòng còn trống. Chỉ gắn loại, chưa đổi cách trình bày.", id)
    If xongB <> "ok" Then Exit Sub
    id = IdTheoTen(tenBo)
    If id = "" Then Exit Sub
    ma = MaCacDong()
    For i = 1 To ds.Count
        If Not CoMuc(DsTp(id), ma(i)) Then ma(i) = ""
    Next
    loi = GanBia(doc, ds, ma, id, n)
    If loi <> "" Then
        Bao loi
    Else
        Application.StatusBar = "Đã gắn loại cho " & n & " dòng của trang bìa. Bấm Xử lý văn bản để sửa theo bộ khung."
    End If
End Sub

' ---------- Sửa lời hướng dẫn ----------
Public Sub MoLoiBia(ByVal id As String)
    Dim i As Long, x As Variant, ds As New Collection
    viecBia = "loi"
    Set dsDong = DsTp(id)
    If dsDong.Count = 0 Then Exit Sub
    ReDim tenD(0 To dsDong.Count)
    For Each x In dsDong
        i = i + 1
        tenD(i) = x(1)
    Next
    NapLoi id
    MoHopBia "Lời hướng dẫn khi soạn", "Lời này hiện trong Gợi ý khi soạn và đi theo file bộ khung.", id
    If xongB <> "ok" Then Exit Sub
    For Each x In dsDong
        ds.Add Array(x(0), x(1), loiD(x(0))(0), loiD(x(0))(1))
    Next
    GhiTp id, ds
End Sub

' ---------- Hộp ----------
' Trả về tên bộ người dùng chọn. xongB = "ok" nếu bấm nút chính.
Private Function MoHopBia(ByVal tieuDe As String, ByVal phu As String, ByVal id As String) As String
    Dim f As New frmHop, c As Object, y As Double, b As Variant, x As Variant, co As String
    f.Tag = "bia"
    f.DatKho 420, 470
    Set c = f.Them("Label", "tong", 12, 10, 396, 22, Left$(tieuDe, 60))
    c.Font.Size = 13
    c.Font.Bold = True
    Set c = f.Them("Label", "phu", 12, 34, 396, 28, phu)
    c.ForeColor = MauPhu
    f.Them "Label", "n_bo", 12, 68, 60, 14, "Tên bộ"
    Set c = f.Them("ComboBox", "bo", 92, 65, 316, 20)
    If viecBia = "gan" Then c.Style = 2       ' chỉ chọn bộ đang có
    For Each b In DsBo()
        If b(2) = "KHAC" Then c.AddItem b(1)
        If b(0) = id Then c.Text = b(1)
    Next
    If id = "" Then c.Text = "Trang bìa của " & DonViDau()
    c.Locked = (viecBia = "loi")
    y = f.DungDs(12, 94, 396, 9)
    f.Them "Label", "n_ten", 12, y + 4, 78, 14, "Dòng này là"
    Set c = f.Them("ComboBox", "ten", 92, y + 1, 316, 20)
    co = "|"
    For Each x In TpTuHop()
        c.AddItem x(1)
        co = co & x(1) & "|"
    Next
    For Each x In Array("Cơ quan chủ quản", "Đơn vị", "Logo", "Loại tài liệu", "Nhãn đề tài", "Tên đề tài", "Nhãn hướng dẫn", "Người hướng dẫn", "Nhãn thực hiện", "Người thực hiện", "Lớp, ngành, mã số", "Nơi và năm")
        If viecBia = "hoc" And InStr(1, co, "|" & x & "|", vbBinaryCompare) = 0 Then c.AddItem x
    Next
    c.Locked = (viecBia = "loi")
    If viecBia = "gan" Then
        If id <> "" Then
            c.Clear
            c.AddItem ""
            For Each x In DsTp(id)
                c.AddItem x(1)
            Next
        End If
    End If
    f.Them "Label", "n_cach", 12, y + 30, 78, 14, "Cách viết"
    f.Them "TextBox", "cach", 92, y + 27, 316, 20
    f.Them "Label", "n_vd", 12, y + 56, 78, 14, "Ví dụ"
    f.Them "TextBox", "vd", 92, y + 53, 316, 20
    If viecBia = "gan" Then
        f.Controls("cach").Locked = True
        f.Controls("vd").Locked = True
    End If
    Set c = f.Nut("het", 12, y + 84, 256, 30, IIf(viecBia = "hoc", "Học trang bìa này", IIf(viecBia = "gan", "Gắn vào trang bìa", "Lưu lời hướng dẫn")), "chinh")
    f.Nut "thoi", 276, y + 84, 132, 30, IIf(viecBia = "hoc", "Bỏ qua file này", "Thôi")
    NutEsc f
    xongB = ""
    dongNay = 0
    VeBia f, 1
    f.Mo
    MoHopBia = Trim$(f.Controls("bo").Text)
    f.Thao
    Unload f
End Function

Private Function DonViDau() As String
    Dim i As Long, p As Paragraph
    DonViDau = "đơn vị"
    For Each p In dsDong
        i = i + 1
        If tenD(i) = "Đơn vị" Then
            DonViDau = TenThuong(ChuTrong(p.Range.Text))
            Exit Function
        End If
    Next
End Function

Private Function ChuDong(ByVal i As Long) As String
    If viecBia = "loi" Then
        ChuDong = dsDong(i)(1)
    ElseIf KhongCoChu(dsDong(i)) Then
        ChuDong = "(ảnh)"
    Else
        ChuDong = ChuTrong(Replace(Replace(dsDong(i).Range.Text, vbTab, " "), Chr$(11), " "))
    End If
End Function

Private Sub VeBia(f As frmHop, ByVal chon As Long)
    Dim i As Long, nhan As String, mau As Long, m As Variant
    f.XoaMuc
    For i = 1 To dsDong.Count
        If viecBia = "loi" Then
            m = loiD(dsDong(i)(0))
            nhan = IIf(m(0) & m(1) = "", "Chưa có", "Có lời")
        Else
            nhan = IIf(Trim$(tenD(i)) = "", "Trống", "Có tên")
        End If
        mau = IIf(nhan = "Trống", MauXem(), IIf(nhan = "Chưa có", MauPhu(), MauDat()))
        f.ThemMuc Left$(IIf(viecBia = "loi" Or Trim$(tenD(i)) = "", "", tenD(i) & ": ") & ChuDong(i), 80), nhan, mau
    Next
    f.VeDs
    f.ChonMuc chon
    HienDong f
End Sub

Private Sub HienDong(f As frmHop)
    Dim ma As String
    dongNay = f.MucChon
    If dongNay = 0 Then Exit Sub
    ma = MaTp(tenD(dongNay))
    If viecBia = "loi" Then ma = dsDong(dongNay)(0)
    f.Controls("ten").Text = tenD(dongNay)
    f.Controls("cach").Text = ""
    f.Controls("vd").Text = ""
    If loiD.Exists(ma) Then
        f.Controls("cach").Text = loiD(ma)(0)
        f.Controls("vd").Text = loiD(ma)(1)
    End If
End Sub

' Cất những gì vừa gõ ở phần dưới vào dòng đang sửa. True là danh sách phải vẽ lại.
Private Function CatDong(f As frmHop) As Boolean
    Dim ma As String, cu As String
    If dongNay = 0 Then Exit Function
    cu = tenD(dongNay)
    If viecBia <> "loi" Then tenD(dongNay) = Left$(Trim$(Replace(f.Controls("ten").Text, "|", "/")), 40)
    ma = MaTp(tenD(dongNay))
    If viecBia = "loi" Then ma = dsDong(dongNay)(0)
    If ma <> "" And viecBia <> "gan" Then loiD(ma) = Array(Trim$(f.Controls("cach").Text), Trim$(f.Controls("vd").Text))
    CatDong = (cu <> tenD(dongNay)) Or viecBia = "loi"
End Function

Public Sub SuKienBia(f As frmHop, ByVal ten As String)
    Dim i As Long, n As Long
    Select Case ten
        Case "huy", "thoi": f.Hide
        Case "loi"
            i = f.MucChon
            If CatDong(f) Then VeBia f, i Else HienDong f
        Case "het"
            CatDong f
            For i = 1 To dsDong.Count
                If MaTp(tenD(i)) <> "" Then n = n + 1
            Next
            If n = 0 Or Trim$(f.Controls("bo").Text) = "" Then
                f.Controls("phu").Caption = "Cần có tên bộ và ít nhất một dòng được đặt tên."
                Exit Sub
            End If
            xongB = "ok"
            f.Hide
    End Select
End Sub

' Tự kiểm: đi qua vài dòng, đổi một tên rồi bấm nút chính
Public Sub ThuHopBia(f As frmHop)
    Dim cu As String
    If dsDong.Count > 1 And viecBia = "hoc" Then
        SuKien f, "hang2", "bam"
        cu = tenD(1)
        SuKien f, "hang1", "bam"
        f.Controls("ten").Text = "Tên thử"
        SuKien f, "hang2", "bam"
        If tenD(1) <> "Tên thử" Then Err.Raise 1000, , "đổi tên dòng không ăn: " & tenD(1)
        SuKien f, "hang1", "bam"
        f.Controls("ten").Text = cu
    ElseIf viecBia = "loi" Then
        f.Controls("cach").Text = "Lời thử."
    End If
    SuKien f, "het", "bam"
    If xongB <> "ok" Then Err.Raise 1000, , "nút chính của hộp trang bìa không chạy"
End Sub
