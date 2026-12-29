Option Explicit
' Các hộp của "Bộ chuẩn": kho các bộ đã học, và bảng luật của một bộ. Phần đo và rút luật nằm ở HocLuat.
Private dsB As Collection
Private dsL As Collection
Private boXem As Variant               ' bộ đang mở bảng luật
Private viecB As String
Private dsX As Collection               ' các mẫu ở hộp Xuất bộ khung
Private kemX As Object                 ' mã mẫu -> True nếu gửi kèm
Private dongYX As Boolean
Private cauX As String                 ' trang bìa: các câu cố định sẽ gửi đi

' ---------- Kho ----------
Public Sub MoBoChuan()
    Dim f As frmHop, c As Object, y As Double, chon As String
    Do
        Set f = New frmHop
        f.Tag = "bochuan"
        f.DatKho 380, 492
        Set c = f.Them("Label", "tong", 12, 10, 350, 24, "Bộ chuẩn")
        c.Font.Size = 15
        c.Font.Bold = True
        Set c = f.Them("Label", "phu", 12, 36, 356, 30, "Chọn vài văn bản đã đúng ý, nên từ 3 file cùng loại. Tool đo rồi dùng làm quy tắc cho loại đó. File của bạn chỉ được đọc, không bị sửa.")
        c.ForeColor = MauPhu
        y = f.DungDs(12, 74, 356, 7)
        TheNen f, "nen", 12, y, 356, 72
        f.Them "Label", "ct", 20, y + 5, 340, 65
        Set c = f.Nut("them", 12, y + 80, 230, 30, "Thêm văn bản chuẩn", "chinh")
        c.Default = True
        f.Nut "xem", 250, y + 80, 118, 30, "Xem quy tắc"
        f.Nut "tat", 12, y + 116, 114, 24, "Tạm tắt"
        f.Nut "xoa", 133, y + 116, 114, 24, "Xóa bộ này"
        f.Nut "dong", 254, y + 116, 114, 24, "Đóng"
        f.Nut "nhap", 12, y + 146, 174, 24, "Nhập bộ khung"
        f.Nut "xuat", 194, y + 146, 174, 24, "Xuất bộ khung"
        f.Nut "bia", 12, y + 176, 174, 24, "Thêm trang bìa chuẩn"
        f.Nut "huong", 194, y + 176, 174, 24, "Sửa lời hướng dẫn"
        NutEsc f
        viecB = ""
        VeBo f, chon
        f.Mo
        If f.MucChon > 0 And f.MucChon <= dsB.Count Then chon = dsB(f.MucChon)(0)
        f.Thao
        Unload f
        If (viecB <> "xem" And viecB <> "huong") Or chon = "" Then Exit Do
        If viecB = "huong" Then MoLoiBia chon Else MoLuat chon
    Loop Until dangThu
End Sub

Private Sub VeBo(f As frmHop, ByVal chonId As String)
    Dim x As Variant, i As Long, chon As Long
    Set dsB = DsBo()
    f.XoaMuc
    For Each x In dsB
        i = i + 1
        f.ThemMuc x(1), IIf(x(5) = "1", "Đang tắt", FileCuaBo(x(0)).Count & " file"), IIf(x(5) = "1", MauPhu(), MauDat())
        If x(0) = chonId Then chon = i
    Next
    f.VeDs
    If chon = 0 And dsB.Count > 0 Then chon = 1
    f.ChonMuc chon
    HienBo f
End Sub

Private Sub HienBo(f As frmHop)
    Dim x As Variant, b As Variant, s As String, co As Boolean, n As Long, ngoai As Long
    co = f.MucChon > 0
    For Each x In Array("xem", "tat", "xoa", "xuat", "huong")
        f.DatNut x, "", co
    Next
    If Not co Then
        f.Controls("ct").Caption = "Chưa có bộ nào. Bấm Thêm văn bản chuẩn rồi chọn các file, tool tự xếp theo loại và cơ quan. Có file bộ khung người khác gửi thì bấm Nhập bộ khung."
        Exit Sub
    End If
    b = dsB(f.MucChon)
    f.DatNut "huong", "", b(2) = "KHAC"
    f.DatNut "tat", IIf(b(5) = "1", "Bật lại", "Tạm tắt"), True
    For Each x In LuatCua(b(0), b(2))
        If x(5) And Not HienNhien(b(2), x(0), x(4)) Then n = n + 1
        If Not x(4) And Not x(5) Then ngoai = ngoai + 1
    Next
    For Each x In FileCuaBo(b(0))
        s = s & IIf(s = "", "", ", ") & x(0)
    Next
    f.Controls("ct").Caption = "Đang dùng " & n & " quy tắc." & IIf(ngoai > 0, " " & ngoai & " chỗ khác quy định nên chưa dùng, bấm Xem quy tắc để quyết.", "") & vbCrLf & IIf(NguonGoc(b(0)) = "", "Học từ: " & Left$(s, 110), NguonGoc(b(0)))
End Sub

Public Sub SuKienBo(f As frmHop, ByVal ten As String)
    Dim b As Variant
    If f.MucChon > 0 Then b = dsB(f.MucChon)
    Select Case ten
        Case "huy", "dong": f.Hide
        Case "loi": HienBo f
        Case "them": ChonFile f
        Case "xem"
            If IsEmpty(b) Then Exit Sub
            viecB = "xem"
            f.Hide
        Case "tat"
            BatTatBo b(0)
            VeBo f, b(0)
        Case "xoa"
            If Hoi("Xóa bộ " & b(1) & " và mọi quy tắc đã học? Các file văn bản gốc không bị đụng tới.", "Xóa bộ", "", "Thôi") = "n1" Then
                XoaBo b(0)
                VeBo f, ""
            End If
        Case "xuat"
            If IsEmpty(b) Then Exit Sub
            MoXuat f, b
        Case "nhap"
            HoiNhap f
        Case "bia"
            ChonBia f
        Case "huong"
            If IsEmpty(b) Then Exit Sub
            viecB = "huong"
            f.Hide
    End Select
End Sub

Private Sub ChonFile(f As frmHop)
    Dim h As Object, tep As New Collection, x As Variant, s As String, id As String
    Set h = Application.FileDialog(3)
    h.Title = "Chọn các văn bản đã đúng ý, giữ Ctrl để chọn nhiều file"
    h.AllowMultiSelect = True
    h.Filters.Clear
    h.Filters.Add "Văn bản Word", "*.docx;*.doc;*.docm"
    If h.Show <> -1 Then Exit Sub
    For Each x In h.SelectedItems
        tep.Add CStr(x)
    Next
    f.DatNut "them", "Đang đọc " & tep.Count & " file...", False
    f.Repaint
    s = HocCacFile(tep, id)
    f.DatNut "them", "Thêm văn bản chuẩn", True
    VeBo f, id
    If s <> "" Then f.Controls("ct").Caption = s
End Sub

Private Sub ChonBia(f As frmHop)
    Dim h As Object, tep As New Collection, x As Variant, s As String, id As String
    Set h = Application.FileDialog(3)
    h.Title = "Chọn các trang bìa đã đúng ý, giữ Ctrl để chọn nhiều file"
    h.AllowMultiSelect = True
    h.Filters.Clear
    h.Filters.Add "Văn bản Word", "*.docx;*.doc;*.docm"
    If h.Show <> -1 Then Exit Sub
    For Each x In h.SelectedItems
        tep.Add CStr(x)
    Next
    f.DatNut "bia", "Đang đọc " & tep.Count & " file...", False
    f.Repaint
    s = HocCacBia(tep, id)
    f.DatNut "bia", "Thêm trang bìa chuẩn", True
    VeBo f, id
    If s <> "" Then f.Controls("ct").Caption = s
End Sub

' Đọc từng file, file nào hỏng thì ghi lại rồi đi tiếp. idCuoi: bộ vừa thêm sau cùng. Trả về lời báo cho người dùng.
Public Function HocCacFile(tep As Collection, idCuoi As String) As String
    Dim x As Variant, d As Document, id As String, ten As String, hong As String, n As Long, cu As Object, doi As String, he As String, k As Variant
    Set cu = CreateObject("Scripting.Dictionary")
    For Each x In DsBo()
        cu(x(0)) = LuatGon(x(0), x(2))
    Next
    TatVe
    For Each x In tep
        ten = Mid$(x, InStrRev(x, "\") + 1)
        id = ""
        Set d = Nothing
        On Error Resume Next         ' một file hỏng không được làm dừng các file sau
        Set d = MoDeDoc(x)
        If Not d Is Nothing Then id = HocTep(d, ten)
        If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
        On Error GoTo 0
        DonTam
        If id = "" Then
            hong = hong & IIf(hong = "", "", ", ") & ten
        Else
            n = n + 1
            idCuoi = id
        End If
    Next
    BatVe
    For Each x In DsBo()
        If x(0) = idCuoi Then he = x(2)
        If cu.Exists(x(0)) Then
            For Each k In LuatCua(x(0), x(2))
                If k(5) And InStr(1, cu(x(0)), vbLf & k(0) & "=" & k(1) & vbLf, vbBinaryCompare) = 0 Then doi = doi & IIf(doi = "", "", "; ") & TenLuat(x(2), k(0)) & " " & ChuLuat(k(0), k(1))
            Next
        End If
    Next
    If n > 0 And Not dangThu Then DienDonVi idCuoi, he
    HocCacFile = "Đã học " & n & " file." & IIf(doi = "", "", " Quy tắc mới: " & Left$(doi, 120) & ".") & _
        IIf(hong = "", "", " Không nhận ra loại văn bản của: " & Left$(hong, 90) & ".")
End Function

Private Function LuatGon(ByVal id As String, ByVal he As String) As String
    Dim x As Variant
    LuatGon = vbLf
    For Each x In LuatCua(id, he)
        If x(5) Then LuatGon = LuatGon & x(0) & "=" & x(1) & vbLf
    Next
End Function

' Chưa điền thông tin đơn vị thì lấy từ văn bản chuẩn, đã điền thì không đụng tới
Private Sub DienDonVi(ByVal id As String, ByVal he As String)
    Dim x As Variant
    If DocDonVi(he, "ban_hanh") <> "" Then Exit Sub
    For Each x In LuatCua(id, he)
        If x(5) Then
            Select Case x(0)
                Case "chu.CoQuanBanHanh": GhiDonVi he, "ban_hanh", x(1)
                Case "chu.CoQuanChuQuan": GhiDonVi he, "chu_quan", x(1)
                Case "chu.DiaDanh": If DocDonVi(he, "dia_danh") = "" Then GhiDonVi he, "dia_danh", x(1)
            End Select
        End If
    Next
End Sub

' ---------- Xuất, nhập bộ khung ----------
Private Sub MoXuat(cha As frmHop, b As Variant)
    Dim f As New frmHop, c As Object, y As Double, x As Variant, kem As New Collection, duong As String
    cauX = ""
    If b(2) = "KHAC" Then
        If FileCuaBo(b(0)).Count < 2 And Not dangThu Then
            cha.Controls("ct").Caption = "Mới học một trang bìa nên chưa biết câu nào cố định. Thêm ít nhất một bìa nữa rồi hãy xuất."
            Exit Sub
        End If
        For Each x In LuatCua(b(0), b(2))
            If x(5) And x(0) Like "neo#.*" Then
                If GuiDuoc(Mid$(x(0), 6), x(1)) Then cauX = cauX & vbCrLf & "- " & x(1)
            End If
        Next
        cauX = "Câu giống nhau ở các bìa, sẽ gửi kèm:" & cauX & vbCrLf & vbCrLf
    End If
    Set dsX = DsMau()
    Set kemX = CreateObject("Scripting.Dictionary")
    f.Tag = "xuatkhung"
    f.DatKho 380, 448
    Set c = f.Them("Label", "tong", 12, 10, 356, 24, "Xuất bộ khung")
    c.Font.Size = 15
    c.Font.Bold = True
    f.Them "Label", "phu", 12, 38, 356, 58, "Gửi đi: quy tắc của bộ " & b(1) & ", kèm tên cơ quan và địa danh. Không gửi: tên file gốc, người ký, nơi nhận, nội dung văn bản." & vbCrLf & "Cách trình bày nội bộ có thể là thông tin hạn chế, hỏi người phụ trách trước khi gửi."
    Set c = f.Them("Label", "n_ds", 12, 102, 356, 14, "Mẫu của tôi, chọn mẫu muốn gửi kèm:")
    c.ForeColor = MauPhu
    y = f.DungDs(12, 120, 356, 4)
    f.Them "Label", "n_chu", 12, y + 2, 356, 14, "Chữ còn nằm trong mẫu, đọc lại trước khi gửi"
    Set c = f.Them("TextBox", "chu", 12, y + 18, 356, 104)
    c.MultiLine = True
    c.WordWrap = True
    c.ScrollBars = 2
    c.Locked = True
    f.Nut "kem", 12, y + 130, 356, 24, "Gửi kèm mẫu này"
    Set c = f.Nut("het", 12, y + 162, 240, 30, "Chọn chỗ lưu và xuất", "chinh")
    c.Default = True
    f.Nut "thoi", 260, y + 162, 108, 30, "Thôi"
    NutEsc f
    VeXuat f, 1
    dongYX = False
    f.Mo
    f.Thao
    Unload f
    If Not dongYX Or dangThu Then Exit Sub
    duong = ChonThuMuc("Chọn thư mục để lưu bộ khung")
    If duong = "" Then Exit Sub
    duong = duong & "Bo khung " & TenTep(b(1)) & DauGio() & ".docx"
    For Each x In dsX
        If kemX.Exists(x(0)) Then kem.Add x(0)
    Next
    XuatKhung b, kem, duong
    cha.Controls("ct").Caption = "Đã xuất ra " & duong
End Sub

Private Sub VeXuat(f As frmHop, ByVal chon As Long)
    Dim x As Variant
    f.XoaMuc
    For Each x In dsX
        f.ThemMuc x(1), IIf(kemX.Exists(x(0)), "Gửi kèm", "Không"), IIf(kemX.Exists(x(0)), MauDat(), MauPhu())
    Next
    f.VeDs
    If dsX.Count = 0 Then chon = 0
    f.ChonMuc chon
    HienXuat f
End Sub

Private Sub HienXuat(f As frmHop)
    If f.MucChon = 0 Then
        f.Controls("chu").Text = cauX & "Chưa có mẫu nào, bộ khung chỉ gồm quy tắc."
        f.DatNut "kem", "", False
        Exit Sub
    End If
    f.Controls("chu").Text = cauX & ChuTrongMau(dsX(f.MucChon)(0))
    f.DatNut "kem", IIf(kemX.Exists(dsX(f.MucChon)(0)), "Không gửi kèm mẫu này", "Gửi kèm mẫu này"), True
End Sub

Public Sub SuKienXuat(f As frmHop, ByVal ten As String)
    Dim id As String
    Select Case ten
        Case "huy", "thoi": f.Hide
        Case "loi": HienXuat f
        Case "kem"
            If f.MucChon = 0 Then Exit Sub
            id = dsX(f.MucChon)(0)
            If kemX.Exists(id) Then kemX.Remove id Else kemX.Add id, True
            VeXuat f, f.MucChon
        Case "het"
            dongYX = True
            f.Hide
    End Select
End Sub

Private Sub HoiNhap(f As frmHop)
    Dim h As Object, id As String, s As String
    Set h = Application.FileDialog(3)
    h.Title = "Chọn file bộ khung"
    h.AllowMultiSelect = False
    h.Filters.Clear
    h.Filters.Add "Bộ khung", "*.docx"
    If h.Show <> -1 Then Exit Sub
    s = NhapKhung(h.SelectedItems(1), id)
    VeBo f, id
    If s <> "" Then f.Controls("ct").Caption = s
End Sub

' Hỏi trước rồi mới ghi. idMoi: bộ vừa thêm, "" là người dùng bấm Thôi. Trả về lời báo.
Public Function NhapKhung(ByVal duong As String, idMoi As String) As String
    Dim d As Document, kq As Object, mau As Collection, x As Variant, ten As String, cu As Collection, soMau As Long, hong As String, loi As String, tra As String, cho As Long, t As Document, gop As String, soThem As Long, viec As String
    idMoi = ""
    Set d = MoTepMau(duong)
    On Error GoTo Hong
    Set kq = DocKhung(d)
    Set mau = MauTrongBo(d)
    d.Close SaveChanges:=wdDoNotSaveChanges
    Set d = Nothing
    ten = kq("ten")
    Set cu = New Collection
    For Each x In DsBo()
        If LCase$(x(1)) = LCase$(ten) Or (x(2) = kq("he") And x(3) = kq("loai") And KhongDau(x(4)) = KhongDau(kq("cq"))) Then cu.Add x(0)
        If x(2) = kq("he") And x(3) = kq("loai") And (KhongDau(x(4)) = KhongDau(kq("cq")) Or LCase$(x(1)) = LCase$(ten)) Then gop = x(0)
    Next
    loi = "Bộ khung " & ten & ", ngày " & kq("ngay") & ". Học từ " & kq("do").Count & " văn bản, kèm " & mau.Count & " mẫu." & IIf(kq("bo") > 0, " Đã bỏ " & kq("bo") & " dòng không hợp lệ.", "")
    If gop <> "" Then
        tra = Hoi(loi & " Máy này đã có bộ cùng loại, cùng cơ quan. Gộp thì quy tắc tính lại từ văn bản của cả hai bên, file trùng chỉ tính một lần.", "Gộp vào bộ cũ", "Cách khác", "Thôi")
        If tra = "n1" Then viec = "gop"
    End If
    If viec = "" And tra <> "n3" And cu.Count > 0 Then
        tra = Hoi(loi & " Máy này đã có bộ cùng tên hoặc cùng loại, cùng cơ quan. Giữ cả hai thì bộ mới ở trạng thái tạm tắt.", "Thay bộ cũ", "Giữ cả hai", "Thôi")
    ElseIf gop <> "" Then
        ' đã trả lời ở trên
    Else
        tra = Hoi(loi, "Thêm", "", "Thôi")
    End If
    If tra = "n3" Then Exit Function
    If viec = "gop" Then
        idMoi = gop
        soThem = GopKhung(kq, gop)
    Else
        If tra = "n2" Then ten = ten & " (nhập " & Format$(Now, "dd/mm hh:nn") & ")"
        idMoi = GhiKhung(kq, ten, tra = "n2")
    End If
    If tra = "n1" And viec = "" Then                    ' ghi xong bộ mới rồi mới bỏ bộ cũ
        For Each x In cu
            XoaBo x
        Next
    End If
    For Each x In mau
        On Error Resume Next             ' một mẫu hỏng không được làm mất các mẫu sau
        Set t = Nothing
        Set t = MoMauTrongBo(x)
        If Not t Is Nothing Then
            If NhanMot(t, "Mẫu không tên") <> "" Then soMau = soMau + 1
        End If
        If Err.Number <> 0 Then
            hong = " Có mẫu không nhập được: " & Err.Description
            If Not t Is Nothing Then t.Close SaveChanges:=wdDoNotSaveChanges
        End If
        On Error GoTo Hong
    Next
    DonTam
    For Each x In LuatCua(idMoi, kq("he"))
        If Not x(4) Then cho = cho + 1
    Next
    NhapKhung = IIf(viec = "gop", "Đã gộp thêm " & soThem & " văn bản, bỏ qua " & (kq("do").Count - soThem) & " văn bản đã có, vào bộ ", "Đã nhập bộ ") & ten & IIf(soMau > 0, " và " & soMau & " mẫu", "") & "." & IIf(cho > 0, " " & cho & " quy tắc khác quy định đang chờ bạn bật.", "") & hong
    Exit Function
Hong:
    loi = Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
    On Error GoTo 0
    Err.Raise 1000, , loi
End Function

' ---------- Bảng luật ----------
Private Sub MoLuat(ByVal id As String)
    Dim f As New frmHop, c As Object, y As Double, x As Variant
    For Each x In DsBo()
        If x(0) = id Then boXem = x
    Next
    f.Tag = "luat"
    f.DatKho 380, 466
    Set c = f.Them("Label", "tong", 12, 10, 356, 34, boXem(1))
    c.Font.Size = 12.75
    c.Font.Bold = True
    Set c = f.Them("Label", "phu", 12, 46, 356, 16, "Quy tắc học được từ " & FileCuaBo(id).Count & " file")
    c.ForeColor = MauPhu
    y = f.DungDs(12, 68, 356, 9)
    TheNen f, "nen", 12, y, 356, 60
    f.Them "Label", "ct", 20, y + 5, 340, 53
    f.Them "Label", "n_gt", 12, y + 72, 60, 14, "Đổi thành"
    f.Them "TextBox", "gt", 74, y + 69, 54, 21
    f.Nut "doi", 134, y + 68, 66, 24, "Đổi số"
    f.Nut "bat", 208, y + 68, 160, 24, "Không dùng quy tắc này"
    Set c = f.Nut("dong", 12, y + 100, 356, 28, "Xong", "chinh")
    c.Default = True
    NutEsc f
    VeLuat f, 1
    f.Mo
    f.Thao
    Unload f
End Sub

' Chỗ phải quyết đứng đầu, rồi tới quy tắc đang dùng, các phần bắt buộc, cuối cùng là quy tắc không dùng
Private Sub VeLuat(f As frmHop, ByVal chon As Long, Optional ByVal chonK As String = "")
    Dim x As Variant, nhom As Long, i As Long, hang As Long, nhan As String, mau As Long, ds As Collection, c As Variant
    Set ds = LuatCua(boXem(0), boXem(2))
    Set dsL = New Collection
    f.XoaMuc
    For Each c In Array(0, 1, 3, 2)
        nhom = c
        For Each x In ds
            hang = IIf(x(5), 1, IIf(x(4), 2, 0))
            If x(0) Like "phan.*" And x(5) Then hang = 3
            If HienNhien(boXem(2), x(0), x(4)) Then hang = -1
            If hang = nhom Then
                i = i + 1
                dsL.Add x
                If Not x(4) Then
                    nhan = IIf(x(5), "Dùng riêng", "Khác luật")
                    mau = MauXem()
                ElseIf x(5) Then
                    nhan = "Dùng"
                    mau = MauDat()
                Else
                    nhan = IIf(x(6), "Đã tắt", "Lệch nhau")
                    mau = MauPhu()
                End If
                f.ThemMuc Left$(TenLuat(boXem(2), x(0)) & ": " & ChuLuat(x(0), x(1)), 66), nhan, mau
                If x(0) = chonK Then chon = i
            End If
        Next
    Next
    f.VeDs
    If chon > dsL.Count Then chon = dsL.Count
    f.ChonMuc chon
    HienLuat f
End Sub

Private Sub HienLuat(f As frmHop)
    Dim x As Variant, s As String
    If f.MucChon = 0 Then
        f.Controls("ct").Caption = "Các file chưa có điểm chung nào."
        f.DatNut "bat", "", False
        f.DatNut "doi", "", False
        Exit Sub
    End If
    x = dsL(f.MucChon)
    s = ChuLuat(x(0), x(1)) & ". " & x(2) & " trên " & x(3) & " file giống nhau."
    If Not x(4) Then
        s = s & vbCrLf & "Ngoài khoảng của " & IIf(boXem(2) = "DANG", "Hướng dẫn 05", "Nghị định 30") & IIf(x(5), ", đang dùng vì bạn đã bật.", " nên chưa dùng. Chỉ nên bật cho văn bản nội bộ.")
    ElseIf Not x(5) Then
        s = s & vbCrLf & IIf(x(6), "Bạn đã tắt quy tắc này.", "Các file chưa thống nhất nên chưa dùng, vẫn theo quy định chung.")
    End If
    f.Controls("ct").Caption = s
    f.DatNut "bat", IIf(x(5), "Không dùng quy tắc này", "Dùng quy tắc này"), True
    f.DatNut "doi", "", DoiDuocSo(x(0))
    f.Controls("gt").Enabled = DoiDuocSo(x(0))
    f.Controls("gt").Text = IIf(DoiDuocSo(x(0)), SoGon(Val(x(1))), "")
End Sub

Public Sub SuKienLuat(f As frmHop, ByVal ten As String)
    Dim x As Variant, so1 As Double
    If ten = "huy" Or ten = "dong" Then
        f.Hide
        Exit Sub
    End If
    If f.MucChon = 0 Then Exit Sub
    x = dsL(f.MucChon)
    Select Case ten
        Case "loi": HienLuat f
        Case "bat"
            ChinhLuat boXem(0), x(0), Not x(5), IIf(DoiDuocSo(x(0)), x(1), "")
            VeLuat f, f.MucChon, x(0)
        Case "doi"
            so1 = Val(Replace(f.Controls("gt").Text, ",", "."))
            If so1 < IIf(x(0) Like "*.co", 8, 5) Or so1 > IIf(x(0) Like "*.co", 30, 60) Then
                f.Controls("ct").Caption = "Số này không hợp lý. Cỡ chữ từ 8 đến 30, lề và thụt dòng từ 5 đến 60 mm."
                Exit Sub
            End If
            ChinhLuat boXem(0), x(0), True, SoMay(so1)
            VeLuat f, f.MucChon, x(0)
    End Select
End Sub

' ---------- Tự kiểm ----------
Public Sub ThuHopBo(f As frmHop)
    Dim i As Long
    If f.Tag = "xuatkhung" Then
        If dsX.Count > 0 Then
            SuKien f, "hang1", "bam"
            SuKien f, "kem", "bam"
            If kemX.Count <> 1 Or f.Controls("chu").Text = "" Then Err.Raise 1000, , "không chọn được mẫu gửi kèm"
        End If
        SuKien f, "het", "bam"
    ElseIf f.Tag = "bochuan" Then
        If dsB.Count <> 1 Then Err.Raise 1000, , "kho có " & dsB.Count & " bộ"
        SuKien f, "hang1", "bam"
        SuKien f, "tat", "bam"
        If dsB(1)(5) <> "1" Then Err.Raise 1000, , "không tắt được bộ"
        SuKien f, "tat", "bam"
        SuKien f, "xuat", "bam"
        SuKien f, "xem", "bam"
    Else
        For i = 1 To dsL.Count
            If dsL(i)(0) = "le.trai" Then Exit For
        Next
        If i > dsL.Count Then Err.Raise 1000, , "không học được lề trái"
        f.ChonMuc i
        SuKien f, "loi", "bam"
        f.Controls("gt").Text = "33,5"
        SuKien f, "doi", "bam"
        If dsL(f.MucChon)(0) <> "le.trai" Or dsL(f.MucChon)(1) <> "33.5" Then Err.Raise 1000, , "đổi số không ăn: " & dsL(f.MucChon)(1)
        SuKien f, "bat", "bam"
        If dsL(f.MucChon)(5) Then Err.Raise 1000, , "không tắt được quy tắc"
        SuKien f, "bat", "bam"
    End If
End Sub
