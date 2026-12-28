Option Explicit
Private ban As Boolean            ' đang tự đổi nội dung, bỏ qua sự kiện
' Hộp Tạo văn bản
Private ds() As String            ' danh mục khung
Private kh() As String            ' khung đang chọn
Private oSang As String
Private dongY As Boolean
' Hộp Thông tin đơn vị
Private nhap(1, 5) As String
Private heDv As Long
Private dvXong As Boolean
' Hộp Kiểm tra (mở cạnh văn bản)
Private hopKt As frmHop
Private vb As Document
Private loi As Collection
Private daSua As Collection
Private chuSauSua As String
Private thu As Long

Private Function MauNhan() As Long
    MauNhan = RGB(29, 75, 143)
End Function

Private Function MauPhu() As Long
    MauPhu = RGB(86, 97, 115)
End Function

Public Sub SuKien(f As frmHop, ByVal ten As String, ByVal viec As String)
    If ban Then Exit Sub
    On Error GoTo Hong
    Select Case f.Tag
        Case "tao": SuKienTao f, ten, viec
        Case "donvi": SuKienDonVi f, ten, viec
        Case "kiem": SuKienKiem f, ten, viec
        Case "bao": If ten = "dong" Or ten = "huy" Then f.Hide
    End Select
    Exit Sub
Hong:
    ban = False
    Bao "Có lỗi, chưa làm xong việc vừa bấm. Word báo: " & Err.Description
End Sub

Private Sub NutChinh(c As Object)
    c.BackColor = MauNhan
    c.ForeColor = RGB(255, 255, 255)
    c.Font.Bold = True
End Sub

' Nút ẩn để phím Esc đóng được hộp
Private Sub NutEsc(f As frmHop)
    Dim c As Object
    Set c = f.Them("CommandButton", "huy", -60, 0, 20, 10)
    c.Cancel = True
    c.TabStop = False
End Sub

Public Sub Bao(ByVal s As String)
    Dim f As New frmHop, c As Object
    f.Tag = "bao"
    f.DatKho 330, 130
    f.Them "Label", "chu", 16, 16, 298, 72, s
    Set c = f.Them("CommandButton", "dong", 242, 96, 72, 22, "Đóng")
    NutChinh c
    c.Default = True
    NutEsc f
    f.Show
    f.Thao
    Unload f
End Sub

' ---------- Tờ giấy thu nhỏ ----------
' hinh: "ma,x,y,rong,cao;..." tính bằng % khổ giấy
Private Sub VeGiay(f As frmHop, ByVal hinh As String, ByVal x0 As Double, ByVal y0 As Double, ByVal w As Double)
    Dim c As Object, o As Variant, m() As String, i As Long, h As Double
    h = w * 1.414
    For i = f.Controls.Count - 1 To 0 Step -1
        If Left$(f.Controls(i).Name, 2) = "g_" Then f.Controls(i).Visible = False
    Next
    If Not CoNut(f, "giay") Then
        Set c = f.Them("Label", "giay", x0, y0, w, h)
        c.BackStyle = 1
        c.BackColor = RGB(255, 255, 255)
        c.BorderStyle = 1
        c.BorderColor = RGB(125, 135, 150)
    End If
    For Each o In Split(hinh, ";")
        m = Split(o, ",")
        If CoNut(f, "g_" & m(0)) Then
            Set c = f.Controls("g_" & m(0))
        Else
            Set c = f.Them("Label", "g_" & m(0), 0, 0, 1, 1)
        End If
        c.Left = x0 + w * Val(m(1)) / 100
        c.Top = y0 + h * Val(m(2)) / 100
        c.Width = w * Val(m(3)) / 100
        c.Height = h * Val(m(4)) / 100
        c.BackStyle = 1
        c.BackColor = RGB(213, 218, 226)
        c.Visible = True
    Next
End Sub

Private Function CoNut(f As frmHop, ByVal ten As String) As Boolean
    Dim c As Object
    For Each c In f.Controls
        If c.Name = ten Then
            CoNut = True
            Exit Function
        End If
    Next
End Function

Private Sub ToO(f As frmHop, ByVal ten As String, ByVal mau As Long)
    If CoNut(f, "g_" & ten) Then f.Controls("g_" & ten).BackColor = mau
End Sub

' ---------- Tạo văn bản ----------
Public Sub MoTao(Optional ByVal chonSan As String = "18-cong-van")
    Dim f As New frmHop, c As Object, i As Long, doc As Document
    Dim trich As String, gui As String, soan As String, ky As String, nhan As String
    If DocDonVi("ND30", "ban_hanh") = "" And DocDonVi("DANG", "ban_hanh") = "" Then
        MoDonVi 0      ' lần đầu dùng; bấm Hủy thì các ô đơn vị để trống
    End If
    ds = Split(MoiKhung(), vbLf)
    f.Tag = "tao"
    f.DatKho 609, 400
    f.Them "Label", "n_tim", 12, 12, 140, 14, "Tìm loại văn bản"
    f.Them "TextBox", "tim", 12, 27, 162, 21
    Set c = f.Them("ListBox", "loai", 12, 55, 162, 296)
    c.ColumnCount = 2
    c.ColumnWidths = "160 pt;0 pt"
    Set c = f.Them("Label", "ten", 189, 10, 240, 20)
    c.Font.Size = 12.75
    c.Font.Bold = True
    f.Them "Label", "n_trich", 189, 0, 240, 14, "Trích yếu nội dung"
    Set c = f.Them("TextBox", "trich", 189, 0, 240, 46)
    c.MultiLine = True
    c.WordWrap = True
    f.Them "Label", "n_gui", 189, 0, 240, 14, "Kính gửi (nhiều nơi thì cách nhau bằng dấu ;)"
    f.Them "TextBox", "gui", 189, 0, 240, 21
    f.Them "Label", "n_soan", 189, 0, 240, 14, "Đơn vị soạn thảo (viết tắt)"
    f.Them "TextBox", "soan", 189, 0, 240, 21
    f.Them "Label", "n_ky", 189, 0, 240, 14, "Người ký"
    Set c = f.Them("ComboBox", "ky", 189, 0, 240, 21)
    c.Style = 2
    f.Them "Label", "n_nhan", 189, 0, 240, 14, "Nơi nhận khác (cách nhau bằng dấu ;)"
    f.Them "TextBox", "nhan", 189, 0, 240, 21
    Set c = f.Them("Label", "dv", 189, 306, 240, 24)
    c.ForeColor = MauPhu
    f.Them "CommandButton", "sua_dv", 189, 330, 130, 21, "Sửa thông tin đơn vị"
    Set c = f.Them("Label", "sokh", 447, 232, 150, 28)
    c.Font.Bold = True
    Set c = f.Them("Label", "can", 447, 262, 150, 42)
    c.ForeColor = MauPhu
    Set c = f.Them("CommandButton", "tao", 423, 366, 100, 22, "Tạo văn bản")
    NutChinh c
    c.Default = True
    f.Them "CommandButton", "thoi", 529, 366, 68, 22, "Hủy"
    NutEsc f
    For i = 0 To UBound(ds)
        If Split(ds(i), "|")(1) = chonSan Then kh = Split(ds(i), "|")
    Next
    LietKe f, ""
    HienLoai f
    dongY = False
    f.Show
    If dongY Then
        If f.Controls("trich").Visible Then trich = Trim$(Replace(Replace(f.Controls("trich").Text, vbCr, " "), vbLf, ""))
        If f.Controls("gui").Visible Then gui = f.Controls("gui").Text
        If f.Controls("soan").Visible Then soan = Trim$(f.Controls("soan").Text)
        If f.Controls("ky").Visible Then ky = f.Controls("ky").Text
        If f.Controls("nhan").Visible Then nhan = f.Controls("nhan").Text
    End If
    f.Thao
    Unload f
    If dongY Then
        Set doc = TaoVanBan(kh, trich, gui, soan, ky, nhan)
        Application.StatusBar = "Đã tạo văn bản. Chữ xám trong ngoặc vuông là chỗ cần điền."
    End If
End Sub

Private Sub LietKe(f As frmHop, ByVal tim As String)
    Dim c As Object, i As Long, n As Long, m() As String, tieuDe As Boolean, q As String, hien As Boolean
    ban = True
    Set c = f.Controls("loai")
    c.Clear
    q = KhongDau(Trim$(tim))
    For n = 0 To 3
        tieuDe = False
        For i = 0 To UBound(ds)
            m = Split(ds(i), "|")
            hien = (n = 0 And m(7) = "1") Or (n = 1 And m(0) = "ND30" And m(7) = "0") Or (n = 2 And m(0) = "DANG") Or (n = 3 And m(7) = "2")
            If hien And InStr(1, KhongDau(m(2)), q, vbBinaryCompare) > 0 Then
                If Not tieuDe Then
                    ThemDong c, Choose(n + 1, "HAY DÙNG", "HÀNH CHÍNH", "VĂN BẢN ĐẢNG", "KHUNG RIÊNG"), ""
                    tieuDe = True
                End If
                ThemDong c, "   " & m(2), CStr(i)
                If m(0) = kh(0) And m(1) = kh(1) Then c.ListIndex = c.ListCount - 1
            End If
        Next
    Next
    If c.ListCount = 0 Then ThemDong c, "Không có loại này", ""
    ban = False
End Sub

Private Sub ThemDong(c As Object, ByVal chu As String, ByVal ma As String)
    c.AddItem chu
    c.List(c.ListCount - 1, 1) = ma
End Sub

Private Function CoTruong(ByVal ten As String) As Boolean
    CoTruong = InStr(1, kh(3), "," & ten & ",", vbBinaryCompare) > 0
End Function

' Chỉ hiện ô mà loại văn bản này cần, xếp liền nhau từ trên xuống
Private Sub HienLoai(f As frmHop)
    Dim y As Double, x As Variant, c As Object
    ban = True
    f.Controls("ten").Caption = kh(2) & IIf(kh(0) = "DANG", " của Đảng", "")
    y = 38
    XepO f, "trich", CoTruong("trich_yeu"), y
    XepO f, "gui", CoTruong("kinh_gui_1") Or CoTruong("kinh_trinh_1"), y
    XepO f, "soan", CoTruong("ky_hieu_don_vi") Or CoTruong("don_vi_soan_thao"), y
    XepO f, "ky", CoTruong("ho_ten_ky"), y
    XepO f, "nhan", CoTruong("noi_nhan_1"), y
    f.Controls("nhan").Text = DocDonVi(kh(0), "noi_nhan")
    Set c = f.Controls("ky")
    c.Clear
    For Each x In Split(DocDonVi(kh(0), "nguoi_ky"), vbCr)
        If Trim$(x) <> "" Then c.AddItem Trim$(x)
    Next
    If c.ListCount > 0 Then c.ListIndex = 0
    f.Controls("dv").Caption = "Đơn vị: " & IIf(DocDonVi(kh(0), "ban_hanh") = "", "chưa điền", DocDonVi(kh(0), "ban_hanh"))
    f.Controls("can").Caption = kh(6)
    HienSo f
    oSang = ""
    VeGiay f, kh(4), 447, 14, 150
    ban = False
End Sub

Private Sub XepO(f As frmHop, ByVal ten As String, ByVal hien As Boolean, y As Double)
    f.Controls("n_" & ten).Visible = hien
    f.Controls(ten).Visible = hien
    If Not hien Then Exit Sub
    f.Controls("n_" & ten).Top = y
    f.Controls(ten).Top = y + 15
    y = y + 15 + f.Controls(ten).Height + 9
End Sub

Private Sub HienSo(f As frmHop)
    Dim cq As String, dv As String
    cq = DocDonVi(kh(0), "tat")
    dv = Trim$(f.Controls("soan").Text)
    If kh(5) = "" Then
        f.Controls("sokh").Caption = "Không ghi số"
    Else
        f.Controls("sokh").Caption = Replace(Replace(kh(5), "{CQ}", IIf(cq = "", "…", cq)), "{DV}", IIf(dv = "", "…", dv))
    End If
End Sub

Private Sub SuKienTao(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim c As Object, i As Long, o As String
    Select Case ten
        Case "tim"
            If viec = "doi" Then LietKe f, f.Controls("tim").Text
        Case "loai"
            Set c = f.Controls("loai")
            i = c.ListIndex
            If i < 0 Then Exit Sub
            If c.List(i, 1) = "" Then      ' dòng tiêu đề nhóm: nhảy xuống loại đầu tiên
                If i + 1 < c.ListCount Then c.ListIndex = i + 1
                Exit Sub
            End If
            kh = Split(ds(CLng(c.List(i, 1))), "|")
            HienLoai f
        Case "trich", "gui", "soan", "nhan"
            If viec = "doi" And ten = "soan" Then HienSo f
            If viec = "vao" Then
                o = IIf(ten = "soan", "nhan", ten)
                If o <> oSang Then
                    If oSang <> "" Then ToO f, oSang, RGB(213, 218, 226)
                    ToO f, o, MauNhan
                    oSang = o
                End If
            End If
        Case "sua_dv"
            If MoDonVi(IIf(kh(0) = "DANG", 1, 0)) Then HienLoai f
        Case "tao"
            dongY = True
            f.Hide
        Case "thoi", "huy"
            f.Hide
    End Select
End Sub

' ---------- Thông tin đơn vị ----------
Private Function MaDv(ByVal i As Long) As String
    MaDv = Choose(i + 1, "chu_quan", "ban_hanh", "tat", "dia_danh", "nguoi_ky", "noi_nhan")
End Function

Public Function MoDonVi(ByVal he As Long) As Boolean
    Dim f As New frmHop, c As Object, i As Long, n As Long
    For n = 0 To 1
        For i = 0 To 5
            nhap(n, i) = DocDonVi(IIf(n = 1, "DANG", "ND30"), MaDv(i))
        Next
    Next
    heDv = he
    ban = True
    f.Tag = "donvi"
    f.DatKho 390, 352
    f.Them("OptionButton", "he0", 12, 10, 150, 18, "Văn bản hành chính").Value = (he = 0)
    f.Them("OptionButton", "he1", 170, 10, 150, 18, "Văn bản Đảng").Value = (he = 1)
    f.Them "Label", "n0", 12, 36, 366, 14, "Cơ quan chủ quản (nếu có)"
    f.Them "TextBox", "dv0", 12, 51, 366, 21
    f.Them "Label", "n1", 12, 80, 366, 14, "Cơ quan ban hành"
    f.Them "TextBox", "dv1", 12, 95, 366, 21
    f.Them "Label", "n2", 12, 124, 178, 14, "Chữ viết tắt trong ký hiệu"
    f.Them "TextBox", "dv2", 12, 139, 178, 21
    f.Them "Label", "n3", 200, 124, 178, 14, "Địa danh"
    f.Them "TextBox", "dv3", 200, 139, 178, 21
    f.Them "Label", "n4", 12, 168, 366, 28, _
        "Người ký, mỗi dòng một người. Ví dụ: KT. GIÁM ĐỐC, PHÓ GIÁM ĐỐC: Nguyễn Văn A"
    Set c = f.Them("TextBox", "dv4", 12, 197, 366, 52)
    c.MultiLine = True
    c.EnterKeyBehavior = True
    c.ScrollBars = 2
    f.Them "Label", "n5", 12, 256, 366, 14, "Nơi nhận hay dùng (cách nhau bằng dấu ;)"
    f.Them "TextBox", "dv5", 12, 271, 366, 21
    Set c = f.Them("Label", "ghi", 12, 299, 366, 14, "Chỉ lưu trên máy này.")
    c.ForeColor = MauPhu
    Set c = f.Them("CommandButton", "luu", 226, 320, 76, 22, "Lưu")
    NutChinh c
    f.Them "CommandButton", "thoi", 308, 320, 70, 22, "Hủy"
    NutEsc f
    DoDonVi f
    ban = False
    dvXong = False
    f.Show
    f.Thao
    Unload f
    MoDonVi = dvXong
End Function

Private Sub DoDonVi(f As frmHop)
    Dim i As Long
    For i = 0 To 5
        f.Controls("dv" & i).Text = Replace(nhap(heDv, i), vbCr, vbCrLf)
    Next
End Sub

Private Sub GiuDonVi(f As frmHop)
    Dim i As Long
    For i = 0 To 5
        nhap(heDv, i) = Trim$(Replace(f.Controls("dv" & i).Text, vbLf, ""))
    Next
End Sub

Private Sub SuKienDonVi(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim i As Long, n As Long
    Select Case ten
        Case "he0", "he1"
            GiuDonVi f
            heDv = Val(Right$(ten, 1))
            DoDonVi f
        Case "luu"
            GiuDonVi f
            If nhap(heDv, 1) = "" Then
                f.Controls("ghi").Caption = "Điền tên cơ quan ban hành rồi bấm Lưu."
                f.Controls("ghi").ForeColor = RGB(176, 35, 24)
                f.Controls("dv1").SetFocus
                Exit Sub
            End If
            For n = 0 To 1
                For i = 0 To 5
                    GhiDonVi IIf(n = 1, "DANG", "ND30"), MaDv(i), nhap(n, i)
                Next
            Next
            dvXong = True
            f.Hide
        Case "thoi", "huy"
            f.Hide
    End Select
End Sub

' ---------- Kiểm tra ----------
Public Sub MoKiem(ByVal suaLuon As Boolean)
    Dim c As Object, ten As String, hinh As String, i As Long, m() As String
    If Not hopKt Is Nothing Then
        hopKt.Thao
        Unload hopKt
        Set hopKt = Nothing
    End If
    Set vb = ActiveDocument
    Set daSua = New Collection
    chuSauSua = ""
    hinh = HinhMacDinh()
    ten = KhungCua(vb)
    ds = Split(MoiKhung(), vbLf)
    For i = 0 To UBound(ds)
        m = Split(ds(i), "|")
        If m(1) = ten And m(0) = HeCua(vb) Then hinh = m(4)
    Next
    Set hopKt = New frmHop
    With hopKt
        .Tag = "kiem"
        .DatKho 270, 430
        VeGiay hopKt, hinh, 12, 12, 84
        Set c = .Them("Label", "tong", 108, 10, 152, 38)
        c.Font.Size = 14
        c.Font.Bold = True
        Set c = .Them("Label", "phu", 108, 50, 152, 40)
        c.ForeColor = MauPhu
        ChuThich "Đỏ: sai, sửa được", 92, RGB(176, 35, 24)
        ChuThich "Vàng: cần bạn xem lại", 105, RGB(128, 83, 0)
        Set c = .Them("ListBox", "loi", 12, 140, 246, 138)
        c.ColumnCount = 2
        c.ColumnWidths = "186 pt;50 pt"
        .Them "Label", "ct", 12, 286, 246, 64
        .Them "CommandButton", "mot", 12, 354, 110, 22, "Sửa chỗ này"
        .Them "CommandButton", "tiep", 128, 354, 130, 22, "Tới chỗ tiếp theo"
        .Them "CommandButton", "hoan", 12, 396, 62, 22, "Hoàn tác"
        .Them "CommandButton", "lai", 78, 396, 72, 22, "Kiểm tra lại"
        Set c = .Them("CommandButton", "het", 154, 396, 104, 22)
        NutChinh c
        .StartUpPosition = 0
        .Left = Application.Left + Application.Width - .Width - 24
        .Top = Application.Top + 130
    End With
    NutEsc hopKt
    LamMoi
    If suaLuon Then SuaTu loi
    hopKt.Show vbModeless
End Sub

Private Sub ChuThich(ByVal chu As String, ByVal y As Double, ByVal mau As Long)
    hopKt.Them("Label", "th" & y, 108, y, 152, 13, chu).ForeColor = mau
End Sub

Private Function KhungCua(doc As Document) As String
    Dim b As Variable
    For Each b In doc.Variables
        If b.Name = "ND30_khung" Then KhungCua = b.Value
    Next
End Function

Private Function ConMo() As Boolean
    Dim s As String
    On Error Resume Next
    s = vb.Name
    ConMo = (Err.Number = 0 And s <> "")
End Function

Private Function DemSai() As Long
    Dim l As clsLoi
    For Each l In loi
        If l.Loai = "sai" Then DemSai = DemSai + 1
    Next
End Function

' Kiểm lại từ đầu rồi vẽ lại kết quả
Private Sub LamMoi()
    Dim l As clsLoi, c As Object, sai As Long, k As Object, x As Variant
    Set loi = KiemTraVanBan(vb)
    sai = DemSai()
    ban = True
    For Each k In hopKt.Controls
        If Left$(k.Name, 2) = "g_" Then k.BackColor = IIf(HeCua(vb) = "", RGB(255, 255, 255), RGB(213, 218, 226))
    Next
    Set c = hopKt.Controls("loi")
    c.Clear
    For Each l In loi
        ThemDong c, l.Ten & IIf(l.Vung.Count > 1, " (" & l.Vung.Count & " chỗ)", ""), IIf(l.Loai = "sai", "Sai", "Xem lại")
        If l.Loai = "xem" Then ToO hopKt, l.O, RGB(226, 165, 32)
    Next
    For Each l In loi
        If l.Loai = "sai" Then ToO hopKt, l.O, RGB(176, 35, 24)
    Next
    For Each x In daSua
        ThemDong c, x, "Đã sửa"
    Next
    With hopKt
        If sai > 0 Then
            .Controls("tong").Caption = sai & " lỗi định dạng"
        ElseIf loi.Count > 0 Then
            .Controls("tong").Caption = loi.Count & " việc cần xem lại"
        Else
            .Controls("tong").Caption = "Không thấy chỗ sai"
        End If
        If HeCua(vb) = "" Then
            .Controls("phu").Caption = "File cũ, mới kiểm khổ giấy và lề. Bấm Nhận diện để kiểm đủ."
        ElseIf daSua.Count > 0 Then
            .Controls("phu").Caption = "Đã sửa " & daSua.Count & " lỗi, chữ không đổi."
        ElseIf sai > 0 Then
            .Controls("phu").Caption = (loi.Count - sai) & " việc cần bạn xem lại"
        Else
            .Controls("phu").Caption = "Không có lỗi định dạng"
        End If
        .Controls("het").Caption = IIf(HeCua(vb) = "", "Nhận diện", IIf(sai > 0, "Sửa cả " & sai & " lỗi", "Xong"))
        .Controls("hoan").Enabled = (daSua.Count > 0)
    End With
    ban = False
    ChiTiet
End Sub

Private Function DangChon() As clsLoi
    Dim i As Long
    i = hopKt.Controls("loi").ListIndex
    If i >= 0 And i < loi.Count Then Set DangChon = loi(i + 1)
End Function

Private Sub ChiTiet()
    Dim l As clsLoi, s As String
    Set l = DangChon()
    If l Is Nothing Then
        s = "Tool không kiểm được thẩm quyền ký, căn cứ pháp lý và nội dung. Phần này bạn tự đọc lại."
    Else
        s = "Đang là: " & l.Dang & vbCrLf & IIf(l.Loai = "sai", "Quy định: ", "Việc cần: ") & l.Dung
    End If
    hopKt.Controls("ct").Caption = s
    hopKt.Controls("mot").Enabled = False
    hopKt.Controls("tiep").Enabled = False
    If Not l Is Nothing Then
        hopKt.Controls("mot").Enabled = (l.Loai = "sai")
        hopKt.Controls("tiep").Enabled = (l.Vung.Count > 1)
    End If
End Sub

Private Sub ToiCho()
    Dim l As clsLoi, r As Range
    Set l = DangChon()
    If l Is Nothing Then Exit Sub
    If thu > l.Vung.Count Then thu = 1
    Set r = l.Vung(thu)
    ' Lỗi khổ giấy và lề thuộc cả phần, chỉ cần tới đầu phần đó
    If l.Ma = "kho" Or Left$(l.Ma, 3) = "le_" Then Set r = vb.Range(r.Start, r.Start)
    vb.Activate
    r.Select
    ActiveWindow.ScrollIntoView r, True
End Sub

Private Sub SuaTu(chonSua As Collection)
    Dim l As clsLoi, lyDo As String, sua As New Collection, con As New Collection
    If vb.ProtectionType <> wdNoProtection Then
        Bao "Văn bản đang bị khóa chỉnh sửa. Vào tab Xem lại, bấm Hạn chế chỉnh sửa để mở khóa rồi thử lại."
        Exit Sub
    End If
    For Each l In chonSua
        If l.Loai = "sai" Then sua.Add l
    Next
    If sua.Count = 0 Then Exit Sub
    lyDo = SuaLoi(vb, sua)
    LamMoi
    If lyDo <> "" Then
        Bao lyDo
        Exit Sub
    End If
    ' Chỉ ghi "Đã sửa" khi kiểm lại không còn thấy lỗi đó
    For Each l In sua
        If Not CoMuc(loi, l.Ma & "|" & l.Ten) Then daSua.Add l.Ten
    Next
    chuSauSua = TatCaChu(vb)
    LamMoi
    Application.StatusBar = "Đã sửa định dạng, chữ không đổi. Bấm Ctrl+Z để hoàn tác."
End Sub

Private Sub SuKienKiem(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim mot As New Collection, i As Long
    If ten = "huy" Then
        f.Hide
        Exit Sub
    End If
    If Not ConMo() Then
        f.Hide
        Bao "Văn bản này đã đóng. Mở lại rồi bấm Kiểm tra."
        Exit Sub
    End If
    If Left$(ten, 2) = "g_" Then      ' bấm ô trên tờ giấy: chọn lỗi đầu tiên của ô đó
        For i = 1 To loi.Count
            If "g_" & loi(i).O = ten Then
                f.Controls("loi").ListIndex = i - 1
                Exit For
            End If
        Next
        Exit Sub
    End If
    Select Case ten
        Case "loi"
            thu = 1
            ChiTiet
            ToiCho
        Case "tiep"
            thu = thu + 1
            ToiCho
        Case "mot"
            If Not DangChon() Is Nothing Then
                mot.Add DangChon()
                SuaTu mot
            End If
        Case "het"
            If HeCua(vb) = "" Then
                If ChayNhanDien(vb) Then LamMoi
            ElseIf DemSai() > 0 Then
                SuaTu loi
            Else
                f.Hide
            End If
        Case "lai"
            Set daSua = New Collection
            LamMoi
        Case "hoan"
            If TatCaChu(vb) = chuSauSua Then
                vb.Undo 1
                Set daSua = New Collection
                LamMoi
            Else
                Bao "Bạn đã gõ thêm sau khi sửa. Bấm Ctrl+Z trong Word để lùi từng bước."
            End If
    End Select
End Sub

' ---------- File cũ ----------
Private Function BiKhoa(doc As Document) As Boolean
    BiKhoa = doc.ProtectionType <> wdNoProtection
    If BiKhoa Then Bao "Văn bản đang bị khóa chỉnh sửa. Vào tab Xem lại, bấm Hạn chế chỉnh sửa để mở khóa rồi thử lại."
End Function

Private Function ChayNhanDien(doc As Document) As Boolean
    Dim n As Long, lyDo As String
    If BiKhoa(doc) Then Exit Function
    lyDo = NhanDienVanBan(doc, n)
    If lyDo <> "" Then
        Bao lyDo
        Exit Function
    End If
    ChayNhanDien = True
    Application.StatusBar = "Đã gắn loại cho " & n & " đoạn, chưa đổi chữ. Ctrl+Z để hoàn tác."
End Function

Public Sub NhanDienRoiKiem(doc As Document)
    If ChayNhanDien(doc) Then MoKiem False
End Sub

Public Sub GanDoanChon(ByVal ngan As String)
    Dim lyDo As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    lyDo = GanTay(ActiveDocument, Selection.Paragraphs, ngan)
    If lyDo <> "" Then
        Bao lyDo
    Else
        Application.StatusBar = "Đã gắn loại. Bấm Kiểm tra lại để cập nhật danh sách."
    End If
End Sub

Public Sub DonRoiBao()
    Dim n As Long, lyDo As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    If HeCua(ActiveDocument) = "" Then
        Bao "Bấm Nhận diện trước, để tool biết đâu là lời văn. Khoảng trắng ở phần đầu và chữ ký có thể đang giữ bố cục."
        Exit Sub
    End If
    lyDo = DonVanBan(ActiveDocument, n)
    If lyDo = "" Then lyDo = IIf(n = 0, "Không có khoảng trắng thừa.", "Đã dọn " & n & " chỗ, các từ không đổi. Ctrl+Z một lần để hoàn tác.")
    Bao lyDo
End Sub

Public Sub NoiDongChon()
    Dim lyDo As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    lyDo = NoiDong(ActiveDocument, Selection.Range)
    If lyDo <> "" Then Bao lyDo
End Sub

' "1.250.000 đồng" -> "1.250.000 đồng (Bằng chữ: Một triệu hai trăm năm mươi nghìn đồng)"
Public Sub ChenSoBangChu()
    Dim r As Range, s As String, dong As Boolean, chu As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    Set r = Selection.Range
    s = Replace(Replace(r.Text, vbCr, ""), ChrW(160), " ")
    If r.End > r.Start And Right$(r.Text, 1) = vbCr Then r.MoveEnd wdCharacter, -1
    dong = InStr(1, s, "đồng", vbBinaryCompare) > 0
    chu = DocSo(Replace(s, "đồng", ""))
    If chu = "" Then
        Bao "Bôi đen một số nguyên, ví dụ 1.250.000 hoặc 1.250.000 đồng, rồi bấm lại."
    Else
        r.InsertAfter " (Bằng chữ: " & chu & IIf(dong, " đồng", "") & ")"
    End If
End Sub
