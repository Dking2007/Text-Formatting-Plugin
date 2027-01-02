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
Private doiChu As Boolean      ' trong các mục đã sửa có mục đổi chữ
Private soHoan As Long          ' số bước Ctrl+Z của lần sửa gần nhất
Private nghi As Long            ' số chữ nghi sai chính tả còn lại, -1 là chưa soát
Private thu As Long
' Hộp Soát chính tả (mở cạnh văn bản)
Private hopCt As frmHop
Private vbCt As Document
Private loiCt As Collection
Private boQuaCt As String         ' các chữ bỏ qua trong lần soát này, dạng "|a|b|"
Private thuCt As Long
Private luuTd As Boolean
Private lanCt As Collection       ' các lần sửa còn hoàn tác được, mỗi lần là các dòng "sai → đúng"
Private chuCt As Collection       ' chữ của văn bản sau từng lần đó

' Hộp công cụ (mở cạnh văn bản)
Private hopCc As frmHop
Private nhomCc As String
Private dsCc As Collection        ' các dòng của nhóm đang xem
Private vbCc As Document          ' văn bản vừa sửa, để hoàn tác
Private chuCc As String
Private gomBao As Boolean         ' đang chạy từ hộp công cụ: lời báo hiện trong hộp, không mở cửa sổ mới
Private loiGom As String

Public Function MauNhan() As Long
    MauNhan = RGB(29, 75, 143)
End Function

Public Function MauSai() As Long
    MauSai = RGB(176, 35, 24)
End Function

Public Function MauXem() As Long
    MauXem = RGB(128, 83, 0)
End Function

Public Function MauDat() As Long
    MauDat = RGB(28, 102, 55)
End Function

Public Function MauPhu() As Long
    MauPhu = RGB(86, 97, 115)
End Function

Public Sub SuKien(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim loiWord As String
    If f.Tag = "goiy" Then
        On Error GoTo Hong
        SuKienGoiY f, ten
        Exit Sub
    End If
    If ban Then Exit Sub
    GoiYLamLai
    On Error GoTo Hong
    ' Phần chung của danh sách tự vẽ: đổi trang, bấm hàng, phím mũi tên
    If ten = "truoc" Or ten = "sau" Then
        f.LatTrang IIf(ten = "sau", 1, -1)
        Exit Sub
    ElseIf ten Like "hang#*" Then
        If Not f.ChonMuc(f.MucCuaHang(Val(Mid$(ten, 5)))) Then Exit Sub
        ten = "loi"
    ElseIf viec = "len" Or viec = "xuong" Then
        If Not f.ChonMuc(f.MucChon + IIf(viec = "len", -1, 1)) Then Exit Sub
    End If
    Select Case f.Tag
        Case "tao": SuKienTao f, ten, viec
        Case "donvi": SuKienDonVi f, ten, viec
        Case "kiem": SuKienKiem f, ten, viec
        Case "chinhta": SuKienCt f, ten, viec
        Case "congcu": SuKienCc f, ten
        Case "tudien"
            If ten = "luu" Then luuTd = True
            If ten = "luu" Or ten = "thoi" Or ten = "huy" Then f.Hide
        Case "luumau": SuKienLuuMau f, ten
        Case "mau": SuKienMau f, ten, viec
        Case "dienmau": SuKienDien f, ten
        Case "hoi": SuKienHoi f, ten
        Case "doan": SuKienDoan f, ten
        Case "bochuan": SuKienBo f, ten
        Case "luat": SuKienLuat f, ten
        Case "xuatkhung": SuKienXuat f, ten
        Case "bia": SuKienBia f, ten
        Case "thumuc": SuKienThuMuc f, ten
        Case "sosanh": SuKienSoSanh f, ten
        Case "bao": If ten = "dong" Or ten = "huy" Then f.Hide
    End Select
    Exit Sub
Hong:
    loiWord = Err.Description
    BatVe True
    ban = False
    gomBao = False
    If f.Tag = "kiem" Or f.Tag = "chinhta" Or f.Tag = "congcu" Then f.DatNut "het", "Thử lại", True
    Bao "Có lỗi, chưa làm xong việc vừa bấm. Word báo: " & loiWord
End Sub

' Có hộp nào đang mở cạnh văn bản không: gợi ý khi soạn nhường chỗ
Public Function CoHopCanh() As Boolean
    If Not hopKt Is Nothing Then CoHopCanh = hopKt.Visible
    If Not hopCt Is Nothing Then CoHopCanh = CoHopCanh Or hopCt.Visible
    If Not hopCc Is Nothing Then CoHopCanh = CoHopCanh Or hopCc.Visible
End Function

' Cửa sổ Word cao thì danh sách dài thêm, đỡ phải lật trang. khac: chiều cao các phần còn lại của hộp.
Public Function SoHangVua(ByVal khac As Double) As Long
    SoHangVua = Int((Application.Height - khac - 70) / 26)
    If SoHangVua < 5 Then SoHangVua = 5
    If SoHangVua > 12 Then SoHangVua = 12
End Function

' Hộp mở cạnh văn bản: nằm bên phải, không tràn khỏi cửa sổ Word
Public Sub DatBen(f As frmHop)
    Dim y As Double
    f.StartUpPosition = 0
    f.Left = Application.Left + Application.Width - f.Width - 24
    y = Application.Height - f.Height - 16
    If y > 130 Then y = 130
    If y < 0 Then y = 0
    f.Top = Application.Top + y
End Sub

' Nền nhạt cho phần chi tiết
Public Sub TheNen(f As frmHop, ByVal ten As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim c As Object
    Set c = f.Them("Label", ten, x, y, w, h)
    c.BackStyle = 1
    c.BackColor = RGB(244, 246, 249)
End Sub

' Báo ngay là đang chạy, vì văn bản dài thì mất vài giây
Private Sub DangChay(f As frmHop, ByVal chu As String)
    f.DatNut "het", chu, False
    f.Repaint
End Sub

' Nút ẩn để phím Esc đóng được hộp
Public Sub NutEsc(f As frmHop)
    Dim c As Object
    Set c = f.Them("CommandButton", "huy", -60, 0, 20, 10)
    c.Cancel = True
    c.TabStop = False
End Sub

Public Sub Bao(ByVal s As String)
    Dim f As New frmHop, c As Object
    If gomBao Then
        loiGom = s
        Exit Sub
    End If
    ban = False      ' lệnh hỏng giữa chừng có thể để kẹt cờ này, khi đó nút Đóng không ăn
    f.Tag = "bao"
    f.DatKho 340, 138
    f.Them "Label", "chu", 18, 18, 304, 72, s
    Set c = f.Nut("dong", 242, 98, 80, 26, "Đóng", "chinh")
    c.Default = True
    NutEsc f
    f.Mo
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
' trichSan, guiSan: điền sẵn khi soạn theo một văn bản khác. canCu: câu viện dẫn văn bản đó, đưa vào dòng căn cứ của khung nếu có.
Public Function MoTao(Optional ByVal chonSan As String = "18-cong-van", Optional ByVal trichSan As String = "", Optional ByVal guiSan As String = "", _
        Optional ByVal canCu As String = "") As Document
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
    c.ColumnWidths = "142 pt;0 pt"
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
    f.Them "Label", "n_ky", 189, 0, 240, 14, "Người ký (chức vụ: họ tên)"
    Set c = f.Them("ComboBox", "ky", 189, 0, 240, 21)      ' chọn sẵn hoặc gõ thẳng
    f.Them "Label", "n_nhan", 189, 0, 240, 14, "Nơi nhận khác (cách nhau bằng dấu ;)"
    f.Them "TextBox", "nhan", 189, 0, 240, 21
    Set c = f.Them("Label", "dv", 189, 306, 240, 24)
    c.ForeColor = MauPhu
    f.Nut "sua_dv", 189, 329, 130, 23, "Sửa thông tin đơn vị"
    Set c = f.Them("Label", "sokh", 447, 232, 150, 28)
    c.Font.Bold = True
    Set c = f.Them("Label", "can", 447, 262, 150, 42)
    c.ForeColor = MauPhu
    Set c = f.Nut("tao", 415, 363, 106, 26, "Tạo văn bản", "chinh")
    c.Default = True
    f.Nut "thoi", 529, 363, 68, 26, "Hủy"
    NutEsc f
    For i = 0 To UBound(ds)
        If Split(ds(i), "|")(1) = chonSan Then kh = Split(ds(i), "|")
    Next
    LietKe f, ""
    HienLoai f
    If trichSan <> "" Then f.Controls("trich").Text = trichSan
    If guiSan <> "" Then f.Controls("gui").Text = guiSan
    dongY = False
    f.Mo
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
        If canCu <> "" Then Dien doc, "can_cu_2", canCu
        Set MoTao = doc
        Application.StatusBar = "Đã tạo văn bản. Chữ xám trong ngoặc vuông là chỗ cần điền."
    End If
End Function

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
    Dim cu As String, y As Double, x As Variant, c As Object
    ban = True
    f.Controls("ten").Caption = kh(2) & IIf(kh(0) = "DANG", " của Đảng", "")
    y = 38
    XepO f, "trich", CoTruong("trich_yeu"), y
    XepO f, "gui", CoTruong("kinh_gui_1") Or CoTruong("kinh_trinh_1"), y
    XepO f, "soan", CoTruong("ky_hieu_don_vi") Or CoTruong("don_vi_soan_thao"), y
    XepO f, "ky", CoTruong("ho_ten_ky"), y
    XepO f, "nhan", CoTruong("noi_nhan_1"), y
    f.Controls("nhan").Text = DocDonVi(kh(0), "noi_nhan")
    If f.Controls("nhan").Text = "" Then f.Controls("nhan").Text = ChuSan(kh(0), kh(2), "NoiNhan")
    Set c = f.Controls("ky")
    cu = c.Text
    c.Clear
    If ChuSan(kh(0), kh(2), "KyTen") <> "" Then c.AddItem ChuSan(kh(0), kh(2), "KyTen")      ' người hay ký loại này đứng đầu
    For Each x In Split(DocDonVi(kh(0), "nguoi_ky"), vbCr)
        If Trim$(x) <> "" Then c.AddItem Trim$(x)
    Next
    If c.ListCount > 0 Then c.ListIndex = 0 Else c.Text = cu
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
    f.Nut "luu", 222, 316, 76, 26, "Lưu", "chinh"
    f.Nut "thoi", 306, 316, 72, 26, "Hủy"
    NutEsc f
    DoDonVi f
    ban = False
    dvXong = False
    f.Mo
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
Public Sub MoKiem(ByVal suaLuon As Boolean, Optional ByVal xuLy As Boolean = False)
    Dim c As Object, ten As String, hinh As String, i As Long, m() As String, y As Double, so As Long
    If Not hopKt Is Nothing Then
        hopKt.Thao
        Unload hopKt
        Set hopKt = Nothing
    End If
    Set vb = ActiveDocument
    Set daSua = New Collection
    chuSauSua = ""
    doiChu = False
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
        so = SoHangVua(300)
        .DatKho 300, 300 + so * 26
        VeGiay hopKt, hinh, 12, 12, 60
        Set c = .Them("Label", "tong", 84, 12, 204, 24)
        c.Font.Size = 15
        c.Font.Bold = True
        Set c = .Them("Label", "phu", 84, 40, 204, 44)
        c.ForeColor = MauPhu
        y = .DungDs(12, 106, 276, so)
        TheNen hopKt, "nen", 12, y, 276, 72
        .Them "Label", "ct", 20, y + 5, 260, 66
        .Nut "mot", 12, y + 78, 134, 25, "Sửa chỗ này"
        .Nut "tiep", 154, y + 78, 134, 25, "Tới chỗ tiếp theo"
        .Nut "het", 12, y + 109, 276, 30, "Xong", "chinh"
        .Nut "hoan", 12, y + 144, 80, 22, "Hoàn tác", "chu"
        .Nut "lai", 200, y + 144, 88, 22, "Kiểm tra lại", "chu"
        DatBen hopKt
    End With
    NutEsc hopKt
    nghi = -1
    If xuLy Then
        Set loi = New Collection
        hopKt.Controls("tong").Caption = "Đang xử lý"
        hopKt.Controls("phu").Caption = "Mỗi bước tự so lại chữ, lệch thì tự hoàn tác."
        hopKt.Mo vbModeless
        ChayXuLy
    Else
        LamMoi
        If suaLuon Then SuaTu loi, "sai"
        hopKt.Mo vbModeless
    End If
End Sub

Private Function KhungCua(doc As Document) As String
    Dim b As Variable
    For Each b In doc.Variables
        If b.Name = "ND30_khung" Then KhungCua = b.Value
    Next
End Function

Public Function ConMo(doc As Document) As Boolean
    Dim s As String
    On Error Resume Next
    s = doc.Name
    ConMo = (Err.Number = 0 And s <> "")
End Function

' Số mục "Xem lại" nút Xử lý sửa được
Private Function DemViec() As Long
    Dim l As clsLoi
    For Each l In loi
        If l.Loai = "xem" Then
            If CoTheSua(HeCua(vb), l) And Not CanHoi(vb, l.Ma) Then DemViec = DemViec + 1
        End If
    Next
End Function

Private Function DemSai() As Long
    Dim l As clsLoi
    For Each l In loi
        If l.Loai = "sai" Then DemSai = DemSai + 1
    Next
End Function

' Kiểm lại từ đầu rồi vẽ lại kết quả
Private Sub LamMoi()
    TatVe
    Set loi = KiemTraVanBan(vb)
    BatVe
    VeKetQua
End Sub

Private Sub VeKetQua()
    Dim l As clsLoi, sai As Long, viec As Long, k As Object, x As Variant
    sai = DemSai()
    viec = DemViec()
    ban = True
    For Each k In hopKt.Controls
        If Left$(k.Name, 2) = "g_" Then k.BackColor = IIf(HeCua(vb) = "", RGB(255, 255, 255), RGB(213, 218, 226))
    Next
    hopKt.XoaMuc
    For Each l In loi
        hopKt.ThemMuc l.Ten & IIf(l.Vung.Count > 1, " (" & l.Vung.Count & " chỗ)", ""), IIf(l.Loai = "sai", "Sai", "Xem lại"), IIf(l.Loai = "sai", MauSai, MauXem)
        If l.Loai = "xem" Then ToO hopKt, l.O, RGB(226, 165, 32)
    Next
    For Each l In loi
        If l.Loai = "sai" Then ToO hopKt, l.O, MauSai
    Next
    For Each x In daSua
        If Left$(x, 1) = "!" Then hopKt.ThemMuc Mid$(x, 2), "Chưa được", MauSai Else hopKt.ThemMuc x, "Đã sửa", MauDat
    Next
    hopKt.VeDs
    With hopKt
        If sai > 0 Then
            .Controls("tong").Caption = sai & " lỗi định dạng"
        ElseIf loi.Count > 0 Then
            .Controls("tong").Caption = loi.Count & " việc cần xem lại"
        Else
            .Controls("tong").Caption = IIf(HeCua(vb) = "", "Chưa nhận diện", "Đúng thể thức")
        End If
        .Controls("tong").ForeColor = IIf(sai > 0, MauSai, IIf(loi.Count > 0, MauXem, MauDat))
        If HeCua(vb) = "" Then
            .Controls("phu").Caption = "File cũ. Bấm Xử lý hết để tool nhận diện và sửa trọn một lượt."
        ElseIf daSua.Count > 0 Then
            .Controls("phu").Caption = "Đã làm " & daSua.Count & " việc" & IIf(doiChu, ", có đổi chữ nên đọc lại một lượt.", ", chữ không đổi.")
        ElseIf sai > 0 Then
            .Controls("phu").Caption = (loi.Count - sai) & " việc cần bạn xem lại"
        Else
            .Controls("phu").Caption = "Không có lỗi định dạng"
        End If
        If BoDangDung() <> "" Then .Controls("phu").Caption = .Controls("phu").Caption & vbCrLf & "Bộ chuẩn: " & BoDangDung()
        .DatNut "het", IIf(HeCua(vb) = "" Or sai + viec > 0, "Xử lý hết", IIf(nghi > 0, "Xem " & nghi & " chữ nghi sai chính tả", IIf(nghi = 0, "Kiểm trước khi gửi", "Soát chính tả"))), True
        .DatNut "hoan", "", soHoan > 0
    End With
    ban = False
    ChiTiet
    hopKt.Repaint
End Sub

Private Function DangChon() As clsLoi
    Dim i As Long
    i = hopKt.MucChon
    If i > 0 And i <= loi.Count Then Set DangChon = loi(i)
End Function

Private Sub ChiTiet()
    Dim l As clsLoi, s As String, moi As String
    Set l = DangChon()
    If l Is Nothing Then
        s = "Tool không kiểm được thẩm quyền ký, căn cứ pháp lý và nội dung. Phần này bạn tự đọc lại."
    Else
        s = "Đang là: " & l.Dang & vbCrLf & IIf(l.Loai = "sai", "Quy định: ", "Việc cần: ") & l.Dung
        If l.Loai = "xem" And l.Ma <> "ke" Then
            moi = ChuDung(HeCua(vb), l.Ma, Loi1(l.Vung(1)))
            If moi <> "" Then s = s & vbCrLf & "Bấm sửa sẽ thành: " & IIf(Len(moi) > 60, "..." & Right$(moi, 50), moi)
        End If
    End If
    hopKt.Controls("ct").Caption = s
    If l Is Nothing Then
        hopKt.DatNut "mot", "", False
        hopKt.DatNut "tiep", "", False
    Else
        hopKt.DatNut "mot", "", CoTheSua(HeCua(vb), l)
        hopKt.DatNut "tiep", "", l.Vung.Count > 1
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

Private Sub SuaTu(chonSua As Collection, ByVal loai As String)
    Dim l As clsLoi, lyDo As String, sua As New Collection, con As New Collection
    If vb.ProtectionType <> wdNoProtection Then
        Bao "Văn bản đang bị khóa chỉnh sửa. Vào tab Xem lại, bấm Hạn chế chỉnh sửa để mở khóa rồi thử lại."
        Exit Sub
    End If
    For Each l In chonSua
        If l.Loai = loai Then
            If CoTheSua(HeCua(vb), l) Then sua.Add l
        End If
    Next
    If sua.Count = 0 Then Exit Sub
    DangChay hopKt, "Đang sửa..."
    TatVe
    soHoan = IIf(loai = "sai", 1, 0)
    If loai = "sai" Then
        lyDo = SuaLoi(vb, sua)
    Else
        lyDo = SuaTruoc(sua)
        If soHoan = 0 And lyDo = "" Then
            lyDo = SuaViec(vb, HeCua(vb), sua)
            soHoan = 1
        End If
        If lyDo = "" Then doiChu = True
    End If
    Set loi = KiemTraVanBan(vb)
    BatVe
    If lyDo <> "" Then
        VeKetQua
        Bao lyDo
        Exit Sub
    End If
    ' Chỉ ghi "Đã sửa" khi kiểm lại không còn thấy lỗi đó
    For Each l In sua
        If Not CoMuc(loi, l.Ma & "|" & l.Ten) Then daSua.Add l.Ten
    Next
    chuSauSua = TatCaChu(vb)
    VeKetQua
    Application.StatusBar = IIf(loai = "sai", "Đã sửa định dạng, chữ không đổi.", "Đã sửa.") & " Bấm Ctrl+Z để hoàn tác."
End Sub

' Chạy trọn quy trình rồi hiện việc đã làm và việc còn lại
Private Sub ChayXuLy()
    Dim truoc As String
    If BiKhoa(vb) Then Exit Sub
    If vb.TrackRevisions Or vb.Revisions.Count > 0 Then
        If Hoi("Văn bản đang theo dõi sửa đổi. Tool cần chấp nhận hết các sửa đổi rồi mới xử lý được. Ghi chú bên lề giữ nguyên.", "Chấp nhận hết", "", "Thôi") <> "n1" Then
            LamMoi
            Exit Sub
        End If
    End If
    Set daSua = New Collection
    soHoan = 0
    truoc = TatCaChu(vb)
    DangChay hopKt, "Đang xử lý..."
    TatVe
    Set loi = XuLyHet(vb, DocTuDien(), daSua, soHoan)
    nghi = SoatVanBan(vb, DocTuDien()).Count
    BatVe
    chuSauSua = TatCaChu(vb)
    doiChu = (chuSauSua <> truoc)
    VeKetQua
    Application.StatusBar = "Đã xử lý xong. Nút Hoàn tác trong hộp trả văn bản về như trước khi bấm."
End Sub

' Cho người dùng thấy đang tới bước nào
Public Sub BaoBuoc(ByVal s As String)
    Application.StatusBar = IIf(s = "", " ", "ND30: " & s)
    If hopKt Is Nothing Or s = "" Then Exit Sub
    hopKt.DatNut "het", s, False
    hopKt.Repaint
End Sub

' Phông cũ và số tự động phải đổi trước, rồi nhận diện lại, xong mới kiểm được các mục khác.
' soHoan đếm số lệnh đã chạy để nút Hoàn tác lùi đủ.
Private Function SuaTruoc(sua As Collection) As String
    Dim l As clsLoi, phong As Boolean, so As Boolean, n As Long
    For Each l In sua
        If l.Ma = "phong_cu" Then phong = True
        If l.Ma = "tu_dong" Then so = True
    Next
    If phong Then SuaTruoc = ChuyenPhong(vb, n)
    If n > 0 And SuaTruoc = "" Then soHoan = soHoan + 1
    n = 0
    If so And SuaTruoc = "" Then SuaTruoc = DoiSoTuDong(vb, n)
    If n > 0 And SuaTruoc = "" Then soHoan = soHoan + 1
    If soHoan = 0 Or SuaTruoc <> "" Then Exit Function
    n = 0
    SuaTruoc = NhanDienVanBan(vb, n)
    If n > 0 And SuaTruoc = "" Then soHoan = soHoan + 1
End Function

Private Sub SuKienKiem(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim mot As New Collection, i As Long
    If ten = "huy" Then
        f.Hide
        Exit Sub
    End If
    If Not ConMo(vb) Then
        f.Hide
        Bao "Văn bản này đã đóng. Mở lại rồi bấm Kiểm tra."
        Exit Sub
    End If
    If Left$(ten, 2) = "g_" Then      ' bấm ô trên tờ giấy: chọn lỗi đầu tiên của ô đó
        For i = 1 To loi.Count
            If "g_" & loi(i).O = ten Then
                f.ChonMuc i
                Exit For
            End If
        Next
        If i > loi.Count Then Exit Sub
        ten = "loi"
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
                SuaTu mot, DangChon().Loai
            End If
        Case "het"
            If HeCua(vb) = "" Or DemSai() + DemViec() > 0 Then
                ChayXuLy
            ElseIf nghi = 0 Then
                vb.Activate
                MoCongCu "soat_gui"
            Else
                f.Hide
                vb.Activate
                MoChinhTa False
            End If
        Case "lai"
            Set daSua = New Collection
            doiChu = False
            soHoan = 0
            DangChay f, "Đang kiểm tra..."
            LamMoi
        Case "hoan"
            If TatCaChu(vb) = chuSauSua Then
                vb.Undo IIf(soHoan > 0, soHoan, 1)
                Set daSua = New Collection
                soHoan = 0
                nghi = -1
                doiChu = False
                LamMoi
            Else
                Bao "Bạn đã gõ thêm sau khi sửa. Bấm Ctrl+Z trong Word để lùi từng bước."
            End If
    End Select
End Sub

' ---------- File cũ ----------
Public Function BiKhoa(doc As Document) As Boolean
    BiKhoa = doc.ProtectionType <> wdNoProtection
    If BiKhoa Then Bao "Văn bản đang bị khóa chỉnh sửa. Vào tab Xem lại, bấm Hạn chế chỉnh sửa để mở khóa rồi thử lại."
End Function

Private Function ChayNhanDien(doc As Document) As Boolean
    Dim n As Long, lyDo As String
    Dim p As Paragraph
    If BiKhoa(doc) Then Exit Function
    For Each p In doc.Paragraphs
        If KieuPhong(p.Range.Font.Name) <> "" Then
            Bao "Văn bản gõ bằng phông cũ nên tool chưa đọc được chữ. Bấm Xử lý văn bản để tool tự chuyển."
            Exit Function
        End If
    Next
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

Public Sub ChuyenPhongRoiBao()
    Dim n As Long, lyDo As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    lyDo = ChuyenPhong(ActiveDocument, n)
    If lyDo = "" Then lyDo = IIf(n = 0, "Không có chữ nào gõ bằng phông cũ hay bị vỡ.", "Đã chuyển " & n & " đoạn sang Times New Roman. Đọc lại một lượt trước khi lưu. Ctrl+Z một lần để hoàn tác.")
    Bao lyDo
End Sub

Public Sub DoiSoRoiBao()
    Dim n As Long, lyDo As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    lyDo = DoiSoTuDong(ActiveDocument, n)
    If lyDo = "" Then lyDo = IIf(n = 0, "Không có đoạn nào đánh số tự động.", "Đã đổi " & n & " số thành chữ gõ tay. Bấm Nhận diện để gắn loại. Ctrl+Z một lần để hoàn tác.")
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
    Dim r As Range, sau As Range, s As String, dong As Boolean, chu As String
    If BiKhoa(ActiveDocument) Then Exit Sub
    Set r = Selection.Range
    s = Replace(Replace(r.Text, vbCr, ""), ChrW(160), " ")
    If r.End > r.Start And Right$(r.Text, 1) = vbCr Then r.MoveEnd wdCharacter, -1
    dong = InStr(1, s, "đồng", vbBinaryCompare) > 0
    chu = DocSo(Replace(s, "đồng", ""))
    If chu = "" Then
        Bao "Bôi đen một số nguyên, ví dụ 1.250.000 hoặc 1.250.000 đồng, rồi bấm lại."
    Else
        ' chỉ bôi đen con số mà ngay sau là "đồng" thì lấy cả chữ đồng
        Set sau = ActiveDocument.Range(r.End, r.End)
        sau.MoveEnd wdCharacter, 8
        If Not dong And Left$(sau.Text, 5) = " đồng" And Left$(sau.Text, 8) <> " đồng ch" Then
            r.MoveEnd wdCharacter, 5
            dong = True
        End If
        r.InsertAfter " (Bằng chữ: " & chu & IIf(dong, " đồng", "") & ")"
    End If
End Sub

' ---------- Soát chính tả ----------
Public Function DocTuDien() As String
    DocTuDien = V(GetSetting("ND30-AddIn", "CHINHTA", "tu_dien", ""))
End Function

Private Sub GhiTuDien(ByVal s As String)
    SaveSetting "ND30-AddIn", "CHINHTA", "tu_dien", MaHoa(s)
End Sub

' suaLuon: sửa ngay mọi chữ có gợi ý chắc, rồi hiện những chữ đã sửa
Public Sub MoChinhTa(ByVal suaLuon As Boolean)
    Dim c As Object, y As Double, so As Long
    If Not hopCt Is Nothing Then
        hopCt.Thao
        Unload hopCt
        Set hopCt = Nothing
    End If
    Set vbCt = ActiveDocument
    boQuaCt = "|"
    Set lanCt = New Collection
    Set chuCt = New Collection
    Set hopCt = New frmHop
    With hopCt
        .Tag = "chinhta"
        so = SoHangVua(312)
        .DatKho 300, 312 + so * 26
        Set c = .Them("Label", "tong", 12, 10, 276, 24)
        c.Font.Size = 15
        c.Font.Bold = True
        Set c = .Them("Label", "phu", 12, 35, 276, 14)
        c.ForeColor = MauPhu
        c.Font.Size = 8.25
        y = .DungDs(12, 56, 276, so)
        TheNen hopCt, "nen", 12, y, 276, 50
        .Them "Label", "cau", 20, y + 5, 260, 44
        .Them "Label", "n_thay", 12, y + 55, 276, 14, "Sửa thành"
        .Them "TextBox", "thay", 12, y + 70, 276, 21
        .Nut "mot", 12, y + 98, 134, 24, "Sửa chỗ này"
        .Nut "moi", 154, y + 98, 134, 24, "Sửa mọi chỗ"
        .Nut "tiep", 12, y + 127, 134, 24, "Tới chỗ tiếp theo"
        .Nut "bo", 154, y + 127, 134, 24, "Bỏ qua chữ này"
        .Nut "het", 12, y + 159, 276, 30, "Xong", "chinh"
        .Nut "hoan", 12, y + 195, 58, 22, "Hoàn tác", "chu"
        .Nut "them", 72, y + 195, 98, 22, "Thêm vào từ điển", "chu"
        .Nut "td", 172, y + 195, 54, 22, "Từ điển", "chu"
        .Nut "lai", 228, y + 195, 60, 22, "Soát lại", "chu"
        DatBen hopCt
    End With
    NutEsc hopCt
    SoatLai
    If suaLuon Then SuaHetCt
    hopCt.Mo vbModeless
End Sub

Private Sub SoatLai()
    TatVe
    Set loiCt = SoatVanBan(vbCt, "|" & DocTuDien() & boQuaCt)
    BatVe
    LietKeCt 1
    hopCt.Repaint
End Sub

' Số chữ sai có gợi ý chắc, tức là bấm một lần sửa được hết
Private Function DemChac() As Long
    Dim l As clsLoi
    For Each l In loiCt
        If l.Dung <> "" Then DemChac = DemChac + 1
    Next
End Function

Private Sub LietKeCt(ByVal chon As Long)
    Dim l As clsLoi, i As Long, x As Variant, n As Long, da As Long
    For i = loiCt.Count To 1 Step -1
        If loiCt(i).Vung.Count = 0 Then loiCt.Remove i
    Next
    hopCt.XoaMuc
    For Each l In loiCt
        hopCt.ThemMuc l.Ten & IIf(l.Dung = "", "", " " & ChrW(&H2192) & " " & l.Dung), IIf(l.Dung = "", "Xem lại", l.Vung.Count & " chỗ"), IIf(l.Dung = "", MauXem, MauSai)
    Next
    For i = lanCt.Count To 1 Step -1
        For Each x In Split(lanCt(i), vbLf)
            hopCt.ThemMuc x, "Đã sửa", MauDat
            da = da + 1
        Next
    Next
    hopCt.VeDs
    n = DemChac()
    If loiCt.Count > 0 Then
        hopCt.Controls("tong").Caption = loiCt.Count & " chữ nghi sai"
    Else
        hopCt.Controls("tong").Caption = IIf(da > 0, "Đã sửa " & da & " chữ", "Không thấy chữ nghi sai")
    End If
    hopCt.Controls("tong").ForeColor = IIf(loiCt.Count > 0, MauSai, MauDat)
    hopCt.Controls("phu").Caption = IIf(da > 0 And loiCt.Count > 0, "Đã sửa " & da & " chữ. Chữ còn lại bạn gõ chữ đúng hoặc bỏ qua.", _
        "Chữ đúng luật nhưng dùng sai nghĩa thì tool không thấy, bạn tự đọc lại.")
    hopCt.DatNut "het", IIf(n > 0, "Sửa hết " & n & " chữ", "Xong"), True
    hopCt.DatNut "hoan", "", lanCt.Count > 0
    If chon > loiCt.Count Then chon = loiCt.Count
    If chon > 0 Then hopCt.ChonMuc chon
    thuCt = 1
    HienCt
End Sub

Private Function DangChonCt() As clsLoi
    Dim i As Long
    i = hopCt.MucChon
    If i > 0 And i <= loiCt.Count Then Set DangChonCt = loiCt(i)
End Function

Private Sub HienCt()
    Dim l As clsLoi, co As Boolean, nhieu As Boolean, r As Range, s As String, i As Long
    Set l = DangChonCt()
    co = Not l Is Nothing
    If co Then nhieu = l.Vung.Count > 1
    ban = True
    hopCt.DatNut "mot", "", co
    hopCt.DatNut "bo", "", co
    hopCt.DatNut "tiep", "", nhieu
    hopCt.DatNut "moi", "Sửa mọi chỗ", nhieu
    hopCt.Controls("thay").Enabled = co
    If co Then
        hopCt.DatNut "them", "", InStr(l.Ten, " ") = 0 And InStr(l.Ten, ",") = 0 And InStr(l.Ten, ";") = 0
        If nhieu Then hopCt.DatNut "moi", "Sửa cả " & l.Vung.Count & " chỗ", True
        If thuCt > l.Vung.Count Then thuCt = 1
        Set r = l.Vung(thuCt)
        ' Câu chứa chữ đó, cắt ngắn quanh chỗ sai
        s = Replace(Replace(r.Paragraphs(1).Range.Text, vbCr, ""), Chr$(7), "")
        i = InStr(1, s, l.Ten, vbBinaryCompare)
        If i > 45 Then s = "…" & Mid$(s, i - 40)
        If Len(s) > 120 Then s = Left$(s, 120) & "…"
        hopCt.Controls("cau").Caption = s
        hopCt.Controls("thay").Text = IIf(l.Dung = "", l.Ten, l.Dung)
        hopCt.Controls("n_thay").Caption = IIf(l.Dung = "", "Chưa có gợi ý, bạn gõ chữ đúng", "Sửa thành")
        vbCt.Activate
        r.Select
        ActiveWindow.ScrollIntoView r, True
    Else
        hopCt.DatNut "them", "", False
        hopCt.Controls("cau").Caption = ""
        hopCt.Controls("thay").Text = ""
        hopCt.Controls("n_thay").Caption = "Sửa thành"
    End If
    ban = False
End Sub

' Ghi lại lần vừa sửa để hiện "Đã sửa" và hoàn tác được
Private Sub GhiLan(ByVal cacChu As String)
    lanCt.Add cacChu
    chuCt.Add TatCaChu(vbCt)
End Sub

Private Sub SuaCt(ByVal cho As Long)
    Dim l As clsLoi, moi As String, n As Long, lyDo As String, i As Long
    Set l = DangChonCt()
    If l Is Nothing Then Exit Sub
    If BiKhoa(vbCt) Then Exit Sub
    moi = Trim$(hopCt.Controls("thay").Text)
    If moi = "" Or moi = l.Ten Then
        Bao "Gõ chữ đúng vào ô Sửa thành rồi bấm lại. Nếu chữ này đã đúng thì bấm Bỏ qua chữ này."
        Exit Sub
    End If
    i = hopCt.MucChon
    lyDo = ThayChu(vbCt, l, moi, cho, n)
    If lyDo <> "" Then
        SoatLai
        Bao lyDo
        Exit Sub
    End If
    If n > 0 Then GhiLan l.Ten & " " & ChrW(&H2192) & " " & moi
    LietKeCt i
    Application.StatusBar = "Đã sửa " & n & " chỗ. Ctrl+Z để hoàn tác."
    If n = 0 Then Bao "Chỗ này đã thay đổi từ lúc soát nên không sửa. Bấm Soát lại."
End Sub

Private Sub SuaHetCt()
    Dim lyDo As String, da As String
    If DemChac() = 0 Then Exit Sub
    If BiKhoa(vbCt) Then Exit Sub
    DangChay hopCt, "Đang sửa..."
    lyDo = SuaHetChu(vbCt, loiCt, "|" & DocTuDien() & boQuaCt, da)
    If lyDo = "" And da <> "" Then GhiLan da
    SoatLai
    If lyDo <> "" Then
        Bao lyDo
    ElseIf da = "" Then
        Bao "Văn bản đã thay đổi từ lúc soát nên chưa sửa. Danh sách vừa được soát lại, bạn bấm lần nữa."
    Else
        Application.StatusBar = "Đã sửa " & (UBound(Split(da, vbLf)) + 1) & " chữ. Ctrl+Z một lần để hoàn tác."
    End If
End Sub

Private Sub SuKienCt(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim l As clsLoi, s As String
    If ten = "huy" Then
        f.Hide
        Exit Sub
    End If
    If Not ConMo(vbCt) Then
        f.Hide
        Bao "Văn bản này đã đóng. Mở lại rồi bấm Soát chính tả."
        Exit Sub
    End If
    Set l = DangChonCt()
    Select Case ten
        Case "loi"
            thuCt = 1
            HienCt
        Case "tiep"
            thuCt = thuCt + 1
            HienCt
        Case "mot": SuaCt thuCt
        Case "moi": SuaCt 0
        Case "het"
            If DemChac() > 0 Then SuaHetCt Else f.Hide
        Case "lai"
            Set lanCt = New Collection
            Set chuCt = New Collection
            DangChay f, "Đang soát..."
            SoatLai
        Case "hoan"
            If lanCt.Count = 0 Then Exit Sub
            If TatCaChu(vbCt) = chuCt(chuCt.Count) Then
                vbCt.Undo 1
                lanCt.Remove lanCt.Count
                chuCt.Remove chuCt.Count
                SoatLai
            Else
                Bao "Bạn đã gõ thêm sau khi sửa. Bấm Ctrl+Z trong Word để lùi từng bước."
            End If
        Case "td"
            If SuaTuDien() Then SoatLai
        Case "bo", "them"
            If l Is Nothing Then Exit Sub
            If ten = "them" Then
                s = DocTuDien()
                GhiTuDien IIf(s = "", "", s & "|") & LCase$(l.Ten)
            End If
            boQuaCt = boQuaCt & LCase$(l.Ten) & "|"
            Do While l.Vung.Count > 0
                l.Vung.Remove 1
            Loop
            LietKeCt f.MucChon
    End Select
End Sub

' Xem và sửa các chữ người dùng đã cho là đúng
Private Function SuaTuDien() As Boolean
    Dim f As New frmHop, c As Object, x As Variant, s As String
    f.Tag = "tudien"
    f.DatKho 260, 250
    f.Them "Label", "n", 12, 10, 236, 28, "Các chữ bạn đã cho là đúng, mỗi dòng một chữ. Xóa dòng nào thì tool báo lại chữ đó."
    Set c = f.Them("TextBox", "ds", 12, 44, 236, 164)
    c.MultiLine = True
    c.EnterKeyBehavior = True
    c.ScrollBars = 2
    c.Text = Replace(DocTuDien(), "|", vbCrLf)
    f.Nut "luu", 92, 215, 76, 26, "Lưu", "chinh"
    f.Nut "thoi", 176, 215, 72, 26, "Hủy"
    NutEsc f
    luuTd = False
    f.Mo
    If luuTd Then
        For Each x In Split(Replace(f.Controls("ds").Text, vbLf, ""), vbCr)
            If Trim$(x) <> "" Then s = s & IIf(s = "", "", "|") & LCase$(Trim$(x))
        Next
        GhiTuDien s
    End If
    f.Thao
    Unload f
    SuaTuDien = luuTd
End Function

' ---------- Hộp công cụ ----------
' chaySan: mã công cụ chạy ngay khi mở, để trống thì chỉ mở hộp
Public Sub MoCongCu(Optional ByVal chaySan As String = "")
    Dim c As Object, y As Double, x As Variant, m() As String, i As Long
    If hopCc Is Nothing Then
        Set hopCc = New frmHop
        With hopCc
            .Tag = "congcu"
            .DatKho 300, 432
            Set c = .Them("Label", "tong", 12, 10, 276, 24, "Hộp công cụ")
            c.Font.Size = 15
            c.Font.Bold = True
            .Nut "n_chu", 12, 40, 44, 24, "Chữ"
            .Nut "n_bang", 60, 40, 64, 24, "Bảng, ảnh"
            .Nut "n_trang", 128, 40, 48, 24, "Trang"
            .Nut "n_cu", 180, 40, 48, 24, "File cũ"
            .Nut "n_xong", 232, 40, 56, 24, "Hoàn tất"
            y = .DungDs(12, 72, 276, 7) - 16
            TheNen hopCc, "nen", 12, y, 276, 78
            .Them "Label", "ct", 20, y + 6, 260, 68
            .Nut "het", 12, y + 86, 276, 30, "Làm ngay", "chinh"
            .Nut "hoan", 12, y + 122, 80, 22, "Hoàn tác", "chu"
            .Controls("trang").Visible = False
            DatBen hopCc
        End With
        NutEsc hopCc
        nhomCc = "chu"
    End If
    If chaySan <> "" Then
        For Each x In Split(DsCongCu(), vbLf)
            If Split(x, "|")(0) = chaySan Then nhomCc = Split(x, "|")(1)
        Next
    End If
    LietKeCc
    If chaySan <> "" Then
        For i = 1 To dsCc.Count
            If Split(dsCc(i), "|")(0) = chaySan Then hopCc.ChonMuc i
        Next
        ChayCc
    End If
    hopCc.Mo vbModeless
End Sub

Private Sub LietKeCc()
    Dim x As Variant, m() As String
    Set dsCc = New Collection
    hopCc.XoaMuc
    For Each x In Split(DsCongCu(), vbLf)
        m = Split(x, "|")
        If m(1) = nhomCc Then
            dsCc.Add x
            hopCc.ThemMuc m(2), IIf(m(3) = "1", "Bôi đen", ""), MauXem, m(5)
        End If
    Next
    hopCc.VeDs
    For Each x In Array("chu", "bang", "trang", "cu", "xong")
        hopCc.KieuNut "n_" & x, IIf(x = nhomCc, "chinh", "phu")
    Next
    hopCc.ChonMuc 1
    HienCc
End Sub

Private Sub HienCc()
    hopCc.Controls("ct").ForeColor = RGB(27, 36, 48)
    hopCc.Controls("ct").Caption = Split(dsCc(hopCc.MucChon), "|")(4)
    hopCc.DatNut "het", "Làm ngay", True
    hopCc.DatNut "hoan", "", Not vbCc Is Nothing
End Sub

Private Sub ChayCc()
    Dim ma As String, kq As String, doi As Boolean, doc As Document, truoc As String
    If Documents.Count = 0 Then
        kq = "Chưa mở văn bản nào."
    Else
        Set doc = ActiveDocument
        ma = Split(dsCc(hopCc.MucChon), "|")(0)
        gomBao = True
        loiGom = ""
        If ma <> "soat_gui" And ma <> "pdf" Then
            If BiKhoa(doc) Then ma = ""
        End If
        DangChay hopCc, "Đang làm..."
        Select Case ma
            Case "": kq = ""
            Case "so", "phong", "sotd", "noi", "don"
                truoc = TatCaChu(doc)
                Select Case ma
                    Case "so": ChenSoBangChu
                    Case "phong": ChuyenPhongRoiBao
                    Case "sotd": DoiSoRoiBao
                    Case "noi": NoiDongChon
                    Case "don": DonRoiBao
                End Select
                doi = TatCaChu(doc) <> truoc
                If loiGom = "" Then kq = "Đã làm xong."
            Case Else: kq = ChayCongCu(doc, ma, doi)
        End Select
        gomBao = False
        If loiGom <> "" Then kq = loiGom
        If doi Then
            Set vbCc = doc
            chuCc = TatCaChu(doc)
        End If
    End If
    HienCc
    hopCc.Controls("ct").ForeColor = IIf(doi, MauDat, MauXem)
    hopCc.Controls("ct").Caption = kq & IIf(doi And InStr(1, kq, "Ctrl+Z", vbBinaryCompare) = 0, " Ctrl+Z một lần để hoàn tác.", "")
    hopCc.Repaint
    If dangThu Then thuGhi = thuGhi & IIf(doi, "", ma & ": " & kq & vbLf)
End Sub

Private Sub SuKienCc(f As frmHop, ByVal ten As String)
    Select Case ten
        Case "huy": f.Hide
        Case "loi": HienCc
        Case "n_chu", "n_bang", "n_trang", "n_cu", "n_xong"
            nhomCc = Mid$(ten, 3)
            LietKeCc
        Case "het": ChayCc
        Case "hoan"
            If vbCc Is Nothing Then Exit Sub
            If Not ConMo(vbCc) Then
                Set vbCc = Nothing
                HienCc
            ElseIf TatCaChu(vbCc) = chuCc Then
                vbCc.Undo 1
                Set vbCc = Nothing
                HienCc
                f.Controls("ct").Caption = "Đã trả lại như trước."
            Else
                Bao "Bạn đã gõ thêm sau khi sửa. Bấm Ctrl+Z trong Word để lùi từng bước."
            End If
    End Select
End Sub

' ---------- Dùng cho nút Tự kiểm ----------
Public Sub DongHop()
    DongLuuMau
    DongDoan
    If Not hopKt Is Nothing Then
        hopKt.Thao
        Unload hopKt
        Set hopKt = Nothing
    End If
    If Not hopCt Is Nothing Then
        hopCt.Thao
        Unload hopCt
        Set hopCt = Nothing
    End If
    If Not hopCc Is Nothing Then
        hopCc.Thao
        Unload hopCc
        Set hopCc = Nothing
        Set vbCc = Nothing
    End If
End Sub

' Bấm thử các nút của một hộp đã dựng xong. Không bấm Lưu và Thêm vào từ điển vì hai nút đó ghi vào máy.
Public Sub ThuHop(f As frmHop)
    Dim c As Object, i As Long, x As Variant, cu As String
    Select Case f.Tag
        Case "luumau", "mau", "dienmau", "hoi", "doan": ThuHopMau f
        Case "bochuan", "luat", "xuatkhung": ThuHopBo f
        Case "bia": ThuHopBia f
        Case "thumuc", "sosanh": SuKien f, "het", "bam"
        Case "bao": thuGhi = thuGhi & f.Controls("chu").Caption & vbLf
        Case "tao"
            f.Controls("tim").Text = "quyết định"
            SuKienTao f, "tim", "doi"
            Set c = f.Controls("loai")
            For i = 0 To c.ListCount - 1
                c.ListIndex = i
                SuKienTao f, "loai", "chon"
            Next
            f.Controls("soan").Text = "VP"
            SuKienTao f, "soan", "doi"
            SuKienTao f, "soan", "vao"
            SuKienTao f, "trich", "vao"
        Case "donvi"
            SuKienDonVi f, "he1", "bam"
            SuKienDonVi f, "he0", "bam"
        Case "kiem"
            If DemSai() = 0 Then Err.Raise 1000, , "không thấy lỗi cài sẵn"
            ThuChuot f
            For Each x In Array("hang1", "tiep", "g_than", "mot")
                SuKien f, x, "bam"
            Next
            If DemViec() = 0 Then Err.Raise 1000, , "không thấy mục cần xem nào sửa được"
            cu = TatCaChu(vb)
            i = DemSai()
            SuKienKiem f, "het", "bam"
            If InStr(1, TatCaChu(vb), "1. Gửi kèm", vbBinaryCompare) = 0 Then Err.Raise 1000, , "chưa đổi số tự động: " & Right$(vb.Content.Text, 40)
            If DemSai() + DemViec() > 0 Then Err.Raise 1000, , "xử lý xong vẫn còn " & DemSai() & " lỗi, " & DemViec() & " việc"
            SuKienKiem f, "hoan", "bam"
            If TatCaChu(vb) <> cu Or DemSai() <> i Then Err.Raise 1000, , "nút Hoàn tác chưa trả lại: còn " & DemSai() & " lỗi, trước đó " & i
            SuKienKiem f, "het", "bam"
            SuKienKiem f, "lai", "bam"
        Case "congcu"
            For Each x In Array("n_bang", "n_trang", "n_cu", "n_xong", "n_chu")
                SuKien f, x, "bam"
                For i = 1 To dsCc.Count
                    SuKien f, "hang" & i, "bam"
                    If f.Controls("ct").Caption <> Split(dsCc(i), "|")(4) Then Err.Raise 1000, , "ghi chú công cụ không khớp"
                Next
            Next
            cu = TatCaChu(ActiveDocument)
            SuKien f, "hang2", "bam"
            SuKien f, "het", "bam"
            If TatCaChu(ActiveDocument) = cu Then Err.Raise 1000, , "bấm Làm ngay không có tác dụng" & ": " & f.Controls("ct").Caption
            SuKien f, "hoan", "bam"
            If TatCaChu(ActiveDocument) <> cu Then Err.Raise 1000, , "nút Hoàn tác của hộp công cụ chưa trả lại"
        Case "chinhta"
            If loiCt.Count <> 2 Then Err.Raise 1000, , "thấy " & loiCt.Count & " chữ nghi sai, đúng ra là 2"
            ThuChuot f
            cu = vbCt.Content.Text
            For Each x In Array("hang1", "tiep", "mot", "moi", "het")
                SuKien f, x, "bam"
            Next
            If vbCt.Content.Text <> "Các ngành, các cấp trong ngành phối hợp thực hiện việc này." & vbCr Then Err.Raise 1000, , "sửa hết ra: " & vbCt.Content.Text
            Do While lanCt.Count > 0
                i = lanCt.Count
                SuKien f, "hoan", "bam"
                If lanCt.Count = i Then Exit Do
            Loop
            If vbCt.Content.Text <> cu Then Err.Raise 1000, , "hoàn tác chưa trả lại: " & vbCt.Content.Text
            For Each x In Array("het", "td", "lai", "bo")
                SuKien f, x, "bam"
            Next
            If lanCt.Count > 0 Or loiCt.Count > 0 Then Err.Raise 1000, , "sửa một lượt chưa hết"
    End Select
End Sub

' Rê, nhấn, chuyển phím qua mọi phần của danh sách và nút, rồi thử phím mũi tên và đổi trang
Private Sub ThuChuot(f As frmHop)
    Dim x As Variant
    For Each x In Array("hang1", "mot", "het", "hoan", "hang2", "")
        f.Luot x
        f.NhanXuong x
    Next
    For Each x In Array("mot", "loi", "")
        f.VaoO x
    Next
    f.ChonMuc 1
    SuKien f, "loi", "xuong"
    If f.MucChon <> 2 Then Err.Raise 1000, , "phím mũi tên không đổi hàng"
    SuKien f, "loi", "len"
    If f.MucChon <> 1 Then Err.Raise 1000, , "phím mũi tên không đổi hàng"
    SuKien f, "sau", "bam"
    SuKien f, "truoc", "bam"
End Sub
