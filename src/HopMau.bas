Option Explicit
' Các hộp của "Mẫu của tôi": lưu thành mẫu, danh sách mẫu, điền ô. Phần làm việc với file nằm ở MauRieng.
Private Const SO_O As Long = 8         ' số ô hiện trên một trang của hộp điền
Private hopLm As frmHop
Private vbLm As Document
Private oLm As Collection              ' mỗi mục là Array(tên ô, Collection các Range)
Private dsM As Collection
Private viecM As String
Private tenO As Collection
Private gtO() As String
Private trangO As Long
Private traLoi As String
Private idDien As String
Private hopDo As frmHop
Private dsD As Collection

' ---------- Hỏi ----------
' Trả về "n1", "n2" hoặc "n3"; đóng hộp tính là n3
Private Function Hoi(ByVal s As String, ByVal n1 As String, ByVal n2 As String, ByVal n3 As String) As String
    Dim f As New frmHop
    f.Tag = "hoi"
    f.DatKho 360, 138
    f.Them "Label", "chu", 18, 18, 324, 72, s
    f.Nut "n1", 18, 98, 104, 26, n1, "chinh"
    If n2 <> "" Then f.Nut "n2", 130, 98, 104, 26, n2
    f.Nut "n3", 242, 98, 100, 26, n3
    NutEsc f
    traLoi = "n3"
    f.Mo
    f.Thao
    Unload f
    Hoi = traLoi
End Function

' ---------- Lưu thành mẫu ----------
Public Sub DongLuuMau()
    If hopLm Is Nothing Then Exit Sub
    hopLm.Thao
    Unload hopLm
    Set hopLm = Nothing
    Set oLm = Nothing
    Set vbLm = Nothing
End Sub

Public Sub MoLuuMau()
    Dim c As Object, y As Double, so As Long, x As Variant, ten As String, i As Long
    DongLuuMau
    Set vbLm = ActiveDocument
    Set oLm = New Collection
    For Each x In CacCho(vbLm)           ' đang mở chính file mẫu để sửa: lấy lại các ô đã có
        GopO CStr(x(0)), x(1)
    Next
    ten = DocBien(vbLm, "ND30_mau_ten")
    If ten = "" Then
        ten = vbLm.Name
        i = InStrRev(ten, ".")
        If i > 1 Then ten = Left$(ten, i - 1)
    End If
    so = SoHangVua(330)
    Set hopLm = New frmHop
    With hopLm
        .Tag = "luumau"
        .DatKho 300, 322 + so * 26
        Set c = .Them("Label", "tong", 12, 10, 276, 24, "Lưu thành mẫu")
        c.Font.Size = 15
        c.Font.Bold = True
        .Them "Label", "n_ten", 12, 40, 180, 14, "Tên mẫu"
        .Them "TextBox", "ten", 12, 55, 180, 21, ten
        .Them "Label", "n_nhom", 200, 40, 88, 14, "Nhóm"
        .Them "TextBox", "nhom", 200, 55, 88, 21, DocBien(vbLm, "ND30_mau_nhom")
        .Them "Label", "n_o", 12, 84, 276, 28, "Bôi đen chữ hay thay đổi trong văn bản, đặt tên cho ô rồi bấm Thêm ô"
        .Them "TextBox", "o", 12, 114, 192, 21
        .Nut "them", 212, 112, 76, 25, "Thêm ô"
        y = .DungDs(12, 146, 276, so)
        TheNen hopLm, "nen", 12, y, 276, 80
        .Them "Label", "ct", 20, y + 5, 260, 73
        .Nut "het", 12, y + 88, 276, 30, "Lưu mẫu", "chinh"
        .Nut "bo", 12, y + 123, 100, 22, "Bỏ ô đang chọn", "chu"
        DatBen hopLm
    End With
    NutEsc hopLm
    VeLm "Chữ không chọn thành ô sẽ nằm nguyên trong mẫu. Xem lại tên người, số tiền trước khi lưu. Mẫu không giữ ghi chú (comment). Văn bản đang mở không bị đổi."
    hopLm.Mo vbModeless
End Sub

Private Sub VeLm(ByVal chu As String, Optional ByVal chonTen As String = "")
    Dim x As Variant, i As Long, n As Long
    i = hopLm.MucChon
    hopLm.XoaMuc
    For Each x In oLm
        hopLm.ThemMuc x(0), x(1).Count & " chỗ", MauPhu()
        n = n + 1
        If x(0) = chonTen Then i = n
    Next
    hopLm.VeDs
    If i > oLm.Count Then i = oLm.Count
    If i = 0 And oLm.Count > 0 Then i = 1
    hopLm.ChonMuc i
    hopLm.DatNut "bo", "", oLm.Count > 0
    hopLm.Controls("ct").Caption = chu
End Sub

Private Sub GopO(ByVal ten As String, ByVal r As Range)
    Dim x As Variant, moi As New Collection
    For Each x In oLm
        If x(0) = ten Then
            x(1).Add r
            Exit Sub
        End If
    Next
    moi.Add r
    oLm.Add Array(ten, moi)
End Sub

Private Function DaChon(r As Range) As Boolean
    Dim x As Variant, t As Variant
    For Each x In oLm
        For Each t In x(1)
            If r.Start < t.End And r.End > t.Start Then DaChon = True
        Next
    Next
End Function

' "Họ và tên: |Nguyễn Văn A|" gợi ý tên ô là "Họ và tên"
Private Function GoiYTen(r As Range) As String
    Dim s As String, i As Long
    s = Trim$(Replace(vbLm.Range(r.Paragraphs(1).Range.Start, r.Start).Text, vbTab, " "))
    If Right$(s, 1) = ":" Then
        s = Left$(s, Len(s) - 1)
        For i = Len(s) To 1 Step -1
            If InStr(1, ";,.:-", Mid$(s, i, 1), vbBinaryCompare) > 0 Then Exit For
        Next
        s = Trim$(Mid$(s, i + 1))
        If s <> "" And Len(s) <= 40 Then GoiYTen = s
    End If
    If GoiYTen = "" Then GoiYTen = "Ô " & (oLm.Count + 1)
End Function

Private Sub ThemO()
    Dim r As Range, ten As String, x As Range, n As Long, s As String
    Set r = vbLm.ActiveWindow.Selection.Range
    If r.StoryType <> wdMainTextStory Then
        VeLm "Ô chỉ đặt được trong phần thân văn bản, chưa đặt được ở đầu trang, chân trang và hộp chữ."
        Exit Sub
    End If
    r.MoveEndWhile " " & vbCr & Chr$(7), wdBackward
    r.MoveStartWhile " " & vbTab
    If r.End <= r.Start Then
        VeLm "Chưa bôi đen chữ nào. Bôi đen phần hay thay đổi trong văn bản rồi bấm Thêm ô."
        Exit Sub
    End If
    s = r.Text
    If r.Paragraphs.Count > 1 Or InStr(1, s, Chr$(7), vbBinaryCompare) > 0 Or Len(s) <> r.End - r.Start Then
        VeLm "Mỗi ô nằm gọn trong một đoạn và chỉ gồm chữ. Bạn chọn lại từng đoạn một."
        Exit Sub
    End If
    If DaChon(r) Then
        VeLm "Chỗ này đã nằm trong một ô khác."
        Exit Sub
    End If
    ten = Left$(Trim$(Replace(Replace(hopLm.Controls("o").Text, "[", ""), "]", "")), 60)
    If ten = "" Then ten = GoiYTen(r)
    GopO ten, r
    For Each x In ChoGiong(vbLm, r)
        If Not DaChon(x) Then
            GopO ten, x
            n = n + 1
        End If
    Next
    hopLm.Controls("o").Text = ""
    VeLm "Đã thêm: " & ten & ". Thay cho chữ: " & Left$(s, 50) & IIf(n > 0, ". Còn " & n & " chỗ khác có đúng chữ này cũng được thay.", ""), ten
End Sub

Public Sub SuKienLuuMau(f As frmHop, ByVal ten As String)
    Dim i As Long, x As Variant, t As Variant, cho As New Collection, s As String, id As String, tenM As String, ghim As String
    If ten = "huy" Then
        f.Hide
        Exit Sub
    End If
    If Not ConMo(vbLm) Then
        f.Hide
        Bao "Văn bản này đã đóng. Mở lại rồi bấm Lưu thành mẫu."
        Exit Sub
    End If
    Select Case ten
        Case "loi"
            If f.MucChon > 0 Then
                vbLm.Activate
                oLm(f.MucChon)(1)(1).Select
                f.Controls("ct").Caption = "Đang là: " & Left$(oLm(f.MucChon)(1)(1).Text, 120)
            End If
        Case "them": ThemO
        Case "bo"
            If f.MucChon > 0 Then
                oLm.Remove f.MucChon
                VeLm "Đã bỏ ô. Chữ ở đó sẽ nằm nguyên trong mẫu."
            End If
        Case "het"
            tenM = Trim$(f.Controls("ten").Text)
            If tenM = "" Then
                f.Controls("ct").Caption = "Đặt tên mẫu ở ô trên cùng rồi bấm lại."
                Exit Sub
            End If
            id = MauTrungTen(tenM)
            If id <> "" Then
                Select Case Hoi("Đã có mẫu tên " & tenM & ".", "Thay mẫu cũ", "Giữ cả hai", "Thôi")
                    Case "n3": Exit Sub
                    Case "n2"
                        tenM = TenKhac(tenM)
                        id = ""
                End Select
            End If
            If id = "" Then id = MaMoi() Else ghim = GhimCua(id)
            For Each x In oLm
                For Each t In x(1)
                    If t.End > t.Start Then cho.Add Array(x(0), t)      ' người dùng đã xóa chữ đó thì thôi
                Next
            Next
            f.DatNut "het", "Đang lưu...", False
            f.Repaint
            s = LuuMau(vbLm, cho, id, tenM, Trim$(f.Controls("nhom").Text), ghim)
            f.DatNut "het", "Lưu mẫu", True
            If s <> "" Then
                Bao s
            Else
                f.Hide
                If ConMo(vbLm) Then vbLm.Activate      ' sửa chính file mẫu thì file đó đã đóng
                Bao "Đã lưu mẫu " & tenM & " trên máy này. Lần sau bấm Mẫu của tôi để dùng. Mẫu có thể chứa nội dung nội bộ, đọc lại trước khi gửi cho người khác."
            End If
    End Select
End Sub

Private Function GhimCua(ByVal id As String) As String
    Dim x As Variant
    For Each x In DsMau()
        If x(0) = id Then GhimCua = x(3)
    Next
End Function

' ---------- Danh sách mẫu ----------
Public Sub MoMau()
    Dim f As New frmHop, c As Object, y As Double, id As String
    f.Tag = "mau"
    f.DatKho 380, 458
    Set c = f.Them("Label", "tong", 12, 10, 250, 24, "Mẫu của tôi")
    c.Font.Size = 15
    c.Font.Bold = True
    f.Them "Label", "n_tim", 12, 40, 200, 14, "Tìm theo tên hoặc nhóm"
    f.Them "TextBox", "tim", 12, 55, 356, 21
    y = f.DungDs(12, 86, 356, 7)
    TheNen f, "nen", 12, y, 356, 54
    f.Them "Label", "ct", 20, y + 5, 340, 47
    Set c = f.Nut("het", 12, y + 62, 230, 30, "Điền và tạo văn bản", "chinh")
    c.Default = True
    f.Nut "sua", 250, y + 62, 118, 30, "Mở mẫu để sửa"
    f.Nut "ghim", 12, y + 98, 114, 24, "Ghim"
    f.Nut "xoa", 133, y + 98, 114, 24, "Xóa"
    f.Nut "excel", 254, y + 98, 114, 24, "Tạo loạt từ Excel"
    f.Nut "nhap", 12, y + 128, 114, 24, "Nhập từ file"
    f.Nut "xuat", 133, y + 128, 114, 24, "Xuất mẫu này"
    f.Nut "xuatbo", 254, y + 128, 114, 24, "Xuất cả bộ"
    NutEsc f
    viecM = ""
    VeMau f, ""
    f.Mo
    If f.MucChon > 0 And f.MucChon <= dsM.Count Then id = dsM(f.MucChon)(0)
    f.Thao
    Unload f
    If viecM = "tao" Then
        DienMau id
    ElseIf viecM = "sua" Then
        Documents.Open FileName:=DuongMau(id), AddToRecentFiles:=False
        Bao "Đang mở chính file mẫu. Sửa chữ thì bấm Ctrl+S. Thêm hoặc bỏ ô thì bấm Lưu thành mẫu, giữ nguyên tên rồi chọn Thay mẫu cũ."
    End If
End Sub

Private Sub VeMau(f As frmHop, ByVal chonId As String)
    Dim x As Variant, i As Long, chon As Long
    Set dsM = DsMau(f.Controls("tim").Text)
    f.XoaMuc
    For Each x In dsM
        i = i + 1
        f.ThemMuc x(1), IIf(x(3) = "1", "Ghim", Left$(x(2), 10)), IIf(x(3) = "1", MauNhan(), MauPhu())
        If x(0) = chonId Then chon = i
    Next
    f.VeDs
    If chon = 0 And dsM.Count > 0 Then chon = 1
    f.ChonMuc chon
    HienMau f
End Sub

Private Sub HienMau(f As frmHop)
    Dim x As Variant, co As Boolean, m As Variant
    co = f.MucChon > 0
    For Each x In Array("het", "sua", "ghim", "xoa", "xuat", "excel", "xuatbo")
        f.DatNut x, "", co
    Next
    If co Then
        m = dsM(f.MucChon)
        f.DatNut "ghim", IIf(m(3) = "1", "Bỏ ghim", "Ghim"), True
        f.Controls("ct").Caption = m(1) & IIf(m(2) = "", "", vbCrLf & "Nhóm: " & m(2))
    ElseIf Trim$(f.Controls("tim").Text) <> "" Then
        f.Controls("ct").Caption = "Không có mẫu nào khớp chữ đang tìm."
    Else
        f.Controls("ct").Caption = "Chưa có mẫu nào. Mở một văn bản hay dùng rồi bấm Lưu thành mẫu trên tab, hoặc nhập từ file."
    End If
End Sub

Public Sub SuKienMau(f As frmHop, ByVal ten As String, ByVal viec As String)
    Dim m As Variant, d As Object, duong As String, i As Long, kq As String
    If f.MucChon > 0 Then m = dsM(f.MucChon)
    Select Case ten
        Case "huy": f.Hide
        Case "tim": If viec = "doi" Then VeMau f, ""
        Case "loi": HienMau f
        Case "het", "sua"
            If f.MucChon = 0 Then Exit Sub
            viecM = IIf(ten = "het", "tao", "sua")
            f.Hide
        Case "ghim"
            GhiThongTin m(0), m(1), m(2), IIf(m(3) = "1", "", "1")
            VeMau f, m(0)
        Case "xoa"
            If Hoi("Xóa mẫu " & m(1) & " và các giá trị đã nhớ của nó? Xóa rồi không lấy lại được.", "Xóa mẫu", "", "Thôi") = "n1" Then
                XoaMau m(0)
                VeMau f, ""
            End If
        Case "xuat"
            duong = ChonThuMuc("Chọn thư mục để lưu file mẫu")
            If duong = "" Then Exit Sub
            duong = duong & TenTep(m(1)) & DauGio() & ".dotx"
            XuatMau m(0), duong
            f.Controls("ct").Caption = "Đã xuất ra " & duong & ". File không có giá trị bạn từng điền."
        Case "xuatbo"
            duong = ChonThuMuc("Chọn thư mục để lưu bộ mẫu")
            If duong = "" Then Exit Sub
            duong = duong & "Bo mau ND30" & DauGio() & ".docx"
            i = XuatBo(duong)
            f.Controls("ct").Caption = "Đã xuất " & i & " mẫu ra " & duong & "."
        Case "excel": HoiExcel f, m(0), m(1)
        Case "nhap"
            Set d = Application.FileDialog(3)
            d.AllowMultiSelect = True
            d.Title = "Chọn file mẫu hoặc bộ mẫu"
            d.Filters.Clear
            d.Filters.Add "Word", "*.dotx; *.docx"
            If d.Show <> -1 Then Exit Sub
            For i = 1 To d.SelectedItems.Count
                kq = NhapMot(d.SelectedItems(i))
            Next
            f.Controls("tim").Text = ""
            VeMau f, kq
            If kq <> "" Then f.Controls("ct").Caption = "Đã nhập. Mẫu lưu trên máy này, file gốc có thể xóa."
    End Select
End Sub

' Trả về mã của mẫu vừa nhập, "" nếu bỏ qua hoặc không nhập được
Public Function NhapMot(ByVal duong As String) As String
    Dim d As Document, id As String, s As String, bo As Collection, x As Variant
    On Error GoTo Hong
    Set d = MoTepMau(duong)
    Set bo = MauTrongBo(d)
    If bo.Count > 0 Then
        d.Close SaveChanges:=wdDoNotSaveChanges
        For Each x In bo
            Set d = Nothing
            Set d = MoMauTrongBo(x)
            id = NhanMot(d, "Mẫu không tên")
            If id <> "" Then NhapMot = id
        Next
    Else
        s = Mid$(duong, InStrRev(duong, "\") + 1)
        NhapMot = NhanMot(d, Left$(s, Len(s) - 5))
    End If
    DonTam
    Exit Function
Hong:
    s = Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
    On Error GoTo 0
    Bao "Chưa nhập được " & Mid$(duong, InStrRev(duong, "\") + 1) & ". " & s
End Function

' d: mẫu đang mở, xong thì đã đóng. Trả về mã, "" nếu người dùng bỏ qua.
Private Function NhanMot(d As Document, ByVal tenPhu As String) As String
    Dim ten As String, id As String, ghim As String
    ten = DocBien(d, "ND30_mau_ten")
    If ten = "" Then ten = tenPhu
    id = MauTrungTen(ten)
    If id <> "" Then
        Select Case Hoi("Đã có mẫu tên " & ten & ".", "Thay mẫu cũ", "Giữ cả hai", "Bỏ qua")
            Case "n3"
                d.Close SaveChanges:=wdDoNotSaveChanges
                Exit Function
            Case "n2"
                ten = TenKhac(ten)
                id = ""
        End Select
    End If
    If id = "" Then id = MaMoi() Else ghim = GhimCua(id)
    NhanTep d, id, ten, ghim
    NhanMot = id
End Function

Private Function ChonThuMuc(ByVal tieuDe As String) As String
    Dim d As Object
    Set d = Application.FileDialog(4)
    d.Title = tieuDe
    If d.Show <> -1 Then Exit Function
    ChonThuMuc = d.SelectedItems(1)
    If Right$(ChonThuMuc, 1) <> "\" Then ChonThuMuc = ChonThuMuc & "\"
End Function

' Gắn giờ vào tên file để không bao giờ ghi đè file có sẵn
Private Function DauGio() As String
    DauGio = " " & Format$(Now, "yyyymmdd-hhnnss")
End Function

' ---------- Tạo hàng loạt ----------
Private Sub HoiExcel(f As frmHop, ByVal id As String, ByVal tenM As String)
    Dim d As Object, tep As String, thuMuc As String
    Set d = Application.FileDialog(3)
    d.AllowMultiSelect = False
    d.Title = "Chọn file Excel: hàng đầu là tên ô, mỗi hàng sau là một văn bản"
    d.Filters.Clear
    d.Filters.Add "Excel", "*.xlsx; *.xls"
    If d.Show <> -1 Then Exit Sub
    tep = d.SelectedItems(1)
    f.Controls("ct").Caption = "Đang đọc Excel..."
    f.Repaint
    f.Controls("ct").Caption = TuExcel(id, tenM, tep, "")
End Sub

' thuMuc để trống thì hỏi. Trả về câu báo kết quả.
Public Function TuExcel(ByVal id As String, ByVal tenM As String, ByVal tep As String, ByVal thuMuc As String) As String
    Dim bang As Variant, x As Variant, thieu As String, coCot As Boolean, h As Long, n As Long
    bang = DocExcel(tep)
    For Each x In TenCacO(id)
        If CotCuaO(bang, x) = 0 Then thieu = thieu & IIf(thieu = "", "", ", ") & x Else coCot = True
    Next
    If Not coCot Then
        TuExcel = "Hàng đầu của bảng phải là tên các ô: " & Left$(thieu, 120)
        If thieu = "" Then TuExcel = "Mẫu này không có ô nào để điền."
        Exit Function
    End If
    For h = 2 To UBound(bang, 1)
        If Not HangTrong(bang, h) Then n = n + 1
    Next
    If n = 0 Then
        TuExcel = "Bảng chỉ có hàng tên ô, chưa có dữ liệu."
        Exit Function
    End If
    If thuMuc = "" Then thuMuc = ChonThuMuc("Chọn thư mục để lưu " & n & " văn bản")
    If thuMuc = "" Then
        TuExcel = "Chưa tạo văn bản nào."
        Exit Function
    End If
    If Hoi("Tạo " & n & " văn bản từ mẫu " & Left$(tenM, 60) & "?" & IIf(thieu = "", "", " Bảng không có cột: " & Left$(thieu, 100) & ". Các ô này sẽ để [tên ô]."), "Tạo " & n & " văn bản", "", "Thôi") <> "n1" Then
        TuExcel = "Chưa tạo văn bản nào."
        Exit Function
    End If
    n = TaoHangLoat(id, bang, thuMuc & Left$(TenTep(tenM), 60) & DauGio() & " - ")
    TuExcel = "Đã tạo " & n & " văn bản trong " & thuMuc
End Function

' ---------- Đoạn hay dùng ----------
Public Sub DongDoan()
    If hopDo Is Nothing Then Exit Sub
    hopDo.Thao
    Unload hopDo
    Set hopDo = Nothing
End Sub

Public Sub MoDoan()
    Dim c As Object, y As Double, so As Long
    DongDoan
    so = SoHangVua(330)
    Set hopDo = New frmHop
    With hopDo
        .Tag = "doan"
        .DatKho 300, 316 + so * 26
        Set c = .Them("Label", "tong", 12, 10, 276, 24, "Đoạn hay dùng")
        c.Font.Size = 15
        c.Font.Bold = True
        .Them "Label", "n_o", 12, 40, 276, 28, "Để thêm: bôi đen chữ trong văn bản, đặt tên rồi bấm Lưu đoạn"
        .Them "TextBox", "ten", 12, 70, 184, 21
        .Nut "luu", 204, 68, 84, 25, "Lưu đoạn"
        y = .DungDs(12, 102, 276, so)
        TheNen hopDo, "nen", 12, y, 276, 118
        .Them "Label", "ct", 20, y + 5, 260, 111
        .Nut "het", 12, y + 126, 276, 30, "Chèn vào chỗ con trỏ", "chinh"
        .Nut "xoa", 12, y + 161, 100, 22, "Xóa đoạn này", "chu"
        DatBen hopDo
    End With
    NutEsc hopDo
    VeDoan ""
    hopDo.Mo vbModeless
End Sub

Private Sub VeDoan(ByVal chonTen As String)
    Dim x As Variant, i As Long, n As Long
    Set dsD = DsHayDung()
    hopDo.XoaMuc
    For Each x In dsD
        n = n + 1
        hopDo.ThemMuc x(0), "", MauPhu()
        If x(0) = chonTen Then i = n
    Next
    hopDo.VeDs
    If i = 0 And n > 0 Then i = 1
    hopDo.ChonMuc i
    HienDoan
End Sub

Private Sub HienDoan()
    Dim co As Boolean
    co = hopDo.MucChon > 0
    hopDo.DatNut "het", "", co
    hopDo.DatNut "xoa", "", co
    If co Then
        hopDo.Controls("ct").Caption = Left$(Replace(dsD(hopDo.MucChon)(1), vbCr, vbCrLf), 330)
    Else
        hopDo.Controls("ct").Caption = "Chưa có đoạn nào. Hợp với căn cứ, câu kết, danh sách nơi nhận. Chỉ lưu trên máy này."
    End If
End Sub

Public Sub SuKienDoan(f As frmHop, ByVal ten As String)
    Dim r As Range, s As String, tenD As String, x As Variant, cu As Boolean
    If ten = "huy" Then
        f.Hide
        Exit Sub
    End If
    If ten = "loi" Then HienDoan
    If ten = "xoa" And f.MucChon > 0 Then
        tenD = dsD(f.MucChon)(0)
        If Hoi("Xóa đoạn " & tenD & "? Xóa rồi không lấy lại được.", "Xóa đoạn", "", "Thôi") = "n1" Then
            XoaDoanLuu tenD
            VeDoan ""
        End If
    End If
    If ten <> "luu" And ten <> "het" Then Exit Sub
    If Documents.Count = 0 Then
        f.Controls("ct").Caption = "Chưa mở văn bản nào."
        Exit Sub
    End If
    Set r = ActiveDocument.ActiveWindow.Selection.Range
    If ten = "het" Then
        If f.MucChon = 0 Then Exit Sub
        r.Collapse wdCollapseEnd               ' đang bôi đen thì chèn ngay sau, không xóa chữ của người dùng
        r.Text = dsD(f.MucChon)(1)
        r.Collapse wdCollapseEnd
        r.Select
        f.Controls("ct").Caption = "Đã chèn. Bấm Ctrl+Z trong Word để bỏ."
        f.Repaint
        Exit Sub
    End If
    s = r.Text
    Do While Right$(s, 1) = vbCr
        s = Left$(s, Len(s) - 1)
    Loop
    tenD = Left$(Trim$(f.Controls("ten").Text), 60)
    If r.End = r.Start Or Trim$(s) = "" Then
        f.Controls("ct").Caption = "Chưa bôi đen chữ nào trong văn bản."
    ElseIf InStr(1, s, Chr$(7), vbBinaryCompare) > 0 Or InStr(1, s, Chr$(1), vbBinaryCompare) > 0 Then
        f.Controls("ct").Caption = "Đoạn chỉ gồm chữ, không lấy được bảng và hình. Bôi đen chữ trong một ô thôi."
    ElseIf Len(s) > 3000 Then
        f.Controls("ct").Caption = "Đoạn dài quá 3000 ký tự. Phần dài như vậy nên lưu thành mẫu."
    Else
        If tenD = "" Then tenD = Trim$(Left$(Replace(Replace(s, vbCr, " "), Chr$(11), " "), 40))
        For Each x In dsD
            If LCase$(x(0)) = LCase$(tenD) Then
                cu = True
                tenD = x(0)
            End If
        Next
        If cu Then
            If Hoi("Đã có đoạn tên " & tenD & ".", "Thay đoạn cũ", "", "Thôi") <> "n1" Then Exit Sub
        End If
        GhiDoan tenD, s
        f.Controls("ten").Text = ""
        VeDoan tenD
    End If
End Sub

' ---------- Điền ô ----------
Private Sub DienMau(ByVal id As String)
    Dim f As New frmHop, c As Object, i As Long, so As Long, y As Double, gt As New Collection, d As Document, nho As Boolean
    Set tenO = TenCacO(id)
    If tenO.Count = 0 Then
        Set d = TaoTuMau(id, tenO, gt)
        Exit Sub
    End If
    idDien = id
    ReDim gtO(1 To tenO.Count)
    For i = 1 To tenO.Count
        gtO(i) = DocGiaTri(id, tenO(i))
    Next
    trangO = 0
    so = IIf(tenO.Count < SO_O, tenO.Count, SO_O)
    f.Tag = "dienmau"
    y = 40 + so * 30
    f.DatKho 440, y + 92
    Set c = f.Them("Label", "tong", 12, 10, 416, 20, "Điền các ô của mẫu")
    c.Font.Size = 12.75
    c.Font.Bold = True
    For i = 1 To so
        f.Them "Label", "lb" & i, 12, 38 + (i - 1) * 30, 150, 28
        f.Them "TextBox", "o" & i, 168, 40 + (i - 1) * 30, 260, 21
    Next
    Set c = f.Them("CheckBox", "nho", 12, y + 6, 260, 18)
    c.Caption = "Nhớ giá trị cho lần sau, chỉ trên máy này"
    c.Value = True
    f.Nut "tr1", 340, y + 4, 40, 20, ChrW(&H2039)
    f.Nut "tr2", 388, y + 4, 40, 20, ChrW(&H203A)
    f.Nut "xoagt", 12, y + 54, 150, 26, "Xóa giá trị đã nhớ", "chu"
    Set c = f.Them("Label", "ct", 12, y + 28, 416, 16, "Ô để trống sẽ hiện [tên ô] trong văn bản để bạn điền sau.")
    c.ForeColor = MauPhu()
    Set c = f.Nut("het", 236, y + 54, 114, 26, "Tạo văn bản", "chinh")
    c.Default = True
    f.Nut "thoi", 358, y + 54, 70, 26, "Hủy"
    NutEsc f
    VeO f
    viecM = ""
    f.Mo
    nho = f.Controls("nho").Value
    f.Thao
    Unload f
    If viecM <> "tao" Then Exit Sub
    For i = 1 To tenO.Count
        gt.Add gtO(i)
    Next
    Set d = TaoTuMau(id, tenO, gt)
    If nho Then
        For i = 1 To tenO.Count
            GhiGiaTri id, tenO(i), gtO(i)
        Next
    End If
    Application.StatusBar = "Đã tạo văn bản từ mẫu. Văn bản chưa lưu."
End Sub

Private Sub VeO(f As frmHop)
    Dim i As Long, so As Long, co As Boolean
    so = IIf(tenO.Count < SO_O, tenO.Count, SO_O)
    For i = 1 To so
        co = trangO * SO_O + i <= tenO.Count
        f.Controls("lb" & i).Visible = co
        f.Controls("o" & i).Visible = co
        If co Then
            f.Controls("lb" & i).Caption = tenO(trangO * SO_O + i)
            f.Controls("o" & i).Text = gtO(trangO * SO_O + i)
        End If
    Next
    f.Controls("v_tr1").Visible = tenO.Count > SO_O
    f.Controls("w_tr1").Visible = tenO.Count > SO_O
    f.Controls("v_tr2").Visible = tenO.Count > SO_O
    f.Controls("w_tr2").Visible = tenO.Count > SO_O
    f.DatNut "tr1", "", trangO > 0
    f.DatNut "tr2", "", (trangO + 1) * SO_O < tenO.Count
End Sub

Private Sub GiuO(f As frmHop)
    Dim i As Long
    For i = 1 To SO_O
        If trangO * SO_O + i <= tenO.Count Then gtO(trangO * SO_O + i) = Trim$(f.Controls("o" & i).Text)
    Next
End Sub

Public Sub SuKienDien(f As frmHop, ByVal ten As String)
    Dim i As Long
    Select Case ten
        Case "tr1", "tr2"
            GiuO f
            trangO = trangO + IIf(ten = "tr2", 1, -1)
            VeO f
        Case "xoagt"
            XoaGiaTri idDien
            For i = 1 To tenO.Count
                gtO(i) = ""
            Next
            VeO f
            f.Controls("ct").Caption = "Đã xóa các giá trị đã nhớ của mẫu này."
        Case "het"
            GiuO f
            viecM = "tao"
            f.Hide
        Case "thoi", "huy": f.Hide
    End Select
End Sub

Public Sub SuKienHoi(f As frmHop, ByVal ten As String)
    If ten = "huy" Then ten = "n3"
    If ten Like "n#" Then
        traLoi = ten
        f.Hide
    End If
End Sub

' ---------- Dùng cho nút Tự kiểm ----------
Public Sub ThuHopMau(f As frmHop)
    Dim i As Long
    Select Case f.Tag
        Case "luumau"
            vbLm.Paragraphs(1).Range.Select
            SuKien f, "them", "bam"
            If oLm.Count <> 1 Then Err.Raise 1000, , "không thêm được ô: " & f.Controls("ct").Caption
            SuKien f, "bo", "bam"
            If oLm.Count <> 0 Then Err.Raise 1000, , "không bỏ được ô"
            i = InStr(1, vbLm.Content.Text, "Trần Thị Thử", vbBinaryCompare) - 1
            vbLm.Range(i, i + 12).Select
            SuKien f, "them", "bam"
            If oLm(1)(0) <> "Họ tên" Or oLm(1)(1).Count <> 2 Then Err.Raise 1000, , "ô gợi ý sai: " & oLm(1)(0) & ", " & oLm(1)(1).Count & " chỗ"
            SuKien f, "hang1", "bam"
            f.Controls("ten").Text = TEN_THU()
            SuKien f, "het", "bam"
        Case "mau"
            f.Controls("tim").Text = "nd30 tu kiem"
            SuKien f, "tim", "doi"
            If dsM.Count <> 1 Then Err.Raise 1000, , "tìm mẫu ra " & dsM.Count & " kết quả"
            SuKien f, "ghim", "bam"
            If dsM(1)(3) <> "1" Then Err.Raise 1000, , "không ghim được"
            SuKien f, "hang1", "bam"
            SuKien f, "het", "bam"
        Case "dienmau"
            If f.Controls("lb1").Caption <> "Họ tên" Then Err.Raise 1000, , "thiếu ô Họ tên"
            f.Controls("o1").Text = "Lê Văn Mới"
            SuKien f, "het", "bam"
        Case "hoi": SuKien f, IIf(f.Controls("n1").Caption Like "Thay mẫu*", "n2", "n1"), "bam"
        Case "doan"
            ActiveDocument.Range(0, 20).Select
            f.Controls("ten").Text = TEN_THU()
            SuKien f, "luu", "bam"
            If dsD(f.MucChon)(0) <> TEN_THU() Then Err.Raise 1000, , "không lưu được đoạn: " & f.Controls("ct").Caption
            ActiveDocument.Range(ActiveDocument.Content.End - 1, ActiveDocument.Content.End - 1).Select
            SuKien f, "het", "bam"
            For i = 1 To dsD.Count
                If dsD(i)(0) = TEN_THU() Then f.ChonMuc i
            Next
            SuKien f, "xoa", "bam"
    End Select
End Sub

Public Function TEN_THU() As String
    TEN_THU = "ND30 tự kiểm"
End Function
