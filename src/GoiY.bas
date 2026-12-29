Option Explicit
' Gợi ý khi soạn: con trỏ ở đâu thì nhắc cách soạn chỗ đó, rời đoạn vừa gõ thì kiểm đoạn ấy.
' Chỉ đọc văn bản. Muốn sửa phải bấm Sửa, đi qua đúng đường sửa đang có nên vẫn so chữ và hoàn tác được.
Public thuGy As Boolean               ' phép thử đang gọi: chạy cả khi dangThu, nhưng không hiện hộp
Private td As clsTheoDoi
Private rb As Object                  ' tab Thể thức, để vẽ lại nút bật tắt
Private hopGy As frmHop
Private chonRieng As New Collection   ' lựa chọn cho từng văn bản: Array(văn bản, bật)
Private cheDoThu As String
Private doanNay As Range              ' đoạn con trỏ đang đứng
Private chuLucVao As String           ' chữ của đoạn đó lúc con trỏ vào
Private doanXem As Range              ' đoạn đang được báo lỗi trong hộp
Private loiXem As Collection
Private boQuaGy As New Collection     ' Array(vùng, khóa lỗi) đã bấm Bỏ qua
Private vbBo As Document              ' văn bản đang giữ bộ chuẩn
Private nghiToi As Double             ' máy chậm thì nghỉ một lúc rồi mới xét tiếp
Private soHoanGy As Long
Private chuHoanGy As String

' ---------- Nối với Word ----------
Public Sub AutoExec()
    NoiTheoDoi
End Sub

Public Sub RibbonMo(ribbon As Object)
    Set rb = ribbon
    NoiTheoDoi
End Sub

' Word ngắt macro vì lỗi thì mất phần theo dõi, nên nút nào trên tab cũng gọi lại hàm này
Public Sub NoiTheoDoi()
    If Not td Is Nothing Then Exit Sub
    Set td = New clsTheoDoi
    td.GanUng
End Sub

Private Sub VeLaiNut()
    On Error Resume Next
    If Not rb Is Nothing Then rb.Invalidate
End Sub

' ---------- Bật, tắt ----------
Public Function CheDoGoiY() As String
    If dangThu Then CheDoGoiY = cheDoThu Else CheDoGoiY = GetSetting("ND30-AddIn", "GOIY", "che_do", "tudong")
End Function

Public Sub DatCheDo(ByVal s As String)
    If dangThu Then cheDoThu = s Else SaveSetting "ND30-AddIn", "GOIY", "che_do", s
End Sub

Public Function GoiYBat(doc As Document) As Boolean
    Dim x As Variant
    For Each x In chonRieng
        If x(0) Is doc Then
            GoiYBat = x(1)
            Exit Function
        End If
    Next
    Select Case CheDoGoiY()
        Case "bat": GoiYBat = True
        Case "tat": GoiYBat = False
        Case Else: GoiYBat = CoLoai(doc)
    End Select
End Function

' Hỏi tên style nhanh hơn duyệt từng đoạn của file dài
Private Function CoLoai(doc As Document) As Boolean
    Dim x As Variant, s As Style
    On Error Resume Next
    For Each x In Array("ND30 NoiDung", "DANG NoiDung", "ND30 QuocHieu", "DANG QuocHieu", "KHAC DonVi", "KHAC TenDeTai", "KHAC LoaiTaiLieu")
        Set s = Nothing
        Set s = doc.Styles(x)
        If Not s Is Nothing Then CoLoai = True
    Next
    Err.Clear
End Function

Public Sub DatRieng(doc As Document, ByVal bat As Boolean)
    Dim i As Long
    For i = chonRieng.Count To 1 Step -1
        If chonRieng(i)(0) Is doc Then chonRieng.Remove i
    Next
    chonRieng.Add Array(doc, bat)
    Set doanNay = Nothing
    If bat Then DoiVanBan Else AnGoiY
    VeLaiNut
End Sub

Public Sub GoiYSang(control As Object, ByRef returnedVal As Variant)
    returnedVal = False
    On Error Resume Next
    If Documents.Count > 0 Then returnedVal = GoiYBat(ActiveDocument)
End Sub

Public Sub GoiYBam(control As Object, pressed As Boolean)
    NoiTheoDoi
    If Documents.Count = 0 Then
        Bao "Chưa mở văn bản nào."
        VeLaiNut
        Exit Sub
    End If
    DatRieng ActiveDocument, pressed
End Sub

Public Sub GoiYCheDo(control As Object, ByRef returnedVal As Variant)
    returnedVal = (CheDoGoiY() = control.Tag)
End Sub

Public Sub GoiYDoi(control As Object, pressed As Boolean)
    NoiTheoDoi
    DatCheDo control.Tag
    Set chonRieng = New Collection          ' đổi chế độ chung thì văn bản đang mở theo luôn
    Set doanNay = Nothing
    DoiVanBan
    VeLaiNut
End Sub

' ---------- Theo con trỏ ----------
' Lệnh khác vừa chạy: bộ chuẩn và định dạng có thể đã đổi
Public Sub GoiYLamLai()
    Set vbBo = Nothing
    Set doanNay = Nothing
End Sub

Public Sub DoiVanBan()
    On Error GoTo Hong
    If dangThu And Not thuGy Then Exit Sub
    Set vbBo = Nothing
    If Documents.Count = 0 Then
        AnGoiY
    Else
        ConTroDoi Selection
        VeLaiNut
    End If
    Exit Sub
Hong:
    AnGoiY
End Sub

Public Sub ConTroDoi(Sel As Selection)
    Dim doc As Document, p As Paragraph, truoc As Paragraph, bd As Double, ds As Collection
    If dangThu And Not thuGy Then Exit Sub
    On Error GoTo Hong                     ' đang gõ thì không được bật hộp báo lỗi
    If Not Application.ScreenUpdating Then Exit Sub       ' một lệnh khác của tool đang chạy
    bd = Timer
    If bd < nghiToi And nghiToi - bd < 60 Then Exit Sub
    Set doc = Sel.Document
    If CoHopCanh() Or Sel.StoryType <> wdMainTextStory Then
        AnGoiY
        Exit Sub
    End If
    If Not GoiYBat(doc) Then
        AnGoiY
        Exit Sub
    End If
    Set p = Sel.Range.Paragraphs(1)
    If Not doanNay Is Nothing Then
        If doanNay.Document Is doc Then
            If doanNay.Start = p.Range.Start And HopDangHien() Then Exit Sub
            Set truoc = doanNay.Paragraphs(1)
            If truoc.Range.Start <> p.Range.Start And truoc.Range.Text <> chuLucVao Then Set ds = XetDoan(truoc)
        End If
    End If
    Set doanXem = Nothing
    If Not ds Is Nothing Then
        If ds.Count > 0 Then Set doanXem = truoc.Range
    End If
    If doanXem Is Nothing Then
        Set ds = XetDoan(p)
        Set doanXem = p.Range
    End If
    Set doanNay = p.Range
    chuLucVao = p.Range.Text
    Set loiXem = ds
    soHoanGy = 0
    VeGoiY p
    bd = Timer - bd
    If bd > 0.1 Then nghiToi = Timer + 5 * bd
    Exit Sub
Hong:
    Set doanNay = Nothing
End Sub

' Lỗi của một đoạn, trừ những lỗi đã bấm Bỏ qua ở chính đoạn đó
Public Function XetDoan(p As Paragraph) As Collection
    Dim kq As New Collection, l As clsLoi, he As String, doc As Document
    Set doc = p.Range.Document
    he = Left$(CStr(p.Style), 4)
    If CoOTrong(p) Or Not (he = "ND30" Or he = "DANG" Or he = "KHAC") Then
        Set XetDoan = kq
        Exit Function
    End If
    If Not vbBo Is doc Then
        ChonBo doc, he
        Set vbBo = doc
    End If
    For Each l In KiemDoanNay(p)
        If Not DaBoQua(p, l) Then kq.Add l
    Next
    For Each l In SoatMotDoan(p, "|" & DocTuDien())
        If Not DaBoQua(p, l) Then kq.Add l
    Next
    Set XetDoan = kq
End Function

Private Function CoOTrong(p As Paragraph) As Boolean
    Dim cc As ContentControl
    For Each cc In p.Range.ContentControls
        If cc.ShowingPlaceholderText Then CoOTrong = True
    Next
End Function

Private Function DaBoQua(p As Paragraph, l As clsLoi) As Boolean
    Dim x As Variant
    On Error Resume Next                   ' vùng thuộc văn bản đã đóng thì hỏi là lỗi
    For Each x In boQuaGy
        If x(1) = l.Ma & "|" & l.Ten Then
            If x(0).Document Is p.Range.Document And x(0).Start = p.Range.Start Then
                If Err.Number = 0 Then DaBoQua = True
            End If
            Err.Clear
        End If
    Next
End Function

' ---------- Lời nhắc ----------
Private Function ChuSo(ByVal s As String) As String
    ChuSo = Replace(s, ".", ",")
End Function

' Phần số viết ra từ quy tắc đang áp dụng, nên bộ chuẩn đổi thì lời nhắc đổi theo
Public Function LoiSo(ByVal tenStyle As String) As String
    Dim m() As String, s As String, x As String
    m = Split(QuyTac(tenStyle), "|")
    If Left$(tenStyle, 5) = "KHAC " And m(1) = "72" Then
        LoiSo = "Bộ khung chưa có quy tắc cỡ chữ cho dòng này."
        Exit Function
    End If
    s = "Cỡ " & ChuSo(m(0)) & IIf(m(0) = m(1), "", " đến " & ChuSo(m(1)))
    If Val(m(2)) >= 0 Then s = s & IIf(Val(m(2)) = 1, ", đậm", ", không đậm")
    If Val(m(3)) >= 0 Then s = s & IIf(Val(m(3)) = 1, ", nghiêng", ", đứng")
    If Val(m(4)) >= 0 Then s = s & ", " & LCase$(TenCan(Val(m(4))))
    If Mid$(tenStyle, 6) = "NoiDung" Then
        x = LuatGt("NoiDung.thut")
        s = s & ", thụt " & IIf(x = "", "10 đến 12,7", ChuSo(x)) & " mm"
    End If
    LoiSo = s & "."
End Function

' Cách viết và ví dụ, ngăn bằng dấu |. Soạn từ docs/QUY-TAC.md và docs/QUY-TAC-DANG.md, ví dụ là tên giả.
Public Function CachViet(ByVal tenStyle As String) As String
    Dim dang As Boolean
    If Left$(tenStyle, 5) = "KHAC " Then
        CachViet = CachVietBia(Mid$(tenStyle, 6))
        Exit Function
    End If
    dang = (Left$(tenStyle, 4) = "DANG")
    Select Case Mid$(tenStyle, 6)
        Case "QuocHieu": CachViet = IIf(dang, "Viết in hoa, góc phải trang đầu.|ĐẢNG CỘNG SẢN VIỆT NAM", "Viết in hoa, góc phải trang đầu.|CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
        Case "TieuNgu": CachViet = "Viết hoa chữ đầu mỗi cụm, gạch nối có cách hai bên.|Độc lập - Tự do - Hạnh phúc"
        Case "CoQuanChuQuan": CachViet = "Tên cơ quan cấp trên trực tiếp, viết in hoa.|" & IIf(dang, "TỈNH ỦY MẪU", "UBND TỈNH MẪU")
        Case "CoQuanBanHanh": CachViet = "Tên đầy đủ của cơ quan ký văn bản, viết in hoa.|" & IIf(dang, "BAN TỔ CHỨC", "SỞ THÍ DỤ")
        Case "SoKyHieu": CachViet = IIf(dang, "Sau chữ Số không có dấu hai chấm. Số dưới 10 thêm số 0.|Số 05-CV/BTC", "Sau chữ Số có dấu hai chấm. Số dưới 10 thêm số 0, công văn không ghi chữ CV.|Số: 05/STD-VP")
        Case "TrichYeuCongVan": CachViet = IIf(dang, "Mở đầu bằng “về việc”, tóm tắt nội dung trong một câu.|về việc rà soát hồ sơ", "Mở đầu bằng V/v, tóm tắt nội dung trong một câu.|V/v rà soát hồ sơ lưu trữ")
        Case "DiaDanh": CachViet = "Có dấu phẩy sau địa danh. Ngày dưới 10 và tháng 1, 2 thêm số 0.|Hà Nội, ngày 05 tháng 01 năm 2026"
        Case "TenLoai": CachViet = "Tên loại văn bản, viết in hoa, một mình một dòng.|QUYẾT ĐỊNH"
        Case "TrichYeu": CachViet = "Tóm tắt ngắn nội dung chính, không có dấu chấm cuối.|Về việc thành lập Tổ công tác"
        Case "KinhGui": CachViet = "Gửi một nơi thì viết cùng dòng. Từ hai nơi thì mỗi nơi một dòng, có gạch đầu dòng.|Kính gửi: Văn phòng Sở Thí dụ"
        Case "KinhTrinh": CachViet = "Tờ trình của Đảng dùng Kính trình thay cho Kính gửi.|Kính trình: Ban Thường vụ Tỉnh ủy"
        Case "KinhGuiMuc": CachViet = "Mỗi nơi một dòng, cuối dòng là dấu chấm phẩy, dòng cuối là dấu chấm.|- Các phòng thuộc Sở;"
        Case "ThamQuyen": CachViet = "Chức danh người có thẩm quyền ban hành, viết in hoa.|GIÁM ĐỐC SỞ THÍ DỤ"
        Case "CanCu": CachViet = "Mỗi căn cứ một dòng, ghi đủ số, ngày, cơ quan. Cuối dòng là dấu chấm phẩy, dòng cuối là dấu chấm.|Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ;"
        Case "LenhBanHanh": CachViet = "Viết in hoa, kết thúc bằng dấu hai chấm, nội dung bắt đầu ở dòng dưới.|QUYẾT ĐỊNH:"
        Case "Chuong": CachViet = "Số thứ tự dùng chữ số La Mã, tên chương ở dòng dưới.|Chương I"
        Case "TenChuong": CachViet = "Viết in hoa, ngay dưới số thứ tự của chương.|QUY ĐỊNH CHUNG"
        Case "MucLaMa": CachViet = "Số La Mã, dấu chấm rồi tới tên mục.|I. TÌNH HÌNH CHUNG"
        Case "Dieu": CachViet = "Chữ Điều, số thứ tự, dấu chấm rồi tới tên điều. Số Điều liên tục trong cả văn bản.|Điều 1. Phạm vi điều chỉnh"
        Case "KhoanTieuDe": CachViet = "Số thứ tự, dấu chấm, một dấu cách rồi tới tên khoản.|1. Kết quả thực hiện"
        Case "NoiDung": CachViet = IIf(dang, "Mỗi đoạn một ý, câu ngắn. Hết văn bản dùng dấu chấm.|Đề nghị các chi bộ báo cáo trước ngày 15 tháng 3 năm 2026.", _
            "Mỗi đoạn một ý, câu ngắn. Hết văn bản ghi ./.|Đề nghị các đơn vị gửi báo cáo trước ngày 15 tháng 3 năm 2026./.")
        Case "QuyenHan": CachViet = IIf(dang, "Ký thay mặt ghi T/M, ký thay ghi K/T, thừa lệnh ghi T/L.|T/M BAN THƯỜNG VỤ", "Ký thay mặt ghi TM., ký thay ghi KT., thừa lệnh ghi TL., có dấu chấm.|KT. GIÁM ĐỐC")
        Case "ChucVu": CachViet = "Ghi đúng chức vụ của người ký, viết in hoa.|" & IIf(dang, "PHÓ TRƯỞNG BAN", "PHÓ GIÁM ĐỐC")
        Case "HoTen": CachViet = "Viết hoa chữ đầu mỗi tiếng, không ghi học vị trước tên.|Nguyễn Văn Mẫu"
        Case "NoiNhan": CachViet = "Đứng sát lề trái, ngang hàng với chức vụ người ký.|Nơi nhận:"
        Case "NoiNhanMuc": CachViet = "Mỗi nơi một dòng, có gạch đầu dòng, cuối dòng là dấu chấm phẩy. Dòng cuối là nơi lưu.|" & IIf(dang, "- Lưu Văn phòng.", "- Lưu: VT, VP.")
        Case Else: CachViet = "|"
    End Select
End Function

Private Function DongLoi(l As clsLoi) As String
    Dim i As Long, s As String
    If l.Ma = "chinh_ta" Then
        DongLoi = "Chính tả: “" & l.Ten & "”" & IIf(l.Dung = "", ", xem lại", " nên là “" & l.Dung & "”")
        Exit Function
    End If
    s = l.Ten
    i = InStr(1, s, ": ", vbBinaryCompare)
    If l.Loai = "sai" And i > 0 Then s = UCase$(Mid$(s, i + 2, 1)) & Mid$(s, i + 3)
    DongLoi = IIf(l.Loai = "sai", "Sai: ", "Gợi ý: ") & LCase$(Left$(s, 1)) & Mid$(s, 2) & IIf(l.Loai = "sai", " đang là " & LCase$(Left$(l.Dang, 1)) & Mid$(l.Dang, 2) & ", cần " & LCase$(Left$(l.Dung, 1)) & Mid$(l.Dung, 2), IIf(l.Dung = "", "", ". " & l.Dung))
End Function

' ---------- Hộp ----------
Private Function HopDangHien() As Boolean
    If thuGy Then
        HopDangHien = Not hopGy Is Nothing
    ElseIf Not hopGy Is Nothing Then
        HopDangHien = hopGy.Visible
    End If
End Function

Private Sub DungGoiY()
    Dim c As Object
    Set hopGy = New frmHop
    With hopGy
        .Tag = "goiy"
        .DatKho 268, 270
        Set c = .Them("Label", "n_dau", 12, 9, 244, 13, "Đang soạn")
        c.ForeColor = MauPhu
        c.Font.Size = 8.25
        Set c = .Them("Label", "tong", 12, 21, 244, 20)
        c.Font.Size = 13
        c.Font.Bold = True
        Set c = .Them("Label", "so", 12, 44, 244, 26)
        c.Font.Size = 9
        Set c = .Them("Label", "cach", 12, 71, 244, 38)
        c.ForeColor = MauPhu
        c.Font.Size = 9
        TheNen hopGy, "nen", 12, 112, 244, 34
        Set c = .Them("Label", "vd", 20, 115, 228, 28)
        c.Font.Name = "Times New Roman"
        c.Font.Size = 10.5
        Set c = .Them("Label", "n_loi", 12, 153, 244, 13)
        c.Font.Bold = True
        c.Font.Size = 9
        Set c = .Them("Label", "loi", 12, 168, 244, 62)
        c.Font.Size = 9
        .Nut "sua", 12, 236, 118, 25, "Sửa", "chinh"
        .Nut "bo", 138, 236, 118, 25, "Bỏ qua"
        .StartUpPosition = 0
        .Left = Application.Left + Application.Width - .Width - 24
        .Top = Application.Top + Application.Height - .Height - 40
    End With
End Sub

Private Sub VeGoiY(p As Paragraph)
    Dim ten As String, m() As String, moi As Boolean, x As String
    moi = hopGy Is Nothing
    If moi Then DungGoiY
    ten = CStr(p.Style)
    With hopGy
        x = QuyTacCua(ten)
        If x = "" Then
            .Controls("tong").Caption = "Chưa rõ loại"
            .Controls("so").Caption = "Tool chưa biết đoạn này là phần nào nên chưa nhắc được."
            .Controls("cach").Caption = IIf(CoLoai(p.Range.Document), "Đặt con trỏ vào đoạn, bấm Gắn loại trên tab rồi chọn loại.", "Bấm Xử lý văn bản trên tab để tool nhận ra từng phần.")
            .Controls("vd").Caption = ""
        Else
            .Controls("tong").Caption = Split(x, "|")(6)
            .Controls("so").Caption = LoiSo(ten)
            m = Split(CachViet(ten), "|")
            .Controls("cach").Caption = m(0)
            .Controls("vd").Caption = m(1)
        End If
        .Controls("nen").Visible = (.Controls("vd").Caption <> "")
    End With
    VeLoi
    If dangThu Then Exit Sub
    If Not hopGy.Visible Then
        hopGy.Show vbModeless
        Application.Activate                ' trả con trỏ về trang giấy để gõ tiếp
        p.Range.Document.ActiveWindow.Activate
    Else
        hopGy.Repaint
    End If
End Sub

Private Sub VeLoi(Optional ByVal bao1 As String = "")
    Dim l As clsLoi, s As String, i As Long, tenDoan As String, x As String, c As Object, suaDuoc As Boolean
    x = QuyTacCua(CStr(doanXem.Paragraphs(1).Style))
    If x <> "" Then tenDoan = Split(x, "|")(6)
    For Each l In loiXem
        i = i + 1
        If i <= 3 Then s = s & IIf(s = "", "", vbCrLf) & DongLoi(l)
        If SuaDuocGy(l) Then suaDuoc = True
    Next
    If i > 3 Then s = s & vbCrLf & "và " & (i - 3) & " chỗ nữa"
    Set c = hopGy.Controls("n_loi")
    If bao1 <> "" Then
        c.Caption = bao1
        c.ForeColor = MauDat
    ElseIf x = "" Then
        c.Caption = ""
    ElseIf i = 0 And CoOTrong(doanXem.Paragraphs(1)) Then
        c.Caption = "Còn ô trống, điền xong tool sẽ kiểm"
        c.ForeColor = MauPhu
    ElseIf i = 0 And Len(doanXem.Paragraphs(1).Range.Text) < 2 Then
        c.Caption = ""
    ElseIf i = 0 Then
        c.Caption = "Đoạn này đúng quy định"
        c.ForeColor = MauDat
    Else
        c.Caption = IIf(doanNay.Start <> doanXem.Start, "Đoạn vừa gõ, " & LCase$(tenDoan) & ": ", "Đoạn này: ") & i & " chỗ cần xem"
        c.ForeColor = MauSai
    End If
    hopGy.Controls("loi").Caption = s
    hopGy.DatNut "sua", "", suaDuoc
    hopGy.DatNut "bo", IIf(soHoanGy > 0, "Hoàn tác", "Bỏ qua"), i > 0 Or soHoanGy > 0
End Sub

Private Function SuaDuocGy(l As clsLoi) As Boolean
    If l.Ma = "phong_cu" Then Exit Function                   ' phải chuyển cả văn bản, dùng Xử lý văn bản
    If l.Ma = "chinh_ta" Then SuaDuocGy = (l.Dung <> "") Else SuaDuocGy = CoTheSua(Left$(CStr(doanXem.Paragraphs(1).Style), 4), l)
End Function

Private Sub SuaDoan()
    Dim doc As Document, l As clsLoi, dinhDang As New Collection, lyDo As String, n As Long, da As Long
    Set doc = doanXem.Document
    If doc.ProtectionType <> wdNoProtection Then
        Bao "Văn bản đang bị khóa chỉnh sửa. Vào tab Xem lại, bấm Hạn chế chỉnh sửa để mở khóa rồi thử lại."
        Exit Sub
    End If
    soHoanGy = 0
    For Each l In loiXem
        If l.Loai = "sai" Then dinhDang.Add l
    Next
    If dinhDang.Count > 0 Then
        lyDo = SuaLoi(doc, dinhDang, True)
        If lyDo = "" Then
            soHoanGy = 1
            da = dinhDang.Count
        End If
    End If
    For Each l In loiXem
        If lyDo = "" And l.Loai <> "sai" And SuaDuocGy(l) Then
            If l.Ma = "chinh_ta" Then
                n = 0
                lyDo = ThayChu(doc, l, l.Dung, 0, n)
                If lyDo = "" And n > 0 Then
                    soHoanGy = soHoanGy + 1
                    da = da + 1
                End If
            Else
                lyDo = SuaViecMot(doc, l)
                If lyDo = "" And daDoi Then
                    soHoanGy = soHoanGy + 1
                    da = da + 1
                End If
            End If
        End If
    Next
    chuHoanGy = TatCaChu(doc)
    Set loiXem = XetDoan(doanXem.Paragraphs(1))
    chuLucVao = doanNay.Paragraphs(1).Range.Text
    VeLoi IIf(loiXem.Count = 0 And da > 0, "Đã sửa " & da & " chỗ, đoạn này đúng quy định", "")
    If lyDo <> "" Then Bao lyDo
End Sub

Private Function SuaViecMot(doc As Document, l As clsLoi) As String
    Dim mot As New Collection
    mot.Add l
    SuaViecMot = SuaViec(doc, Left$(CStr(doanXem.Paragraphs(1).Style), 4), mot)
End Function

Private Sub HoanGoiY()
    Dim doc As Document
    Set doc = doanXem.Document
    If TatCaChu(doc) <> chuHoanGy Then
        soHoanGy = 0
        VeLoi
        Bao "Văn bản đã đổi sau lần sửa đó nên tool không hoàn tác hộ. Bấm Ctrl+Z để lùi từng bước."
        Exit Sub
    End If
    doc.Undo soHoanGy
    soHoanGy = 0
    Set loiXem = XetDoan(doanXem.Paragraphs(1))
    chuLucVao = doanNay.Paragraphs(1).Range.Text
    VeLoi
End Sub

Public Sub SuKienGoiY(f As frmHop, ByVal ten As String)
    Dim l As clsLoi
    If ten = "huy" Then
        If Not doanNay Is Nothing Then DatRieng doanNay.Document, False Else AnGoiY
        Exit Sub
    End If
    If doanXem Is Nothing Then Exit Sub
    If Not ConMo(doanXem.Document) Then Exit Sub
    Select Case ten
        Case "sua": SuaDoan
        Case "bo"
            If soHoanGy > 0 Then
                HoanGoiY
            Else
                For Each l In loiXem
                    boQuaGy.Add Array(doanXem.Paragraphs(1).Range, l.Ma & "|" & l.Ten)
                Next
                Set loiXem = XetDoan(doanXem.Paragraphs(1))
                VeLoi "Đã bỏ qua, không nhắc lại ở đoạn này"
            End If
    End Select
    If Not dangThu Then
        Application.Activate
        doanXem.Document.ActiveWindow.Activate
    End If
End Sub

Public Sub AnGoiY()
    On Error Resume Next
    If Not hopGy Is Nothing Then hopGy.Hide
End Sub

Public Sub DongGoiY()
    On Error Resume Next
    If Not hopGy Is Nothing Then
        hopGy.Thao
        Unload hopGy
    End If
    Set hopGy = Nothing
    Set doanNay = Nothing
    Set doanXem = Nothing
    Set vbBo = Nothing
End Sub

' ---------- Dùng cho phép thử ----------
Public Function GoiYDangBao() As String
    Dim l As clsLoi
    If loiXem Is Nothing Then Exit Function
    For Each l In loiXem
        GoiYDangBao = GoiYDangBao & l.Ma & ","
    Next
End Function

Public Function HopGoiY() As frmHop
    Set HopGoiY = hopGy
End Function

Public Sub DonThuGoiY()
    Dim i As Long
    DongGoiY
    Set boQuaGy = New Collection
    Set chonRieng = New Collection
    nghiToi = 0
    cheDoThu = "tudong"
    thuGy = False
End Sub
