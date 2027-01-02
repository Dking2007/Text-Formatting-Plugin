Option Explicit
' Nút Tự kiểm: chạy mọi chức năng trên văn bản tạm trong chính Word này rồi ghi kết quả ra một văn bản mới.
' Chỉ đụng vào văn bản do nó tạo, không ghi thông tin đơn vị hay từ điển.
Public dangThu As Boolean      ' đang tự kiểm: hộp thoại dựng đủ nhưng không hiện ra
Public thuGhi As String        ' các thông báo đáng lẽ hiện cho người dùng
Private tam As Document

Public Sub ChayTuKiem()
    Dim i As Long, kq As String, s As String, hong As Long, x As Variant, kh() As String, n As Long, bd As Double
    bd = Timer
    dangThu = True
    For i = 1 To 24
        Application.StatusBar = "ND30 đang tự kiểm, bước " & i & " trên 25"
        s = ThuBuoc(i)
        If s <> "" Then hong = hong + 1
        kq = kq & IIf(s = "", "Đạt: ", "LỖI: ") & TenBuoc(i) & IIf(s = "", "", ". " & s) & vbCr
    Next
    For Each x In Split(MoiKhung(), vbLf)
        kh = Split(x, "|")
        n = n + 1
        Application.StatusBar = "ND30 đang tự kiểm, bước 25 trên 25, khung thứ " & n
        s = ThuKhung(kh)
        If s <> "" Then
            hong = hong + 1
            kq = kq & "LỖI: khung " & kh(1) & ". " & s & vbCr
        End If
    Next
    kq = kq & "Đã thử " & n & " khung." & vbCr
    dangThu = False
    Application.StatusBar = "ND30 tự kiểm xong."
    Documents.Add.Content.Text = "ND30 " & PhienBan() & ", Word " & Application.Version & "." & Application.Build & vbCr & _
        IIf(hong = 0, "Tất cả đều đạt", hong & " chỗ lỗi") & ", mất " & CLng(Timer - bd) & " giây." & vbCr & kq
End Sub

Private Function TenBuoc(ByVal i As Long) As String
    TenBuoc = Choose(i, "mã hóa chữ Việt", "đọc số ra chữ", "hộp Tạo văn bản và Thông tin đơn vị", "chuẩn hóa và hoàn tác", _
        "nhận diện, dọn khoảng trắng, nối dòng", "gắn loại bằng tay", "đổi số tự động", "chuyển phông cũ", "hộp Kiểm tra", "hộp Soát chính tả", "độ dài đường kẻ", "sửa mục cần xem", "hộp công cụ", "Mẫu của tôi", "chữ vỡ và các bảng mã", "xử lý một lượt", "nhân bản, viện dẫn", "bộ chuẩn tự học", "xuất, nhập bộ khung", "gợi ý khi soạn", "trang bìa, gộp số đo", "soát mâu thuẫn, số trong bảng", "soát cả thư mục", "so hai bản")
End Function

Private Sub Can(ByVal dung As Boolean, ByVal s As String)
    If Not dung Then Err.Raise 1000, , s
End Sub

Private Sub DongTam()
    On Error Resume Next
    DongHop
    If Not tam Is Nothing Then tam.Close SaveChanges:=wdDoNotSaveChanges
    Set tam = Nothing
End Sub

Private Sub MoTam(ByVal chu As String)
    Set tam = Documents.Add
    tam.Content.Text = chu
    tam.Activate
    Can ActiveDocument.FullName = tam.FullName, "không mở được văn bản tạm"
End Sub

Private Function ThuBuoc(ByVal i As Long) As String
    Dim kq As String, p As Paragraph
    thuGhi = ""
    On Error GoTo Hong
    Select Case i
        Case 1
            Can V("") = "" And V(MaHoa("Đơn vị " & Chr$(126) & " ứng dụng")) = "Đơn vị " & Chr$(126) & " ứng dụng", "chữ đọc lại không khớp"
            Can KhongDau("Quyết ĐỊNH ử") = "quyet dinh u", "bỏ dấu sai"
        Case 2
            Can DocSo("1.250.000") = "Một triệu hai trăm năm mươi nghìn", DocSo("1.250.000")
            MoTam "1.250.000 đồng."
            tam.Range(0, 9).Select
            ChenSoBangChu
            Can Left$(tam.Content.Text, 66) = "1.250.000 đồng (Bằng chữ: Một triệu hai trăm năm mươi nghìn đồng).", tam.Content.Text
        Case 3
            MoTao
            MoDonVi 0
        Case 4: ThuChuan
        Case 5: ThuNhanDien
        Case 6
            MoTam "Giao Văn phòng thực hiện."
            Can GanTay(tam, tam.Paragraphs, "NoiDung") = "" And HeCua(tam) = "ND30", "không gắn được loại"
        Case 7: ThuDoiSo
        Case 8: ThuPhong
        Case 9
            MoCongVan
            LamSai
            For Each p In tam.Tables(1).Cell(1, 2).Range.Paragraphs
                If CStr(p.Style) = "ND30 TieuNgu" Then tam.Range(p.Range.Start, p.Range.End - 1).Text = "ĐỘC LẬP - TỰ DO - HẠNH PHÚC"
            Next
            tam.Content.InsertAfter "Gửi kèm số liệu"
            tam.Paragraphs(tam.Paragraphs.Count).Style = wdStyleNormal
            tam.Paragraphs(tam.Paragraphs.Count).Range.ListFormat.ApplyNumberDefault
            MoKiem False
        Case 10
            MoTam "Các nghành, các cấp trong nghành phối hợp thực hiện viêc này."
            MoChinhTa False
        Case 11: ThuKe
        Case 12: ThuViec
        Case 13: ThuCongCu
        Case 14: ThuMauRieng
        Case 15: ThuChuVo
        Case 16
            ThuXuLy
            ThuLoiCanBan
        Case 17: ThuLienKet
        Case 18: ThuHocLuat
        Case 19: ThuChiaSe
        Case 20: ThuGoiY
        Case 21: ThuBia
        Case 22
            ThuMauThuan
            DongTam
            ThuBangSo
        Case 23: ThuThuMuc
        Case 24: ThuSoSanh
    End Select
    kq = thuGhi
Xong:
    DongTam
    ThuBuoc = Trim$(Replace(kq, vbLf, " "))
    Exit Function
Hong:
    kq = Err.Description & ". " & thuGhi
    Resume Xong
End Function

' Thư mục có đủ loại file: đúng khung nhưng sai định dạng, chưa nhận diện, có mật khẩu, hỏng, file khóa của Word
Private Sub ThuBangSo()
    Dim l As clsLoi, t As Table, x As Variant, i As Long, lan As Long, s As String
    For lan = 1 To 3                     ' 1: bảng đúng, 2: tổng sai, 3: tổng sai, dòng tổng gộp bốn ô đầu
        If lan > 1 Then DongTam
        MoTam "Dự toán" & vbCr
        Set t = tam.Tables.Add(tam.Paragraphs(tam.Paragraphs.Count).Range, 4, 5)
        t.Borders.Enable = True
        i = 0
        For Each x In Split("TT|Tên hàng|Số lượng|Đơn giá|Thành tiền|1|Bàn|2|1.500.000|3.000.000|2|Ghế|10|250.000|2.500.000|Tổng cộng||||" & IIf(lan = 1, "5.500.000", "5.050.000"), "|")
            t.Range.Cells(i + 1).Range.Text = x
            i = i + 1
        Next
        If lan = 3 Then t.Cell(4, 1).Merge t.Cell(4, 4)
        Can GanTay(tam, tam.Range(0, 1).Paragraphs, "NoiDung") = "", "không gắn được loại"
        s = ""
        For Each l In KiemTraVanBan(tam)
            If l.Ma = "bang_tong" Or l.Ma = "bang_tich" Or l.Ma = "bang_ngang" Then s = s & "[" & l.Vung(1).Text & ": " & l.Dung & "]"
        Next
        Can s = IIf(lan = 1, "", "[5.050.000: Cộng lại được 5.500.000, lệch 450.000]"), "lần " & lan & ": " & s
    Next
End Sub

Private Sub ThuThuMuc()
    Dim fso As Object, d As String, x As Variant, truoc As String, s As String, loi As String, t As Table, cu As Document
    Set fso = CreateObject("Scripting.FileSystemObject")
    d = Environ$("TEMP") & "\ND30thử " & Format$(Now, "hhnnss")
    fso.CreateFolder d
    fso.CreateFolder d & "\con"
    On Error GoTo Hong
    MoCongVan
    LamSai
    tam.SaveAs2 FileName:=d & "\1 công văn sai.docx", FileFormat:=12, AddToRecentFiles:=False
    DongTam
    MoTam "Các nghành phối hợp thực hiện, họp ngày 30/02/2026."
    tam.SaveAs2 FileName:=d & "\2 chữ sai.docx", FileFormat:=12, AddToRecentFiles:=False
    DongTam
    MoTam "Có mật khẩu"
    tam.SaveAs2 FileName:=d & "\3 khóa.docx", FileFormat:=12, AddToRecentFiles:=False, Password:="abc"
    DongTam
    For Each x In Array("4 hỏng.docx", Chr$(126) & "$ khoa.docx", "ghi chu.txt")
        fso.CreateTextFile(d & "\" & x).Write "khong phai file Word"
    Next
    truoc = ChupTep(fso, d)
    Set cu = Documents.Add
    s = SoatThuMuc(d)
    Can s = "", s
    Can ActiveDocument.FullName <> cu.FullName, "không mở bảng kết quả"
    Set tam = ActiveDocument
    cu.Close SaveChanges:=wdDoNotSaveChanges
    Set cu = Nothing
    s = tam.Content.Text
    Can tam.Tables.Count = 1, "không có bảng kết quả"
    Set t = tam.Tables(1)
    Can t.Rows.Count = 5 And t.Columns.Count = 6, "bảng có " & t.Rows.Count & " hàng: " & Left$(s, 200)
    Can Val(t.Cell(2, 3).Range.Text) > 2 And InStr(1, t.Cell(2, 6).Range.Text, "Lề trái", vbBinaryCompare) > 0, "không thấy lỗi cài sẵn: " & t.Cell(2, 6).Range.Text
    Can InStr(1, t.Cell(3, 6).Range.Text, "nghành", vbBinaryCompare) > 0, "không thấy chữ sai: " & t.Cell(3, 6).Range.Text
    For Each x In Array(4, 5)
        Can InStr(1, t.Cell(x, 6).Range.Text, "Không mở được", vbBinaryCompare) = 1, "file hỏng hoặc có mật khẩu mà báo: " & t.Cell(x, 6).Range.Text
    Next
    Can tam.Hyperlinks.Count = 4 And InStr(1, s, "Có 1 thư mục con", vbBinaryCompare) > 0 And InStr(1, s, "Không đọc được: 2.", vbBinaryCompare) > 0, "dòng tổng kết sai: " & Left$(s, 400)
    Can ChupTep(fso, d) = truoc, "soát xong mà file bị đổi"
Xong:
    On Error Resume Next
    If Not cu Is Nothing Then cu.Close SaveChanges:=wdDoNotSaveChanges
    DongTam
    fso.DeleteFolder d, True
    On Error GoTo 0
    If loi <> "" Then Err.Raise 1000, , loi
    Exit Sub
Hong:
    loi = Err.Description
    Resume Xong
End Sub

Private Sub ThuSoSanh()
    Dim fso As Object, d As String, truoc As String, s As String, loi As String, t As Table, cu As Document, i As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    d = Environ$("TEMP") & "\ND30thử " & Format$(Now, "hhnnss")
    fso.CreateFolder d
    On Error GoTo Hong
    For i = 1 To 2
        MoTam "Điều 1. Phê duyệt kinh phí " & Choose(i, "125.000.000", "152.000.000") & " đồng." & vbCr & "Điều 2. Giao Văn phòng chủ trì thực hiện." & vbCr & _
            Choose(i, "Báo cáo trước ngày 15/3/2027.", "Báo cáo trước ngày 25/3/2027.") & vbCr & Choose(i, "Đoạn này chỉ có trong dự thảo.", "Tổng cộng")
        If i = 2 Then
            tam.TrackRevisions = True
            tam.Paragraphs(2).Range.Words(4).InsertBefore "không "
            tam.TrackRevisions = False
            tam.Paragraphs(1).Range.Font.Size = 20          ' chỉ đổi định dạng thì không được báo
        End If
        tam.SaveAs2 FileName:=d & "\" & Choose(i, "dự thảo.docx", "trình ký.docx"), FileFormat:=12, AddToRecentFiles:=False
        If i = 1 Then DongTam
    Next
    truoc = ChupTep(fso, d)
    Set cu = tam                    ' bản trình ký vẫn đang mở và có chữ chưa lưu
    cu.Content.InsertAfter " 9"
    s = SoSanhHai(d & "\dự thảo.docx", cu.FullName)
    Set tam = ActiveDocument
    Can s = "" And tam.FullName <> cu.FullName, "không mở bảng kết quả. " & s & thuGhi
    Can cu.Revisions.Count = 1 And Not cu.Saved, "bản đang mở bị đụng vào"
    Can tam.Tables.Count = 1, "không có bảng kết quả"
    Set t = tam.Tables(1)
    s = tam.Content.Text
    Can t.Rows.Count = 6 And InStr(1, s, "Đổi số, ngày: 2. Đổi chữ: 1. Thêm đoạn: 1. Bớt đoạn: 1.", vbBinaryCompare) > 0 And InStr(1, s, "Bản trình ký còn 1 chỗ", vbBinaryCompare) > 0, "tổng kết sai: " & s
    Can t.Cell(2, 2).Range.Text Like "Trang 1, Điều 1*" And t.Cell(2, 4).Range.Words(8).Font.StrikeThrough <> 0, "hàng đầu sai: " & t.Cell(2, 2).Range.Text & t.Cell(2, 4).Range.Text
    Can InStr(1, t.Cell(3, 5).Range.Text, "không", vbBinaryCompare) > 0 And InStr(1, s, "Tổng cộng 9", vbBinaryCompare) > 0, "sót chỗ đổi: " & s
    DongTam
    s = SoSanhHai(d & "\dự thảo.docx", d & "\DỰ THẢO.docx")
    Can s = "", "so một file với chính nó: " & s
    fso.CopyFile d & "\dự thảo.docx", d & "\bản sao.docx"
    s = SoSanhHai(d & "\dự thảo.docx", d & "\bản sao.docx")
    Can InStr(1, s, "Hai bản giống nhau", vbBinaryCompare) = 1, "hai bản giống nhau mà báo: " & s
    fso.DeleteFile d & "\bản sao.docx"
    MoTam "Điều 1. Bản thứ hai cũng đang mở."
    s = SoSanhHai(tam.FullName, cu.FullName)        ' cả hai bản đều đang mở thì có hai file tạm
    Can s = "" And ActiveDocument.FullName <> tam.FullName, "không so được hai bản đang mở: " & s
    ActiveDocument.Close SaveChanges:=wdDoNotSaveChanges
    Can Dir$(Environ$("TEMP") & "\ND30mau*.xml") = "", "còn sót file tạm chứa chữ của văn bản"
    Can ChupTep(fso, d) = truoc, "so xong mà file bị đổi"
Xong:
    On Error Resume Next
    DongTam
    If Not cu Is Nothing Then cu.Close SaveChanges:=wdDoNotSaveChanges
    fso.DeleteFolder d, True
    On Error GoTo 0
    If loi <> "" Then Err.Raise 1000, , loi
    Exit Sub
Hong:
    loi = Err.Description
    Resume Xong
End Sub

Private Function ChupTep(fso As Object, ByVal d As String) As String
    Dim x As Object
    For Each x In fso.GetFolder(d).Files
        ChupTep = ChupTep & MaHoa(x.Name) & "|" & x.Size & "|" & x.DateLastModified & vbLf
    Next
End Function

' Mục báo phải trỏ đúng chữ sai, kể cả trong bảng. Đoạn có trường thì được trỏ cả đoạn, không được trỏ lệch
Private Sub ThuMauThuan()
    Dim l As clsLoi, r As Range, thay As String, nhac As String, x As Variant
    MoTam "Kinh phí 1.250.000 đồng (bằng chữ: Một triệu hai trăm nghìn đồng)." & vbCr & "Họp ngày 30/02/2026." & vbCr & "Trang , hạn 31/6/2026." & vbCr & "Kinh phí 2.000 đồng (bằng chữ: Hai nghìn đồng), họp ngày 28/02/2026." & vbCr & "Báo cáo trước ngày 15/13/2026." & vbCr
    tam.Fields.Add tam.Range(tam.Paragraphs(3).Range.Start + 6, tam.Paragraphs(3).Range.Start + 6), wdFieldPage
    tam.Tables.Add tam.Paragraphs(tam.Paragraphs.Count).Range, 1, 2
    tam.Tables(1).Cell(1, 2).Range.Text = "Nộp ngày 31/4/2026"
    Can GanTay(tam, tam.Paragraphs, "NoiDung") = "", "không gắn được loại"
    For Each l In KiemTraVanBan(tam)
        If l.Ma = "tien_chu" Or l.Ma = "ngay_sai" Then
            nhac = nhac & "[" & l.Dang & ": " & l.Dung & "]"
            For Each r In l.Vung
                thay = thay & "[" & r.Text & "]"
            Next
        End If
    Next
    For Each x In Split("[1.250.000 đồng (bằng chữ: Một triệu hai trăm nghìn đồng)]|[30/02/2026]|31/6/2026|[31/4/2026]", "|")
        Can InStr(1, thay, x, vbBinaryCompare) > 0, "không trỏ tới " & x & ", chỉ có " & thay
    Next
    ' Hai ngày sai khác nhau phải ra hai mục, mỗi mục một lời nhắc
    For Each x In Split("[30/02/2026: Tháng 2 chỉ có 28 ngày]|[15/13/2026: Không có tháng 13]", "|")
        Can InStr(1, nhac, x, vbBinaryCompare) > 0, "thiếu lời nhắc " & x & ", chỉ có " & nhac
    Next
    Can InStr(1, thay, "2.000", vbBinaryCompare) = 0 And InStr(1, thay, "28/02", vbBinaryCompare) = 0, "báo oan: " & thay
End Sub

Private Sub MoCongVan()
    Dim x As Variant, kh() As String
    For Each x In Split(MoiKhung(), vbLf)
        If InStr(1, x, "|18-cong-van|", vbBinaryCompare) > 0 Then kh = Split(x, "|")
    Next
    Set tam = TaoVanBan(kh, "V/v thử add-in", "Sở A; Sở B", "VP", "GIÁM ĐỐC: Nguyễn Văn A", "Sở C; Sở D")
    tam.Activate
    Can ActiveDocument.FullName = tam.FullName, "không mở được văn bản tạm"
    Can InStr(1, TatCaChu(tam), "V/v thử add-in", vbBinaryCompare) > 0 And InStr(1, TatCaChu(tam), "V/v V/v", vbBinaryCompare) = 0, "trích yếu bị lặp V/v"
    Can InStr(1, TatCaChu(tam), "Nguyễn Văn A", vbBinaryCompare) > 0 And InStr(1, TatCaChu(tam), "- Sở B.", vbBinaryCompare) > 0 _
        And InStr(1, TatCaChu(tam), "- Sở D;", vbBinaryCompare) > 0, "chữ điền vào khung bị thiếu"
End Sub

Private Sub LamSai()
    tam.PageSetup.LeftMargin = MillimetersToPoints(10)
    tam.Content.Font.Name = "Arial"
    tam.Content.Font.Size = 20
End Sub

Private Function SoSai() As Long
    Dim l As clsLoi
    For Each l In KiemTraVanBan(tam)
        If l.Loai = "sai" Then SoSai = SoSai + 1
    Next
End Function

Private Sub ThuChuan()
    Dim truoc As Long, s As String
    MoCongVan
    LamSai
    truoc = SoSai()
    Can truoc > 2, "không thấy lỗi cài sẵn"
    s = SuaLoi(tam, KiemTraVanBan(tam))
    Can s = "", s
    Can SoSai() = 0, "sửa xong vẫn còn " & SoSai() & " lỗi"
    tam.Undo 1
    Can SoSai() = truoc, "hoàn tác một lần chưa trả lại như cũ"
End Sub

Private Sub ThuNhanDien()
    Dim n As Long, s As String, d As Long, x As Variant, ghi As New Collection
    MoTam "Căn cứ Luật Tổ chức chính quyền địa phương;" & vbCr & "Theo đề nghị của Chánh Văn phòng." & vbCr & "QUYẾT ĐỊNH:" & vbCr & _
        "Điều 1. Ban hành quy chế" & vbCr & "Giao Văn phòng  thực hiện." & vbCr & "Các đơn vị phối hợp thực hiện."
    tam.Paragraphs(4).Range.Font.Bold = True
    tam.Paragraphs(5).Range.Font.Underline = wdUnderlineSingle
    s = NhanDienVanBan(tam, n)
    Can s = "", s
    Can tam.Paragraphs(5).Range.Font.Underline = wdUnderlineSingle, "mất gạch chân"
    Can n = 6 And HeCua(tam) = "ND30", "chỉ nhận ra " & n & " trên 6 đoạn"
    n = 0
    s = DonVanBan(tam, n)
    Can s = "", s
    Can n = 1 And InStr(tam.Content.Text, "  ") = 0, "chưa dọn hết khoảng trắng"
    d = tam.Paragraphs.Count
    s = NoiDong(tam, tam.Range(tam.Paragraphs(5).Range.Start, tam.Paragraphs(6).Range.End))
    Can s = "", s
    Can tam.Paragraphs.Count = d - 1, "không nối được dòng"
    DongTam
    MoTam "UBND TỈNH MẪU" & vbTab & "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" & vbCr & "SỞ THÍ DỤ          Độc lập - Tự do - Hạnh phúc" & vbCr & _
        "Số: 15/STD-VP" & vbTab & "Hà Nội, ngày 15 tháng 5 năm 2026" & vbCr & "Kính gửi: Văn phòng" & vbCr & "Hết./."
    s = tam.Content.Text
    Can NhanDienVanBan(tam, n) = "", "không dựng được bảng khối đầu"
    Can tam.Tables.Count = 1 And n = 8, "khối đầu gõ bằng tab chỉ nhận ra " & n & " trên 8 đoạn"
    tam.Undo 1
    Can tam.Content.Text = s, "hoàn tác chưa trả lại khối đầu gõ bằng tab"
    DongTam
    ' Gõ chữ thường hết vẫn phải nhận ra, rồi viết hoa đúng chỗ
    MoTam "Ubnd tỉnh mẫu" & vbTab & "Cộng hòa xã hội chủ nghĩa Việt Nam" & vbCr & "Sở Nội vụ" & vbTab & "Độc lập - Tự do - Hạnh phúc" & vbCr & _
        "Số: 05/qđ-snv" & vbTab & "Hà Nội, ngày 15 tháng 5 năm 2026" & vbCr & "Quyết định" & vbCr & "V/v ban hành quy chế." & vbCr & "giám đốc sở nội vụ" & vbCr & _
        "Căn cứ Luật Lưu trữ;" & vbCr & "Theo đề nghị của Chánh Văn phòng." & vbCr & "Quyết định :" & vbCr & "Điều 1 : Ban hành quy chế."
    s = tam.Content.Text
    d = 0
    XuLyHet tam, "", ghi, d
    For Each x In Array("CoQuanChuQuan|UBND TỈNH MẪU", "CoQuanBanHanh|SỞ NỘI VỤ", "SoKyHieu|Số: 05/QĐ-SNV", "TenLoai|QUYẾT ĐỊNH", "TrichYeu|Về việc ban hành quy chế", _
            "ThamQuyen|GIÁM ĐỐC SỞ NỘI VỤ", "LenhBanHanh|QUYẾT ĐỊNH:", "NoiDung|Điều 1. Ban hành quy chế.")
        If DoanCua(Split(x, "|")(0)) Is Nothing Then
            Can False, "gõ chữ thường thì không nhận ra " & x
        Else
            Can ChuTrong(DoanCua(Split(x, "|")(0)).Range.Text) Like Split(x, "|")(1) & "*", "gõ chữ thường: " & ChuTrong(DoanCua(Split(x, "|")(0)).Range.Text) & ", phải là " & x
        End If
    Next
    Can DoanCua("ThamQuyen").Alignment = wdAlignParagraphCenter And DoanCua("LenhBanHanh").Alignment = wdAlignParagraphCenter, "thẩm quyền, QUYẾT ĐỊNH: chưa canh giữa"
    tam.Undo d
    Can tam.Content.Text = s, "hoàn tác chưa trả lại văn bản gõ chữ thường"
    DongTam
    ' Chân trang gõ tay "Trang 1/3" và đoạn thưa đoạn sít
    MoTam "Căn cứ Luật Lưu trữ;" & vbCr & "QUYẾT ĐỊNH:" & vbCr & "Điều 1. Ban hành quy chế." & vbCr & "Các đơn vị phối hợp thực hiện đúng thời hạn đã giao." & vbCr & "Văn phòng theo dõi."
    Can NhanDienVanBan(tam, n) = "", "không nhận diện được văn bản thử giãn dòng"
    tam.Paragraphs(5).Range.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
    tam.Paragraphs(4).PageBreakBefore = True
    tam.Sections(1).Footers(1).Range.Text = "Trang 1/3"
    tam.Repaginate
    s = TatCaChu(tam)
    d = 0
    XuLyHet tam, "", ghi, d
    Can tam.Paragraphs(5).LineSpacing = tam.Paragraphs(4).LineSpacing, "giãn dòng còn lệch: " & tam.Paragraphs(5).LineSpacing & " và " & tam.Paragraphs(4).LineSpacing
    Can ChuTrong(tam.Sections(1).Footers(1).Range.Text) = "" And tam.Sections(1).Headers(1).Range.Fields.Count = 1, "số trang gõ tay chưa thành số tự động"
    tam.Undo d
    Can TatCaChu(tam) = s And tam.Paragraphs(5).LineSpacingRule = wdLineSpace1pt5, "hoàn tác chưa trả lại số trang gõ tay, giãn dòng"
    Can Not SoTrangTay("Công ty 1/3") And Not SoTrangTay("2026") And Not SoTrangTay("") And SoTrangTay("- 2 -"), "nhận nhầm số trang gõ tay"
    DongTam
    MoTam "Giao Văn phòng thực hiện./." & vbCr & "Nơi nhận:" & vbTab & vbTab & "GIÁM ĐỐC" & vbCr & "- Như trên;" & vbCr & "- Lưu: VT." & vbCr & vbCr & _
        vbTab & vbTab & "NGUYỄN VĂN A"
    s = tam.Content.Text
    Can NhanDienVanBan(tam, n) = "", "không dựng được bảng khối ký"
    Can tam.Tables.Count = 1 And Not DoanCua("ChucVu") Is Nothing And Not DoanCua("HoTen") Is Nothing And n = 6, "khối ký gõ bằng tab chỉ nhận ra " & n & " trên 6 đoạn"
    tam.Undo 1
    Can tam.Content.Text = s, "hoàn tác chưa trả lại khối ký gõ bằng tab"
    DongTam
    MoTam "Giao Văn phòng thực hiện./." & vbCr & "GIÁM ĐỐC" & vbCr & vbCr & "Nguyễn Văn A" & vbCr & "Nơi nhận:" & vbCr & "- Như trên;" & vbCr & "- Lưu: VT."
    tam.Range(tam.Paragraphs(2).Range.Start, tam.Paragraphs(4).Range.End).ParagraphFormat.Alignment = wdAlignParagraphCenter
    s = tam.Content.Text
    Can NhanDienVanBan(tam, n) = "", "không xếp được Nơi nhận nằm dưới khối ký"
    Can tam.Tables.Count = 1 And n = 6, "Nơi nhận nằm dưới khối ký chỉ nhận ra " & n & " trên 6 đoạn"
    tam.Undo 1
    Can tam.Content.Text = s, "hoàn tác chưa trả lại Nơi nhận nằm dưới khối ký"
    MoDau tam, "Thử làm lệch chữ"         ' chữ lệch thì phải tự trả lại
    tam.Range(0, 4).Delete
    daDoi = True
    Can KetThuc(tam, "", False) <> "" And tam.Content.Text = s, "chữ lệch mà không tự hoàn tác"
End Sub

' Lưu, dùng, xuất, nhập một mẫu thử rồi xóa hết, không đụng tới mẫu của người dùng
Private Sub ThuMauRieng()
    Dim s As String, id As String, id2 As String, tep As String, tep2 As String, d As Document, loi As String, n As Long, bo As Collection, x As Variant, bang() As String
    DonMauThu
    MoTam "Họ tên: Trần Thị Thử" & vbCr & "Giao bà Trần Thị Thử thực hiện." & vbCr & "Hết."
    tam.Range(8, 20).Font.Bold = True
    s = tam.Content.Text
    tep = Environ$("TEMP") & "\ND30thumau.dotx"
    On Error GoTo Hong
    MoLuuMau
    Can tam.Content.Text = s And tam.ContentControls.Count = 0, "lưu mẫu làm đổi văn bản gốc"
    id = MauTrungTen(TEN_THU())
    Can id <> "", "không lưu được mẫu"
    MoMau
    Set d = ActiveDocument
    Can d.FullName <> tam.FullName, "không tạo được văn bản từ mẫu"
    Can d.Content.Text = "Họ tên: Lê Văn Mới" & vbCr & "Giao bà Lê Văn Mới thực hiện." & vbCr & "Hết." & vbCr, "tạo từ mẫu ra: " & d.Content.Text
    Can d.Range(8, 18).Font.Bold = True And d.Range(20, 22).Font.Bold = False, "chữ điền vào mất kiểu đậm"
    Can DocGiaTri(id, "Họ tên") = "Lê Văn Mới", "không nhớ giá trị đã điền"
    s = LuuMau(tam, New Collection, id, TEN_THU(), "", "")      ' văn bản tạo từ mẫu còn mở vẫn phải thay được mẫu
    Can s = "", s
    s = LuuMau(d, New Collection, id, TEN_THU(), "", "")
    Can s = "", s
    d.Close SaveChanges:=wdDoNotSaveChanges
    Set d = Nothing
    Can TenCacO(id).Count = 0, "thay mẫu chưa ăn"
    XoaMau id
    MoLuuMau
    id = MauTrungTen(TEN_THU())
    Set d = Documents.Open(FileName:=DuongMau(id), AddToRecentFiles:=False)      ' sửa chính file mẫu rồi lưu đè
    d.Content.InsertAfter "Thêm."
    s = LuuMau(d, CacCho(d), id, TEN_THU(), "", "")
    Set d = Nothing
    Can s = "", s
    Can TenCacO(id).Count = 1, "lưu đè mẫu làm mất ô"
    XuatMau id, tep
    id2 = NhapMot(tep)
    Can id2 <> "" And id2 <> id And DocGiaTri(id2, "Họ tên") = "", "nhập mẫu trùng tên chưa giữ được cả hai"
    XoaMau id2
    Kill tep
    tep = Environ$("TEMP") & "\ND30thumau.docx"
    n = XuatBo(tep)
    Can n = DsMau().Count, "xuất bộ thiếu mẫu"
    Set d = MoTepMau(tep)
    Set bo = MauTrongBo(d)
    d.Close SaveChanges:=wdDoNotSaveChanges
    Can bo.Count = n, "bộ mẫu đọc lại thiếu"
    n = 0
    For Each x In bo
        Set d = MoMauTrongBo(x)
        If DocBien(d, "ND30_mau_ten") = TEN_THU() Then n = CacCho(d).Count
        NhanTep d, MaMoi(), TEN_THU() & " bộ", ""
        Set d = Nothing
        XoaMau MauTrungTen(TEN_THU() & " bộ")
    Next
    Can n = 2, "mẫu lấy từ bộ có " & n & " ô"
    ReDim bang(1 To 3, 1 To 2)
    bang(1, 1) = "Cột khác"
    bang(1, 2) = "họ tên"
    bang(3, 2) = "Thu/Loat"
    tep2 = Environ$("TEMP") & "\ND30thu "
    Can TaoHangLoat(id, bang, tep2) = 1, "tạo hàng loạt sai số văn bản"
    tep2 = tep2 & "001 Thu-Loat.docx"
    Can Dir$(tep2) <> "", "tạo hàng loạt không ra file"
    Kill tep2
    tam.Activate
    s = tam.Range(0, 20).Text
    MoDoan
    Can Right$(tam.Content.Text, 21) = s & vbCr, "chèn đoạn sai: " & tam.Content.Text
Xong:
    On Error Resume Next
    Kill tep
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    DonMauThu
    On Error GoTo 0
    If loi <> "" Then Err.Raise 1000, , loi
    thuGhi = ""                          ' lời báo đã lưu mẫu là bình thường
    Exit Sub
Hong:
    loi = Err.Description & " " & thuGhi
    Resume Xong
End Sub

Private Sub DonMauThu()
    Dim x As Variant
    For Each x In DsMau()
        If Left$(x(1), Len(TEN_THU())) = TEN_THU() Then XoaMau x(0)
    Next
End Sub

Private Sub ThuDoiSo()
    Dim n As Long, s As String
    MoTam "Mục đích" & vbCr & "Yêu cầu"
    tam.Content.ListFormat.ApplyNumberDefault
    tam.Range(0, 8).Font.Name = "Arial"      ' dấu cuối đoạn vẫn mang phông khác
    s = DoiSoTuDong(tam, n)
    Can s = "", s
    Can n = 2 And tam.Content.Text Like "1* Mục đích" & vbCr & "2* Yêu cầu*", "số sau khi đổi: " & tam.Content.Text
    Can tam.Paragraphs(1).Range.Characters(1).Font.Name = "Arial", "số không cùng phông với chữ"
End Sub

Private Function LoiKe() As String
    Dim l As clsLoi
    For Each l In KiemTraVanBan(tam)
        If l.Ma = "ke" Then LoiKe = LoiKe & l.Loai & " " & l.Ten & " " & l.Dang & ". "
    Next
End Function

Private Function CoLoi(ByVal ma As String) As Boolean
    Dim l As clsLoi
    For Each l In KiemTraVanBan(tam)
        If l.Ma = ma Then CoLoi = True
    Next
End Function

Private Function DoanCua(ByVal ten As String) As Paragraph
    Dim p As Paragraph
    For Each p In tam.Paragraphs
        If CStr(p.Style) = "ND30 " & ten Then
            Set DoanCua = p
            Exit Function
        End If
    Next
End Function

Private Sub ThuBoCuc()
    Dim p As Paragraph, s As String, i As Long
    MoCongVan
    Can Not CoLoi("bo_cuc"), "khung đúng mẫu mà báo sai bố cục"
    For i = 1 To 5
        Select Case i
            Case 1: DoanCua("KinhGui").SpaceBefore = 0
            Case 2: DoanCua("DiaDanh").SpaceBefore = 30
            Case 3: DoanCua("TrichYeuCongVan").SpaceBefore = 0
            Case 4: DoanCua("NoiNhan").SpaceBefore = 30
            Case 5: DoanCua("KinhGuiMuc").LeftIndent = 0
        End Select
        Can CoLoi("bo_cuc"), "không thấy lỗi bố cục số " & i
        s = SuaLoi(tam, KiemTraVanBan(tam))
        Can s = "" And Not CoLoi("bo_cuc"), "chưa sửa được bố cục số " & i & ": " & s
    Next
    tam.Undo 1
    Can CoLoi("bo_cuc"), "hoàn tác chưa trả lại bố cục"
End Sub

Private Sub ThuKe()
    Dim p As Paragraph, ten As Paragraph, sh As Shape, s As String, x As Double, n As Long, r As Range
    Can GiuTen("SỞ THÍ DỤ") = "SỞ THÍ DỤ" And GiuTen("UBND THÀNH PHỐ HỒ CHÍ MINH") = "UBND THÀNH PHỐ HỒ" & ChrW(160) & "CHÍ" & ChrW(160) & "MINH", "giữ liền tên riêng sai"
    MoCongVan
    ' Tên dài phải xuống dòng thì "VĂN MẪU" nằm trọn ở dòng dưới
    tam.SelectContentControlsByTag("co_quan_chu_quan")(1).Range.Text = "CÔNG TY BÁNH KẸO VĂN MẪU"
    Can DonVanBan(tam, n) = "" And n = 1, "không giữ liền được tên cơ quan: " & n
    Set r = tam.SelectContentControlsByTag("co_quan_chu_quan")(1).Range
    Can r.Text = "CÔNG TY BÁNH KẸO VĂN" & ChrW(160) & "MẪU", "tên cơ quan bị đổi: " & r.Text
    Can r.Characters(18).Information(wdVerticalPositionRelativeToPage) > r.Characters(1).Information(wdVerticalPositionRelativeToPage) + 4, "VĂN MẪU chưa xuống dòng cùng nhau"
    ' "SỞ THÍ DỤ" đậm cỡ 13 rộng 66,5 pt, tính từ file phông, nên kẻ 40% phải dài 26,6 pt
    tam.SelectContentControlsByTag("co_quan_ban_hanh")(1).Range.Text = "SỞ THÍ DỤ"
    DuyetKe tam, "ND30", Nothing
    Can LoiKe() = "", LoiKe()
    For Each p In tam.Tables(1).Cell(1, 1).Range.Paragraphs
        If CStr(p.Style) = "ND30 CoQuanBanHanh" Then Set ten = p
    Next
    Set p = ten.Next
    p.LeftIndent = 0                              ' viền đoạn dài hết ô
    p.RightIndent = 0
    Can Left$(LoiKe(), 4) = "sai ", "không thấy viền đoạn dài quá"
    s = SuaLoi(tam, KiemTraVanBan(tam))
    Can s = "" And LoiKe() = "", "chưa sửa được viền đoạn: " & s & LoiKe()
    x = tam.Tables(1).Cell(1, 1).Width - p.LeftIndent - p.RightIndent
    Can x > 25.5 And x < 27.7, "viền đoạn dài " & Round(x, 1) & " pt, phải là 26,6"
    p.Format.Borders(wdBorderTop).LineStyle = wdLineStyleNone
    Can Left$(LoiKe(), 4) = "xem ", "không báo khi thiếu đường kẻ"
    p.Range.InsertBefore "-----"
    Can InStr(1, LoiKe(), "sai kiểu -----", vbBinaryCompare) > 0, "không nhận ra dãy gạch gõ tay: " & LoiKe()
    tam.Range(p.Range.Start, p.Range.Start + 5).Delete
    ten.Range.Font.Underline = wdUnderlineSingle
    Can InStr(1, LoiKe(), "sai kiểu Gạch chân", vbBinaryCompare) > 0, "không nhận ra gạch chân: " & LoiKe()
    ten.Range.Font.Underline = wdUnderlineNone
    Set sh = tam.Shapes.AddLine(0, 0, 200, 0, ten.Range)     ' nét vẽ rời dài hết ô
    sh.RelativeHorizontalPosition = 2
    sh.RelativeVerticalPosition = 2
    sh.Left = 5
    sh.Top = 18
    Can Left$(LoiKe(), 4) = "sai ", "không nhận ra nét vẽ: " & LoiKe()
    s = SuaLoi(tam, KiemTraVanBan(tam))
    Can s = "" And LoiKe() = "" And sh.Width > 25.5 And sh.Width < 27.7, "chưa sửa đúng nét vẽ: " & s & LoiKe() & Round(sh.Width, 1)
    tam.Undo 1
    Can sh.Width > 190, "hoàn tác chưa trả lại nét vẽ"
    tam.Tables(1).Columns(1).Width = MillimetersToPoints(80)
    tam.Tables(1).Columns(2).Width = MillimetersToPoints(80)
    Can CoLoi("mot_dong"), "không thấy Quốc hiệu bị rớt dòng"
    s = SuaLoi(tam, KiemTraVanBan(tam))
    Can s = "" And Not CoLoi("mot_dong"), "Quốc hiệu vẫn rớt dòng: " & s
    x = sh.Left + sh.Width / 2 - tam.Tables(1).Cell(1, 1).Width / 2
    Can Abs(x) < 6, "đường kẻ lệch khỏi giữa ô " & Round(x, 1) & " pt"
    tam.Undo 1
    Can CoLoi("mot_dong"), "hoàn tác chưa trả lại cột cũ"
    ThuBoCuc
End Sub

Private Sub ThuViec()
    Dim s As String, truoc As String, ds As Collection, l As clsLoi, n As Long
    Can ChuDung("ND30", "ngay", "Hà Nội, ngày 6 tháng 1 năm 2026") = "Hà Nội, ngày 06 tháng 01 năm 2026", "thêm số 0 sai"
    Can ChuDung("ND30", "ngay", "Hà Nội, ngày 15 tháng 12 năm 2026") = "", "đổi cả ngày đã đúng"
    Can ChuDung("ND30", "phay", "Hà Nội ngày 06") = "Hà Nội, ngày 06", "thêm dấu phẩy sai"
    Can ChuDung("ND30", "so_cv", "Số: 07/CV-STD") = "Số: 07/STD", "bỏ chữ CV sai"
    Can ChuDung("ND30", "luu", "- Lưu VT, VP") = "- Lưu: VT, VP", "sửa dòng Lưu sai"
    Can ChuDung("ND30", "ten_hoa", "NGUYỄN VĂN ĐỨC") = "Nguyễn Văn Đức", "viết lại họ tên sai"
    Can ChuDung("ND30", "ket", "Đề nghị thực hiện.") = "Đề nghị thực hiện./.", "dấu kết thúc sai"
    Can ChuDung("ND30", "so_cv", "Số:  7 / CV-STD") = "Số: 7/STD" And GonSo("Số:       /QĐ-STD") = "Số:       /QĐ-STD", "gọn số ký hiệu sai"
    Can DiaDanhHoa("thành phố hồ chí minh, ngày 6") = "Thành phố Hồ Chí Minh, ngày 6" And DiaDanhHoa("Hà Nội, ngày 6") = "Hà Nội, ngày 6", "viết hoa địa danh sai"
    Can KinhGuiDung("KÍNH GỬI:  Các phòng") = "Kính gửi: Các phòng" And KinhGuiDung("Kính gửi:") = "Kính gửi:", "sửa Kính gửi sai"
    Can ChuDung("ND30", "ky_cham", "TL GIÁM ĐỐC") = "TL. GIÁM ĐỐC" And ChuDung("ND30", "ten_hoa", "ThS. NGUYỄN VĂN A") = "ThS. Nguyễn Văn A", "sửa khối ký sai"
    MoTam "Theo nghị định số 30/2020/NĐ-CP, văn phòng tại hà nội đã nộp báo cáo. các phòng xem lại:" & vbCr & "a) rà soát hồ sơ tại Hà Nội;"
    Set ds = SoatVanBan(tam, "|")
    s = ""
    truoc = SuaHetChu(tam, ds, "|", s)
    Can truoc = "", truoc
    Can tam.Content.Text = "Theo Nghị định số 30/2020/NĐ-CP, văn phòng tại Hà Nội đã nộp báo cáo. Các phòng xem lại:" & vbCr & "a) Rà soát hồ sơ tại Hà Nội;" & vbCr, "viết hoa: " & tam.Content.Text
    DongTam
    MoTam "ĐỘC LẬP - TỰ DO - HẠNH PHÚC" & vbCr & "Hà Nội ngày 6 tháng 1 năm 2026" & vbCr & "Hết."
    s = GanTay(tam, tam.Range(0, 5).Paragraphs, "TieuNgu") & GanTay(tam, tam.Paragraphs(2).Range.Paragraphs, "DiaDanh")
    Can s = "", s
    truoc = tam.Content.Text
    s = SuaViec(tam, "ND30", KiemTraVanBan(tam))
    Can s = "", s
    Can tam.Content.Text = "Độc lập - Tự do - Hạnh phúc" & vbCr & vbCr & "Hà Nội, ngày 06 tháng 01 năm 2026" & vbCr & "Hết." & vbCr, tam.Content.Text
    Can LoiKe() = "", "đường kẻ mới vẽ: " & LoiKe()
    tam.Undo 1
    Can tam.Content.Text = truoc, "hoàn tác một lần chưa trả lại chữ cũ"
    DongTam
    MoTam "  Gửi báo cáo về  Văn phòng   Sở trước ngày 25." & vbCr & "Hết./."
    s = GanTay(tam, tam.Range.Paragraphs, "NoiDung")
    Can s = "", s
    truoc = tam.Content.Text
    tam.Range(16, 19).Font.Bold = True
    Set ds = KiemTraVanBan(tam)
    For Each l In ds
        If l.Ma = "cach_doi" Then n = l.Vung.Count
    Next
    Can n = 2, "thấy " & n & " chỗ thừa dấu cách, phải là 2"
    s = SuaViec(tam, "ND30", ds)
    Can s = "", s
    Can tam.Content.Text = "Gửi báo cáo về Văn phòng Sở trước ngày 25." & vbCr & "Hết./." & vbCr, "sửa dấu cách thừa: " & tam.Content.Text
    tam.Undo 1
    Can tam.Content.Text = truoc, "hoàn tác dấu cách chưa đúng"
End Sub

' Chạy một công cụ trên văn bản tạm, đòi phải có thay đổi
Private Sub Chay(ByVal ma As String)
    Dim doi As Boolean, s As String
    s = ChayCongCu(tam, ma, doi)
    Can doi, "công cụ " & ma & " không làm được: " & s
End Sub

Private Sub ThuCongCu()
    Dim t As Table, s As String, i As Long, doi As Boolean, ds As Collection, truoc As String
    MoTam "NGUYỄN VĂN ĐỨC báo cáo ""tình hình"" và 5"" ống." & vbCr & _
        "Theo quy định tại khoản 2 Điều 5 của Nghị định này thì ngày 06 tháng 01 phải nộp 500 triệu đồng tiền mặt." & vbCr & "Đoạn sau bảng."
    tam.Range(0, 14).Select
    Chay "tu"
    Can Left$(tam.Content.Text, 14) = "Nguyễn Văn Đức", "viết hoa đầu mỗi chữ: " & Left$(tam.Content.Text, 14)
    tam.Range(0, 14).Select
    Chay "hoa"
    Can Left$(tam.Content.Text, 14) = "NGUYỄN VĂN ĐỨC", "viết hoa: " & Left$(tam.Content.Text, 14)
    tam.Undo 1
    Can Left$(tam.Content.Text, 14) = "Nguyễn Văn Đức", "hoàn tác viết hoa chưa đúng"
    Chay "ngoac"
    Can InStr(1, tam.Content.Text, ChrW(8220) & "tình hình" & ChrW(8221) & " và 5"" ống", vbBinaryCompare) > 0, "ngoặc kép: " & tam.Paragraphs(1).Range.Text
    Chay "dinh"
    s = tam.Paragraphs(2).Range.Text
    Can InStr(1, s, "khoản" & ChrW(160) & "2 Điều" & ChrW(160) & "5 của", vbBinaryCompare) > 0 And InStr(1, s, "500" & ChrW(160) & "triệu đồng", vbBinaryCompare) > 0, "giữ số: " & s
    tam.Paragraphs(1).Range.Font.Color = 255
    tam.Paragraphs(1).Range.HighlightColorIndex = 7
    Chay "web"
    Can tam.Paragraphs(1).Range.Font.Color = wdColorAutomatic And tam.Paragraphs(1).Range.HighlightColorIndex = 0, "chưa bỏ hết màu"
    tam.Paragraphs(2).Range.InsertParagraphAfter
    Set t = tam.Tables.Add(tam.Paragraphs(3).Range, 3, 3)
    t.Borders.Enable = True
    For i = 1 To 9
        t.Range.Cells(i).Range.Text = Choose(i, "STT", "Tên", "Tiền", "1", "Bàn", "1.250.000", "2", "Ghế 2 chỗ", "300.000")
    Next
    t.AllowAutoFit = False
    For i = 1 To 3
        t.Columns(i).Width = 220
    Next
    tam.Range(0, 0).Select
    t.Cell(2, 2).Range.Font.Name = "Arial"
    t.Cell(3, 2).Range.Font.Size = 17
    t.Cell(3, 2).Range.ParagraphFormat.Alignment = 2
    s = XetBang(t, False)
    Can InStr(1, s, "Lẫn phông", vbBinaryCompare) > 0 And InStr(1, s, "Nhiều cỡ", vbBinaryCompare) > 0 And InStr(1, s, "Căn lề", vbBinaryCompare) > 0, "không thấy bảng lệch: " & s
    s = XetBang(t, True)
    Can XetBang(t, False) = "", "sửa bảng xong vẫn còn: " & XetBang(t, False)
    t.AllowAutoFit = False
    t.Columns(1).Width = 600
    Can TranLe(t), "không thấy bảng tràn lề"
    VuaLe t
    Can Not TranLe(t), "sửa xong bảng vẫn tràn lề"
    Chay "bang_vua"
    tam.Repaginate
    With tam.Sections(1).PageSetup
        Can Abs(t.Cell(1, 1).Width + t.Cell(1, 2).Width + t.Cell(1, 3).Width - (.PageWidth - .LeftMargin - .RightMargin)) < 15, "bảng rộng " & (t.Cell(1, 1).Width + t.Cell(1, 2).Width + t.Cell(1, 3).Width) & " pt, chưa vừa khổ"
    End With
    Chay "bang_tieude"
    Chay "bang_dep"
    Can t.Rows(1).HeadingFormat <> 0 And t.Rows(2).AllowBreakAcrossPages = 0, "chưa lặp tiêu đề bảng"
    Can t.Cell(1, 2).Range.ParagraphFormat.Alignment = 1 And t.Cell(2, 1).Range.ParagraphFormat.Alignment = 1 And t.Cell(2, 3).Range.ParagraphFormat.Alignment = 2 _
        And t.Cell(3, 2).Range.ParagraphFormat.Alignment <> 2, "căn chữ trong bảng sai"
    Chay "so_trang"
    Can tam.Sections(1).Headers(1).Range.Fields.Count = 1 And tam.Sections(1).PageSetup.DifferentFirstPageHeaderFooter <> 0, "số trang chưa đúng chỗ"
    s = tam.Content.Text
    t.Range.Select
    Chay "ngang"
    Can tam.Sections.Count = 3, "có " & tam.Sections.Count & " phần trang, phải là 3"
    Can tam.Sections(1).PageSetup.Orientation = 0 And tam.Sections(2).PageSetup.Orientation = 1 And tam.Sections(3).PageSetup.Orientation = 0, "sai hướng trang"
    Can tam.Sections(2).Range.Tables.Count = 1 And tam.Sections(2).Headers(1).Range.Fields.Count = 1, "bảng hoặc số trang không nằm ở trang ngang"
    tam.Undo 1
    Can tam.Sections.Count = 1 And tam.Content.Text = s, "hoàn tác trang ngang chưa đúng"
    tam.Content.InsertAfter " Gõ tiếp."          ' hoàn tác xong vẫn phải soạn tiếp được
    tam.Repaginate
    Can Right$(tam.Content.Text, 10) = " Gõ tiếp." & vbCr, "hoàn tác xong không gõ tiếp được"
    tam.Range(tam.Content.End - 1, tam.Content.End - 1).InsertBreak wdPageBreak
    tam.Repaginate
    DongTam
    MoTam "Đoạn cuối." & vbCr & vbCr & vbCr & " "
    s = "Đoạn cuối." & vbCr
    tam.Range(tam.Paragraphs(3).Range.Start, tam.Paragraphs(3).Range.Start).InsertBreak wdPageBreak
    tam.Repaginate
    Set ds = New Collection
    KiemTrangCuoi ds, tam
    Can CoMuc(ds, "trang_trang|Trang trắng ở cuối"), "không thấy trang trắng ở cuối"
    truoc = SuaViec(tam, "ND30", ds)
    Can truoc = "" And tam.Content.Text = s, "Kiểm tra sửa trang trắng sai: " & truoc
    Set ds = New Collection
    KiemTrangCuoi ds, tam
    Can ds.Count = 0, "sửa xong vẫn báo trang trắng"
    tam.Undo 1
    Chay "trang_trang"
    Can tam.Content.Text = s, "cuối văn bản còn: " & MaHoa(Right$(tam.Content.Text, 12))
    tam.Comments.Add tam.Range(0, 5), "ghi chú"
    s = ChayCongCu(tam, "soat_gui", doi)
    Can InStr(1, s, "1 ghi chú", vbBinaryCompare) > 0 And Not doi, s
    tam.TrackRevisions = True
    tam.Range(0, 0).InsertBefore "Thêm "
    tam.Range(tam.Content.End - 4, tam.Content.End - 2).Delete
    tam.TrackRevisions = False
    s = tam.Content.Text
    Chay "don_gui"
    Can tam.Comments.Count = 0 And tam.Revisions.Count = 0, "chưa hết sửa đổi, ghi chú"
    tam.Undo 1
    Can tam.Comments.Count = 1 And tam.Revisions.Count = 2 And tam.Content.Text = s, "hoàn tác chấp nhận sửa đổi chưa đúng"
    tam.Sections(1).Footers(1).Range.Text = "Trang "
    tam.Fields.Add tam.Sections(1).Footers(1).Range.Characters.Last, wdFieldPage
    Can InStr(1, TatCaChu(tam), "Trang 1", vbBinaryCompare) = 0, "số trang tự đổi bị tính là chữ"
    Can Right$(TenPdf(tam), 4) = ".pdf", TenPdf(tam)
    DongTam
    MoTam "Mở đầu." & vbCr & "Điều 1. Phạm vi" & vbCr & "Nội dung." & vbCr & "Điều 2. Hiệu lực" & vbCr & "Nội dung hai."
    s = GanTay(tam, tam.Paragraphs(2).Range.Paragraphs, "Dieu") & GanTay(tam, tam.Paragraphs(4).Range.Paragraphs, "Dieu")
    Can s = "", s
    s = tam.Content.Text
    tam.Range(0, 0).Select
    Chay "muc_luc"
    Can tam.TablesOfContents.Count = 1, "chưa có mục lục"
    Can InStr(1, tam.TablesOfContents(1).Range.Text, "Điều 2. Hiệu lực", vbBinaryCompare) > 0, "mục lục: " & tam.TablesOfContents(1).Range.Text
    tam.Undo 1
    Can tam.Content.Text = s, "hoàn tác mục lục chưa đúng"
    DongTam
    MoCongVan
    Chay "chu_ky"
    Can SoSai() = 0, "giữ khối ký xong lại có " & SoSai() & " lỗi"
    For i = 1 To tam.Paragraphs.Count
        If InStr(1, tam.Paragraphs(i).Range.Text, "Nguyễn Văn A", vbBinaryCompare) > 0 Then tam.Paragraphs(i).Range.Select
    Next
    MoCongCu
End Sub

Private Sub ThuPhong()
    Dim n As Long, s As String
    MoTam "Céng hßa x· héi chñ nghÜa"
    tam.Content.Font.Name = ".VnTime"
    s = ChuyenPhong(tam, n)
    Can s = "", s
    Can InStr(1, tam.Content.Text, "Cộng hòa xã hội chủ nghĩa", vbBinaryCompare) = 1, "chữ sau khi chuyển: " & tam.Content.Text
    Can tam.Content.Font.Name = "Times New Roman", "phông sau khi chuyển: " & tam.Content.Font.Name
End Sub

' Tạo từ khung, điền đủ ô rồi kiểm lại: khung chuẩn thì không được có lỗi định dạng
Private Function ThuKhung(kh() As String) As String
    Dim l As clsLoi, kq As String, n As Long
    On Error GoTo Hong
    Set tam = TaoVanBan(kh, "Thử add-in", "Sở A", "VP", "KT. GIÁM ĐỐC, PHÓ GIÁM ĐỐC: Nguyễn Văn A", "Sở C")
    kq = DonVanBan(tam, n)
    If n > 0 Then kq = kq & "khung đúng mà vẫn dọn " & n & " chỗ; "
    For Each l In KiemTraVanBan(tam)
        If l.Loai = "sai" And kh(7) <> "2" Then kq = kq & l.Ten & ": " & l.Dang & "; "
    Next
Xong:
    DongTam
    ThuKhung = kq
    Exit Function
Hong:
    kq = Err.Description
    Resume Xong
End Function

' Chữ vỡ mà phông đã bị đổi thành phông thường: chỉ còn nội dung để đoán bảng mã
Private Sub ThuChuVo()
    Dim n As Long, s As String, x As Variant
    Can DoanMa("Cộng hòa xã hội, café Hà Nam") = "" And DoanMa("Hà Nam, Lào Cai") = "" And DoanMa("Le résumé du café à Genève") = "", "chữ đúng bị coi là chữ vỡ"
    For Each x In Array("tcvn", "vni", "vps", "viscii", "tohop")
        MoTam MaCuCua(x) & vbCr & "Đoạn này gõ đúng, giữ nguyên."
        tam.Content.Font.Name = "Arial"
        Can DoanMa(tam.Paragraphs(1).Range.Text) = x, x & " đoán thành " & DoanMa(tam.Paragraphs(1).Range.Text)
        s = ChuyenPhong(tam, n)
        Can s = "" And tam.Content.Text = "Cộng hòa xã hội chủ nghĩa Việt Nam, nghị quyết số 5" & vbCr & "Đoạn này gõ đúng, giữ nguyên." & vbCr, x & ": " & s & tam.Content.Text
        tam.Undo 1
        Can tam.Paragraphs(1).Range.Text = MaCuCua(x) & vbCr, x & ": hoàn tác chưa đúng"
        DongTam
    Next
End Sub

Private Sub ThuXuLy()
    Dim ghi As New Collection, lan As Long, s As String, truoc As String, p As Paragraph, l As clsLoi, x As Variant, dau As Double, i As Long
    Can BoHocVi("PGS.TS NGUYỄN VĂN A") = "NGUYỄN VĂN A" And BoHocVi("Th.S Trần Thị Bình") = "Trần Thị Bình" And BoHocVi("Tiến sĩ Lê Văn C") = "Lê Văn C" _
        And BoHocVi("BS.CKII. Lê Văn C") = "Lê Văn C" And BoHocVi("Tô Sơn") = "Tô Sơn" And BoHocVi("Nguyễn Văn A") = "Nguyễn Văn A", "bỏ học vị sai: " & BoHocVi("BS.CKII. Lê Văn C")
    MoCongVan
    For Each p In tam.Paragraphs
        If CStr(p.Style) = "ND30 HoTen" Then tam.Range(p.Range.Start, p.Range.End - 1).Text = "ThS Nguyễn Văn A"
    Next
    For Each p In tam.Paragraphs
        If CStr(p.Style) = "ND30 NoiDung" Then
            tam.Range(p.Range.Start, p.Range.End - 1).Text = "1. Rà soát hồ sơ" & vbCr & "a) Kiểm tra hồ sơ đang lưu;" & vbCr & "b) Bổ sung tài liệu;" & vbCr & "d) Sắp xếp theo năm;" & vbCr & _
                "e) Lập danh mục." & vbCr & "3. Báo cáo kết quả" & vbCr & "Các nghành gửi báo cáo đúng hẹn."
            Exit For
        End If
    Next
    LamSai
    truoc = TatCaChu(tam)
    dau = tam.Content.Font.Size
    XuLyHet tam, "", ghi, lan
    For Each x In ghi
        Can Left$(x, 1) <> "!", x
    Next
    s = tam.Content.Text
    Can InStr(1, s, "c) Sắp xếp theo năm;" & vbCr & "d) Lập danh mục." & vbCr & "2. Báo cáo kết quả", vbBinaryCompare) > 0, "chưa đánh lại thứ tự: " & Mid$(s, 200, 300)
    Can InStr(1, s, "ThS", vbBinaryCompare) = 0 And InStr(1, s, "Các ngành gửi", vbBinaryCompare) > 0, "chưa bỏ học vị hoặc chưa sửa chính tả"
    Can SoSai() = 0, "xử lý xong còn " & SoSai() & " lỗi"
    Set ghi = New Collection
    XuLyHet tam, "", ghi, i
    For Each x In ghi
        Can False, "bấm lần hai vẫn còn sửa: " & x
    Next
    Can i = 0, "bấm lần hai mà vẫn đổi văn bản " & i & " bước"
    tam.Undo lan
    Can TatCaChu(tam) = truoc And tam.Content.Font.Name = "Arial" And tam.Content.Font.Size = dau, "hoàn tác " & lan & " bước chưa về như cũ"
    DongTam
    ' Có chỗ viện dẫn tới điểm sắp đổi thì chỉ nhắc
    MoTam "a) Một;" & vbCr & "b) Hai;" & vbCr & "d) Ba." & vbCr & "Thực hiện theo điểm d nêu trên."
    s = GanTay(tam, tam.Paragraphs, "NoiDung")
    truoc = tam.Content.Text
    Set ghi = New Collection
    XuLyHet tam, "", ghi, lan
    Can InStr(1, tam.Content.Text, "d) Ba.", vbBinaryCompare) > 0, "đã đánh lại dù có viện dẫn"
End Sub

' Dấu cách thừa, chữ to nhỏ, tô sáng, đề mục gõ mỗi chỗ một kiểu: bấm một lần phải sạch, kể cả đoạn bị căn giữa
Private Sub ThuLoiCanBan()
    Dim ghi As Collection, lan As Long, s As String, x As Variant, p As Paragraph, t As Table, i As Long, l As clsLoi, r As Range
    MoTam "Ubnd xã an mẫu" & vbTab & vbTab & "Cộng hòa xã hội chủ nghĩa việt nam" & vbCr & "Trung tâm Văn hóa Mẫu         độc lập - tự do - hạnh phúc" & vbCr & "Số : 7/bc-ttvh" & vbTab & vbTab & "An mẫu, ngày 5 tháng 1 năm 2027" & vbCr & _
        "Báo cáo" & vbCr & "KẾT QUẢ HOẠT ĐỘNG VĂN HÓA, THỂ THAO XÃ AN MẪU NĂM 2026." & vbCr & "     Kính gửi: Ủy ban nhân dân xã An Mẫu." & vbCr & "Trung tâm báo cáo kết quả như sau :" & vbCr & _
        "I/ kết quả đạt được" & vbCr & "1- Hoạt động văn hóa" & vbCr & "     Thư viện  xã phục vụ 3.200 lượt bạn đọc,  bổ sung 450 đầu sách mới trong năm." & vbCr & "2) Hoạt động thể thao" & vbCr & _
        "Trung tâm đã tổ chức 06 giải đấu cấp xã." & Chr$(11) & "Có 740 vận động viên ( tăng 12% so với năm trước )." & vbCr & "* Lớp năng khiếu: 5 lớp" & vbCr & "+ Câu lạc bộ: 9 câu lạc bộ" & vbCr & ChrW(8226) & " Sân bãi: 2 sân" & vbCr & "III: Phương hướng" & vbCr & "a. Tổ chức 26 buổi biểu diễn." & vbCr & "c/ Mở thêm 2 lớp năng khiếu." & vbCr & "Nơi nhận:" & vbCr & "- Như trên;" & vbCr & "- Lưu: vt." & vbCr & "KT.GIÁM ĐỐC" & vbCr & "PHÓ GIÁM ĐỐC" & vbCr & "Trần Văn Mẫu"
    For Each p In tam.Paragraphs
        i = i + 1
        If i > 4 Then p.Range.Font.Size = 11 + i Mod 5: p.Alignment = i Mod 3
        If i = 10 Then p.Range.HighlightColorIndex = wdYellow: p.Alignment = wdAlignParagraphCenter
        If i = 5 Or i = 11 Or ChuTrong(p.Range.Text) = "Nơi nhận:" Then p.Range.Font.Underline = wdUnderlineSingle
    Next
    tam.Content.InsertParagraphAfter
    Set r = tam.Range(tam.Content.End - 1, tam.Content.End - 1)
    Set t = tam.Tables.Add(r, 3, 3)
    t.Borders.Enable = True
    For i = 1 To 9
        t.Cell((i - 1) \ 3 + 1, (i - 1) Mod 3 + 1).Range.Text = Split("Stt|nội dung|Số lượng|1|Lượt đọc|3000|2.|Lượt xem|6.500", "|")(i - 1)
        t.Cell((i - 1) \ 3 + 1, (i - 1) Mod 3 + 1).Range.Font.Bold = (i = 2 Or i = 6 Or i = 7)
        t.Cell((i - 1) \ 3 + 1, (i - 1) Mod 3 + 1).Range.Font.Italic = (i = 1 Or i = 5)
    Next
    Set ghi = New Collection
    XuLyHet tam, "", ghi, lan
    For Each x In ghi
        Can Left$(x, 1) <> "!", x
    Next
    s = tam.Content.Text
    For Each x In Array("I. KẾT QUẢ ĐẠT ĐƯỢC" & vbCr, "1. Hoạt động văn hóa" & vbCr & "Thư viện xã phục vụ 3.200 lượt bạn đọc, bổ sung 450", "2. Hoạt động thể thao" & vbCr, "cấp xã." & vbCr & "Có 740 vận động viên (tăng 12% so với năm trước).", ". PHƯƠNG HƯỚNG" & vbCr, "a) Tổ chức 26", ") Mở thêm", "- Lưu: VT.", "KT. GIÁM ĐỐC", vbCr & "Kính gửi: Ủy ban", "Kết quả hoạt động văn hóa, thể thao xã An Mẫu năm 2026" & vbCr, "- Lớp năng khiếu", "- Câu lạc bộ", "- Sân bãi", "STT", "Nội dung", "3.000")
        Can InStr(1, s, x, vbBinaryCompare) > 0, "thiếu “" & x & "” trong: " & Mid$(s, 150)
    Next
    Can InStr(1, s, "  ", vbBinaryCompare) = 0, "còn dấu cách đôi"
    For Each p In tam.Paragraphs
        Can p.Range.HighlightColorIndex = 0, "còn tô sáng: " & p.Range.Text
        If CStr(p.Style) Like "ND30 *" And p.Range.Font.Underline <> 0 And Len(p.Range.Text) > 2 Then Can False, "còn gạch chân: " & p.Range.Text
    Next
    For Each l In KiemTraVanBan(tam)
        Can l.Loai <> "sai" And l.Ma <> "chua_gan" And l.Ma <> "thieu" Or l.Dung Like "*người ký*" Or l.Ten Like "*người ký*" Or l.Ten Like "*nơi nhận*", "còn: " & l.Ten & " " & l.Dang
    Next
    Set t = tam.Tables(tam.Tables.Count)
    Can t.Rows(1).Range.Font.Bold = True And t.Range.Font.Italic = False And t.Rows(2).Range.Font.Bold = False And t.Rows(3).Range.Font.Bold = False, "bảng còn đậm nghiêng lẫn lộn"
    Set ghi = New Collection
    i = 0
    XuLyHet tam, "", ghi, i
    Can i = 0, "bấm lần hai vẫn đổi " & i & " bước"
    DongTam
    ' Bảng số liệu nằm sát ngay trên khối ký cũng không được dính vào nhau
    MoTam "STT" & vbTab & "Nội dung" & vbCr & "1" & vbTab & "Giải đấu" & vbCr & "Nơi nhận:" & vbTab & vbTab & "GIÁM ĐỐC" & vbCr & "- Lưu: VT." & vbCr & vbCr & vbTab & vbTab & "Nguyễn Văn A"
    Set t = tam.Range(0, tam.Paragraphs(2).Range.End).ConvertToTable(Separator:=wdSeparateByTabs, NumColumns:=2)
    t.Borders.Enable = True
    s = NhanDienVanBan(tam, i)
    Can s = "" And tam.Tables.Count = 2, "khối ký sát dưới bảng: " & tam.Tables.Count & " bảng. " & s
    DongTam
    MoTam "Căn cứ Luật Lưu trữ;" & vbCr & "Phòng báo cáo số liệu văn bản của quý vừa qua để lãnh đạo xem xét." & vbCr & "BẢNG 1: số liệu văn bản"
    tam.Paragraphs(3).Alignment = wdAlignParagraphCenter
    XuLyHet tam, "", New Collection, i
    Can InStr(1, tam.Content.Text, "Bảng 1: Số liệu văn bản", vbBinaryCompare) > 0, "tên bảng căn giữa chưa sửa: " & tam.Content.Text
    DongTam
    ' Văn bản đọc từ ảnh: chữ tô vàng là chỗ phải dò lại, không được bỏ
    MoTam "Trung tâm đã tổ chức 06 giải đấu cấp xã."
    tam.Variables.Add "ND30DocAnh", "1"
    tam.Paragraphs(1).Range.HighlightColorIndex = wdYellow
    XuLyHet tam, "", New Collection, i
    Can tam.Content.HighlightColorIndex <> 0, "bỏ mất chỗ tô vàng của văn bản đọc từ ảnh"
    DongTam
End Sub

Private Sub ThuLienKet()
    Dim d As Document, s As String, p As Paragraph, ds As New Collection
    Can TenThuong("SỞ KẾ HOẠCH VÀ ĐẦU TƯ") = "Sở Kế hoạch và Đầu tư", TenThuong("SỞ KẾ HOẠCH VÀ ĐẦU TƯ")
    MoCongVan
    For Each p In tam.Paragraphs
        Select Case CStr(p.Style)
            Case "ND30 SoKyHieu": tam.Range(p.Range.Start, p.Range.End - 1).Text = "Số: 07/STD-VP"
            Case "ND30 DiaDanh": tam.Range(p.Range.Start, p.Range.End - 1).Text = "Hà Nội, ngày 06 tháng 01 năm 2026"
            Case "ND30 CoQuanBanHanh": tam.Range(p.Range.Start, p.Range.End - 1).Text = "SỞ THÍ DỤ"
        End Select
    Next
    s = CauVienDan(tam)
    Can s = "Công văn số 07/STD-VP ngày 06 tháng 01 năm 2026 của Sở Thí Dụ về việc thử add-in", "viện dẫn: " & s
    ds.Add s: ds.Add "Luật B"
    Can GhepVienDan(ds, True) = "Căn cứ " & s & ";" & vbCr & "Căn cứ Luật B.", GhepVienDan(ds, True)
    s = tam.Content.Text
    Set d = NhanBan(tam)
    Can Replace(Replace(d.Content.Text, " ", ""), "Số:/", "Số:07/") = Replace(Replace(s, " ", ""), "ngày06tháng01", "ngàytháng"), "bản sao khác bản gốc: " & Left$(d.Content.Text, 200)
    d.Close SaveChanges:=wdDoNotSaveChanges
    Can tam.Content.Text = s, "văn bản gốc bị đổi"
    tam.Activate
    LenhLienKet "traloi"
    Do While ActiveDocument.FullName <> tam.FullName
        ActiveDocument.Close SaveChanges:=wdDoNotSaveChanges
    Loop
End Sub

' Ba văn bản chuẩn: hai file lề 35, một file lề 30. Lời văn cỡ 13, thụt 10 mm, giãn 1,25 dòng là khác khung nhưng đúng Nghị định.
Private Sub ThuHocLuat()
    Dim i As Long, id As String, p As Paragraph, x As Variant, lan As Long, ghi As New Collection, truoc As String
    boThu = "x"
    On Error GoTo Hong
    For i = 1 To 3
        MoCongVan
        For Each p In tam.Paragraphs
            If CStr(p.Style) = "ND30 NoiDung" Then
                tam.Range(p.Range.Start, p.Range.End - 1).Text = "Đoạn thứ nhất của văn bản chuẩn." & vbCr & "Đoạn thứ hai của văn bản chuẩn." & vbCr & "Đoạn thứ ba của văn bản chuẩn."
                Exit For
            End If
        Next
        For Each p In tam.Paragraphs
            If CStr(p.Style) = "ND30 NoiDung" Then
                p.Range.Font.Size = 13
                p.FirstLineIndent = MillimetersToPoints(10)
                p.LineSpacingRule = wdLineSpaceMultiple
                p.LineSpacing = 15
                p.SpaceBefore = 3
                p.SpaceAfter = 6
            End If
        Next
        tam.PageSetup.LeftMargin = MillimetersToPoints(IIf(i = 3, 30, 35))
        tam.PageSetup.TopMargin = MillimetersToPoints(40)
        id = HocTep(tam, "file " & i & ".docx")
        Can id = boThu, "ba file không vào chung một bộ"
        DongTam
    Next
    Can FileCuaBo(id).Count = 3, "bộ có " & FileCuaBo(id).Count & " file"
    For Each x In LuatCua(id, "ND30")
        Select Case x(0)
            Case "le.trai": Can x(1) = "35" And x(2) = 2 And x(3) = 3 And x(5), "lề trái: " & x(1) & ", " & x(2) & "/" & x(3)
            Case "le.tren": Can x(1) = "40" And Not x(4) And Not x(5), "lề trên 40 mm sai quy định mà vẫn dùng"
            Case "NoiDung.co": Can x(1) = "13" And x(5), "cỡ chữ: " & x(1)
            Case "NoiDung.thut": Can x(1) = "10" And x(5), "thụt dòng: " & x(1)
            Case "NoiDung.dong": Can x(1) = "15" And x(5) And ChuLuat(x(0), x(1)) = CStr(1.25) & " dòng", "giãn dòng: " & ChuLuat(x(0), x(1))
            Case "NoiDung.cach": Can x(1) = "3/6" And x(5), "cách đoạn: " & x(1)
            Case "chu.KyTen": Can x(1) = "GIÁM ĐỐC: Nguyễn Văn A" And x(5), "người ký: " & x(1)
        End Select
        i = i + 1
    Next
    Can i > 20, "chỉ học được " & (i - 4) & " quy tắc"
    Can ChuSan("ND30", "Công văn", "NoiNhan") = "Sở C; Sở D", "nơi nhận: " & ChuSan("ND30", "Công văn", "NoiNhan")
    ' Tạo mới thì theo bộ, làm sai rồi xử lý cũng về đúng bộ
    MoCongVan
    Can Abs(Mm(tam.PageSetup.LeftMargin) - 35) < 0.3 And DoanCua("NoiDung").Range.Font.Size = 13, "văn bản mới chưa theo bộ chuẩn"
    Can SoSai() = 0 And BoDangDung() <> "", "văn bản mới còn " & SoSai() & " lỗi"
    LamSai
    truoc = TatCaChu(tam)
    XuLyHet tam, "", ghi, lan
    Can SoSai() = 0, "xử lý xong còn " & SoSai() & " lỗi so với bộ chuẩn"
    Can DoanCua("NoiDung").Range.Font.Size = 13 And Abs(DoanCua("NoiDung").FirstLineIndent - MillimetersToPoints(10)) < 1 And DoanCua("NoiDung").LineSpacing = 15, "lời văn chưa theo bộ chuẩn"
    lan = 0
    Set ghi = New Collection
    XuLyHet tam, "", ghi, lan
    Can lan = 0, "bấm lần hai vẫn đổi " & lan & " bước"
    DongTam
    MoBoChuan
    MoCongVan
    Can Abs(Mm(tam.PageSetup.LeftMargin) - 33.5) < 0.3, "chưa theo số người dùng tự đổi: " & SoGon(Mm(tam.PageSetup.LeftMargin))
    BatTatBo id
    Can SoSai() = 0 And BoDangDung() = "", "bộ đã tắt mà vẫn áp"
    XoaBo id
    Can DsBo().Count = 0, "xóa bộ chưa sạch"
    boThu = ""
    Exit Sub
Hong:
    truoc = Err.Description
    If id <> "" Then XoaBo id
    boThu = ""
    Err.Raise 1000, , truoc
End Sub

Private Function ChupLuat(ByVal id As String, Optional ByVal he As String = "ND30") As String
    Dim x As Variant
    For Each x In LuatCua(id, he)
        If Not x(0) Like "nhan.*" And x(0) <> "chu.KyTen" Then ChupLuat = ChupLuat & x(0) & "=" & x(1) & " " & x(2) & "/" & x(3) & " " & x(5) & vbLf
    Next
End Function

' Chữ lỗi khi đọc phần ẩn này, "" là đọc được
Private Function LoiTach(ByVal s As String) As String
    Dim d As Object
    On Error Resume Next
    Set d = TachKhung(s)
    LoiTach = Err.Description
End Function

' Xuất, xóa, nhập lại phải ra đúng quy tắc cũ; file không lộ tên file gốc, người ký, nơi nhận; chữ lạ bị bỏ
Private Sub ThuChiaSe()
    Dim id As String, tep As String, truoc As String, s As String, x As Variant, d As Document, kq As Object, kem As New Collection, idMau As String, b As Variant
    boThu = "x"
    tep = Environ$("TEMP") & "\ND30thukhung.docx"
    On Error GoTo Hong
    MoCongVan
    tam.PageSetup.LeftMargin = MillimetersToPoints(34)
    tam.PageSetup.TopMargin = MillimetersToPoints(40)
    id = HocTep(tam, "ho so rieng 1.docx")
    HocTep tam, "ho so rieng 2.docx"
    ChinhLuat id, "NoiDung.thut", True, "11"
    ChinhLuat id, "NoiDung.can", False, ""
    truoc = ChupLuat(id)
    ChinhLuat id, "le.tren", True, "40"
    idMau = MaMoi()
    s = LuuMau(tam, New Collection, idMau, TEN_THU(), "", "")
    Can s = "", s
    kem.Add idMau
    For Each x In DsBo()
        b = x
    Next
    XuatKhung b, kem, tep
    s = ChuKhung(b)
    For Each x In Array("ho so rieng", "Nguyễn Văn A", "Sở C", "Sở D", "KyTen", "nhan.")
        Can InStr(1, s, x, vbBinaryCompare) = 0, "file xuất còn chứa: " & x
    Next
    XoaBo id
    XoaMau idMau
    s = NhapKhung(tep, id)
    Can id <> "" And DsBo().Count = 1, "không nhập lại được: " & s
    Can ChupLuat(id) = truoc, "nhập lại ra quy tắc khác: " & ChupLuat(id) & " | " & truoc
    Can NguonGoc(id) Like "*còn nguyên.", NguonGoc(id)
    ChinhLuat id, "NoiDung.thut", True, "12"
    Can NguonGoc(id) Like "*khác bản gốc.", NguonGoc(id)
    Can MauTrungTen(TEN_THU()) <> "", "mẫu đi kèm không vào máy"
    ' chữ lạ, số vô lý, bản mới hơn, chữ hỏng, file thường
    s = "ND30-BO-KHUNG|1" & vbLf & "ten|T" & vbLf & "he|ND30" & vbLf & "loai|cong van" & vbLf & "do|" & vbLf & "-|le.trai=32" & vbLf & "-|le.trai=900" & vbLf & "-|la.lung=1" & vbLf & "-|NoiDung.co=abc" & _
        vbLf & "-|chu.KyTen=X: Y" & vbLf & "chinh|NoiDung.co=1|999" & vbLf & "la|1"
    Set kq = TachKhung(MaHoa(s))
    Can kq("bo") = 6 And kq("do")(1) = "le.trai=32" And kq("chinh") = "", "lọc chữ lạ sai: bỏ " & kq("bo") & " dòng, còn " & kq("do")(1)
    Can LoiTach(MaHoa(Replace(s, "KHUNG|1", "KHUNG|3"))) Like "*mới hơn*", "không chặn bản định dạng mới hơn"
    Can LoiTach("ND30" & Chr$(126) & "zz") Like "*bị hỏng*", "không chặn chữ hỏng"
    Can LoiTach(MaHoa(Replace(s, "he|ND30", "he|XXXX"))) Like "*thiếu thông tin*", "không chặn hệ lạ"
    s = ""
    On Error Resume Next
    NhapKhung ThisDocument.FullName, s
    s = Err.Description
    On Error GoTo Hong
    Can s Like "*macro*", "không chặn file có macro: " & s
    Kill tep
    XoaBo id
    DonMauThu
    boThu = ""
    Exit Sub
Hong:
    s = Err.Description
    On Error Resume Next
    Kill tep
    If id <> "" Then XoaBo id
    DonMauThu
    boThu = ""
    On Error GoTo 0
    Err.Raise 1000, , s
End Sub

' Trang bìa giả. sai: sai cỡ, sai căn, có phần bài ở section sau.
Private Sub DungBia(ByVal khoa As String, ByVal deTai As String, ByVal co As Double, ByVal gv As String, ByVal sv As String, ByVal thang As String, ByVal sai As Boolean)
    Dim i As Long, r As Range, t As Table
    MoTam "BỘ THÍ DỤ" & vbCr & "TRƯỜNG ĐẠI HỌC MẪU" & vbCr & khoa & vbCr & vbCr & "BÁO CÁO TỐT NGHIỆP" & vbCr & vbCr & deTai & vbCr & vbCr & vbCr & "x" & vbCr & vbCr & "Thành phố Mẫu, tháng " & thang & " năm 2026"
    With tam.Content
        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.SpaceAfter = 0
    End With
    tam.Paragraphs(1).Range.Font.Bold = False
    tam.Paragraphs(5).Range.Font.Size = IIf(sai, 13, 18)
    If sai Then tam.Paragraphs(5).Alignment = wdAlignParagraphLeft
    tam.Paragraphs(7).Range.Font.Size = IIf(sai, 15, co)
    tam.Paragraphs(7).Range.Font.Bold = Not sai
    tam.PageSetup.LeftMargin = MillimetersToPoints(IIf(sai, 25, 35))
    If sai Then
        tam.Content.InsertAfter vbCr
        tam.Range(tam.Content.End - 1, tam.Content.End - 1).InsertBreak wdSectionBreakNextPage
        tam.Content.InsertAfter "Phần bài phía sau."
        tam.Sections(2).Range.Font.Size = 11
        tam.Sections(2).PageSetup.LeftMargin = MillimetersToPoints(28)
    End If
    Set r = tam.Paragraphs(10).Range
    r.MoveEnd wdCharacter, -1
    r.Text = ""
    Set t = tam.Tables.Add(r, 1, 2)
    t.Cell(1, 1).Range.Text = "GIẢNG VIÊN HƯỚNG DẪN" & vbCr & gv
    t.Cell(1, 2).Range.Text = "SINH VIÊN THỰC HIỆN" & vbCr & sv & " (MSSV: B001)"
    t.Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
    i = InStr(1, t.Cell(1, 2).Range.Text, " (MSSV", vbBinaryCompare) - 1 + t.Cell(1, 2).Range.Start
    tam.Range(i, t.Cell(1, 2).Range.End - 1).Font.Bold = False
End Sub

Private Function TenCacDong(ma() As String) As String
    TenCacDong = Join(ma, ",")
End Function

' Học năm bìa giả, nhận đúng ở bìa thứ sáu, sửa xong không đổi chữ; gộp hai phần số đo ra đúng quy tắc như học một chỗ
Private Sub ThuBia()
    Dim i As Long, id As String, ids(1 To 3) As String, ds As Collection, ten() As String, ma() As String, tp As Collection, chu As String, sau As String, x As Variant, y As Variant, lan As Long, ghi As New Collection, n As Long
    Dim l As clsLoi, p As Paragraph, a As Long, b As Long, trong As Long, s As String, bo As Variant, kq As Object, dayDu As String
    boThu = "x"
    On Error GoTo Hong
    For i = 1 To 5
        DungBia Choose(i, "KHOA CÔNG NGHỆ", "KHOA KINH TẾ", "KHOA CÔNG NGHỆ", "KHOA LUẬT", "KHOA CÔNG NGHỆ"), "ĐỀ TÀI RIÊNG SỐ " & Choose(i, "MỘT", "HAI", "BA", "BỐN", "NĂM"), Choose(i, 24, 24, 20, 24, 22), "ThS. Trần Văn Mẫu", "Người Riêng " & Choose(i, "Một", "Hai", "Ba", "Bốn", "Năm"), Choose(i, "5", "12", "5", "6", "7"), False
        Set ds = DongBia(tam)
        Can ds.Count = 10, "bìa có " & ds.Count & " dòng"
        If i = 1 Then
            ten = DoanTenBia(ds)
            Can Join(ten, ",") = ",Cơ quan chủ quản,Đơn vị,Đơn vị,Loại tài liệu,Tên đề tài,Nhãn hướng dẫn,Người hướng dẫn,Nhãn thực hiện,Người thực hiện,Nơi và năm", "đoán tên dòng: " & Join(ten, ",")
            Set tp = New Collection
            ReDim ma(0 To ds.Count)
            For n = 1 To ds.Count
                ma(n) = MaTp(ten(n))
                If Not CoMuc(tp, ma(n)) Then tp.Add Array(ma(n), ten(n), IIf(ma(n) = "TenDeTai", "Viết in hoa.", ""), ""), ma(n)
            Next
            dayDu = TenCacDong(ma)
        Else
            Can TenCacDong(KhopBia(ds, id)) = dayDu, "bìa " & i & " nhận ra: " & TenCacDong(KhopBia(ds, id))
            Set tp = New Collection
        End If
        id = HocBia(tam, ds, ma, tp, "bia " & i & ".docx", id, "Trang bìa thử")
        DongTam
    Next
    For Each x In LuatCua(id, "KHAC")
        Select Case x(0)
            Case "TenDeTai.co": Can x(1) = "20-24" And x(5), "cỡ tên đề tài: " & x(1)
            Case "LoaiTaiLieu.co": Can x(1) = "18" And x(5), "cỡ loại tài liệu: " & x(1)
            Case "neo1.TenDeTai": Can Not x(5), "coi tên đề tài là câu cố định"
        End Select
    Next
    ' văn bản hành chính không bị coi là bìa
    MoCongVan
    Can Not LaBia(tam) And HeCua(tam) = "ND30", "coi công văn là trang bìa"
    DongTam
    DungBia "KHOA NGOẠI NGỮ", "XÂY DỰNG TỪ ĐIỂN", 24, "TS. Đinh Thị Tượng", "Lý Văn Hình", "11", True
    tam.Paragraphs(7).Range.Font.Color = RGB(31, 58, 110)
    tam.Paragraphs(5).Range.Words(1).Font.Color = RGB(200, 0, 0)
    chu = tam.Content.Text
    trong = tam.Paragraphs.Count
    Can LaBia(tam), "không nhận ra bìa thứ sáu"
    s = NhanDienVanBan(tam, n)
    Can s = "" And n = 10, "bìa thứ sáu gắn được " & n & " dòng. " & s
    Can TenCacDong(KhopBia(DongBia(tam), id)) = dayDu, "bìa thứ sáu: " & TenCacDong(KhopBia(DongBia(tam), id))
    Can SoSai() >= 5, "chỉ thấy " & SoSai() & " lỗi cài sẵn"
    For Each l In KiemTraVanBan(tam)
        If l.Loai = "sai" And Not l.Ma Like "le_*" Then a = a + l.Vung.Count
    Next
    For Each p In DongBia(tam)
        For Each l In KiemDoanNay(p)
            If l.Loai = "sai" Then b = b + l.Vung.Count
        Next
    Next
    Can a = b And a > 0, "gợi ý khi soạn thấy " & b & " lỗi, nút kiểm tra thấy " & a
    XuLyHet tam, "", ghi, lan
    s = ""
    For Each l In KiemTraVanBan(tam)
        s = s & l.Ten & "; "
    Next
    Can s = "", "xử lý xong còn: " & s
    Can tam.Content.Text = chu And tam.Paragraphs.Count = trong, "chữ hoặc dòng trống trên bìa bị đổi"
    Can tam.Paragraphs(7).Range.Font.Color = RGB(31, 58, 110) And tam.Paragraphs(5).Range.Words(1).Font.Color = RGB(200, 0, 0) And tam.Paragraphs(5).Range.Words(2).Font.Color <> RGB(200, 0, 0), "màu chữ trên bìa bị đổi"
    Can Abs(Mm(tam.Sections(1).PageSetup.LeftMargin) - 35) < 0.3 And Abs(Mm(tam.Sections(2).PageSetup.LeftMargin) - 28) < 0.3 And tam.Sections(2).Range.Font.Size = 11, "đụng tới phần bài phía sau"
    Can tam.Paragraphs(5).Alignment = wdAlignParagraphCenter And tam.Paragraphs(5).Range.Font.Size = 18, "loại tài liệu chưa đúng"
    lan = 0
    XuLyHet tam, "", ghi, lan
    Can lan = 0, "bấm lần hai vẫn đổi " & lan & " bước"
    Can CachViet("KHAC TenDeTai") = "Viết in hoa.|" And LoiSo("KHAC TenDeTai") = "Cỡ 20 đến 24, đậm, đứng, căn giữa.", "lời nhắc: " & CachViet("KHAC TenDeTai") & LoiSo("KHAC TenDeTai")
    DongTam
    MoLoiBia id
    Can DsTp(id)(1)(2) = "Lời thử.", "không lưu được lời hướng dẫn"
    ' Hai người học riêng: ba file và hai file, gộp lại phải như học cả năm
    chu = ChupLuat(id, "KHAC")
    ids(1) = id
    For i = 2 To 3
        ids(i) = MaBoMoi()
        GhiBo ids(i), "Trang bìa thử", "KHAC", LOAI_BIA, "Trang bìa thử", ""
        n = 0
        For Each x In FileCuaBo(id)
            n = n + 1
            If (n <= 3) = (i = 2) Then GhiO ids(i), "f_" & x(0), x(1)
        Next
        GhiTp ids(i), DsTp(id)
    Next
    boThu = ids(3)
    bo = Array(ids(3), "Trang bìa thử", "KHAC", LOAI_BIA, "Trang bìa thử", "")
    sau = ChuKhung(bo)
    For Each y In Array("bia 4", "bia 5", "RIÊNG", "Riêng", "Trần Văn Mẫu")
        Can InStr(1, sau, "GIẢNG VIÊN HƯỚNG DẪN", vbBinaryCompare) > 0, "file xuất thiếu câu cố định"
        Can InStr(1, sau, y, vbBinaryCompare) = 0, "file xuất còn chứa: " & y
    Next
    Set kq = TachKhung(MaHoa(sau))
    Can kq("bo") = 0 And kq("do").Count = 2 And kq("tp").Count = DsTp(id).Count, "đọc lại bộ khung bìa: bỏ " & kq("bo") & " dòng"
    Can GopKhung(kq, ids(2)) = 2 And GopKhung(kq, ids(2)) = 0, "gộp sai số file"
    s = ChupLuat(ids(2), "KHAC")
    For Each x In Split(chu, vbLf)
        If Not x Like "neo*" Then Can InStr(1, vbLf & s, vbLf & x & vbLf, vbBinaryCompare) > 0 Or x = "", "gộp ra quy tắc khác ở: " & x
    Next
    For i = 1 To 3
        XoaBo ids(i)
    Next
    boThu = ""
    Exit Sub
Hong:
    s = Err.Description
    On Error Resume Next
    XoaBo id
    For i = 1 To 3
        If ids(i) <> "" Then XoaBo ids(i)
    Next
    boThu = ""
    On Error GoTo 0
    Err.Raise 1000, , s
End Sub

' Lỗi định dạng của một đoạn trong danh sách kiểm cả văn bản, để so với kiểm riêng đoạn đó
Private Function LoiCuaDoan(kq As Collection, p As Paragraph) As String
    Dim l As clsLoi, r As Range, co As Boolean
    For Each l In kq
        co = False
        If l.Loai = "sai" And InStr(1, ",phong,co,dam,nghieng,can,thut,dong,dong_dang,cach,cach_bo,khoang,mau,dieu_dam,", "," & l.Ma & ",", vbBinaryCompare) > 0 And Not l.Ten Like "*lẫn hai cỡ chữ" Then
            For Each r In l.Vung
                If r.Start >= p.Range.Start And r.End <= p.Range.End Then co = True
            Next
        End If
        If co Then LoiCuaDoan = LoiCuaDoan & l.Ma & ","
    Next
End Function

' Báo khi soạn phải trùng nút Chỉ kiểm tra, không đổi gì trong văn bản, và chỉ sửa đúng đoạn đang nhắc
Private Sub ThuGoiY()
    Dim p As Paragraph, ca As Collection, a As String, b As String, chu As String, n As Long, loi As String, truoc As String
    On Error GoTo Hong
    DonThuGoiY
    MoCongVan
    LamSai
    ChonBo tam, "ND30"
    Set ca = KiemTraVanBan(tam)
    For Each p In tam.Paragraphs
        If Len(p.Range.Text) > 2 Then
            a = LoiCuaDoan(ca, p)
            b = LoiCuaDoan(KiemDoanNay(p), p)
            Can a = b, "đoạn " & Left$(p.Range.Text, 20) & ": kiểm cả văn bản ra [" & a & "], kiểm riêng ra [" & b & "]"
            If a <> "" Then n = n + 1
        End If
    Next
    Can n > 0, "không có đoạn sai nào để so"
    ' đi qua mọi đoạn: văn bản không được đổi
    thuGy = True
    Can GoiYBat(tam), "chế độ tự động không bật với văn bản có khung"
    chu = TatCaChu(tam)
    tam.Saved = True
    For Each p In tam.Paragraphs
        tam.Range(p.Range.Start, p.Range.Start).Select
        ConTroDoi Selection
    Next
    Can tam.Saved And TatCaChu(tam) = chu, "chỉ xem gợi ý mà văn bản bị đổi"
    ' gõ một đoạn sai rồi sang đoạn khác
    For Each p In tam.Paragraphs
        If CStr(p.Style) = "ND30 NoiDung" Then Exit For
    Next
    tam.Range(p.Range.Start, p.Range.Start).Select
    ConTroDoi Selection
    tam.Range(p.Range.Start, p.Range.End - 1).Text = "Các nghành phối hợp thực hiện nhiệm vụ được giao."
    tam.Range(p.Range.Start, p.Range.End).Font.Size = 10
    truoc = TatCaChu(tam)
    tam.Range(0, 0).Select
    ConTroDoi Selection
    Can InStr(1, "," & GoiYDangBao(), ",co,", vbBinaryCompare) > 0 And InStr(1, GoiYDangBao(), "chinh_ta,", vbBinaryCompare) > 0, "không báo đoạn vừa gõ: " & GoiYDangBao()
    SuKien HopGoiY(), "sua", "bam"
    Can GoiYDangBao() = "" And InStr(1, p.Range.Text, "Các ngành", vbBinaryCompare) = 1, "sửa chưa hết: " & GoiYDangBao() & " " & p.Range.Text
    SuKien HopGoiY(), "bo", "bam"
    Can TatCaChu(tam) = truoc And p.Range.Font.Size = 10, "hoàn tác chưa trả lại"
    SuKien HopGoiY(), "bo", "bam"
    Can GoiYDangBao() = "", "bấm Bỏ qua mà vẫn báo"
    tam.Range(p.Range.Start, p.Range.Start).Select
    ConTroDoi Selection
    Can GoiYDangBao() = "", "nhắc lại lỗi đã bỏ qua: " & GoiYDangBao()
    ' bật tắt
    DatCheDo "tat"
    Can Not GoiYBat(tam), "Luôn tắt mà vẫn bật"
    DatRieng tam, True
    Can GoiYBat(tam), "bấm bật cho văn bản này không ăn"
    SuKien HopGoiY(), "huy", "bam"
    Can Not GoiYBat(tam), "đóng hộp mà vẫn bật"
    DonThuGoiY
    Exit Sub
Hong:
    loi = Err.Description
    DonThuGoiY
    Err.Raise 1000, , loi
End Sub
