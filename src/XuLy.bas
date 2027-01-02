Option Explicit
' Một nút chạy trọn quy trình, theo đúng thứ tự phụ thuộc:
' chữ đúng mã -> số thành chữ -> biết từng thành phần -> một phông -> chữ đúng chính tả -> đúng thể thức -> kiểm lại.
' Mỗi bước vẫn tự so chữ và tự hoàn tác nếu lệch, bước hỏng thì ghi lại rồi đi tiếp.

' Những mục có cách sửa nhưng phải người dùng quyết, nút Xử lý không tự làm: số Điều có thể là trích một phần văn bản khác
' Chữ tô vàng của văn bản đọc từ ảnh là chỗ máy đọc chưa chắc, phải để lại cho người dùng dò.
Public Function CanHoi(doc As Document, ByVal ma As String) As Boolean
    Dim bien As Variable
    CanHoi = (ma = "so_dieu")
    If ma <> "to_sang" Then Exit Function
    For Each bien In doc.Variables
        If bien.Name = "ND30DocAnh" Then CanHoi = True
    Next
End Function

' ghi: các việc đã làm, dòng bắt đầu bằng "!" là việc chưa làm được. lan: số bước Ctrl+Z để về như cũ.
' Trả về các mục còn lại sau khi xử lý.
Public Function XuLyHet(doc As Document, ByVal tuDien As String, ghi As Collection, lan As Long) As Collection
    Dim he As String, n As Long, s As String, da As String, x As Variant, vong As Long, sua As Long
    Dim kq As Collection, ds As Collection, l As clsLoi, thay As New Collection, sach As Boolean
    If doc.TrackRevisions Or doc.Revisions.Count > 0 Then
        daDoi = False
        Xong ChapNhanSua(doc), "Chấp nhận các sửa đổi đang theo dõi", ghi, lan
    End If
    If LaBia(doc) Then
        Set XuLyHet = XuLyBia(doc, ghi, lan)
        Exit Function
    End If
    BaoBuoc "Đang đọc phông chữ..."
    daDoi = False
    s = ChuyenPhong(doc, n)
    Xong s, "Chuyển phông cũ, chữ vỡ: " & n & " đoạn", ghi, lan
    BaoBuoc "Đang đổi số tự động..."
    daDoi = False: n = 0
    s = DoiSoTuDong(doc, n)
    Xong s, "Đổi " & n & " số tự động thành số gõ tay", ghi, lan
    BaoBuoc "Đang nhận diện các thành phần..."
    daDoi = False: n = 0
    s = NhanDienVanBan(doc, n)
    Xong s, "Nhận diện " & n & " đoạn theo khung", ghi, lan
    daDoi = False
    s = VeMotPhong(doc)
    Xong s, "Đưa cả văn bản về Times New Roman", ghi, lan
    he = HeCua(doc)
    If he <> "" Then
        BaoBuoc "Đang dọn khoảng trắng..."
        daDoi = False: n = 0
        s = DonVanBan(doc, n)
        Xong s, "Dọn khoảng trắng ở " & n & " chỗ", ghi, lan
    End If
    BaoBuoc "Đang sửa chính tả..."
    daDoi = False
    s = SuaHetChu(doc, SoatVanBan(doc, tuDien), tuDien, da)
    Xong s, "", ghi, lan
    If s = "" Then
        For Each x In Split(da, vbLf)
            ghi.Add x
        Next
    End If
    ' Sửa chỗ này có khi lộ ra chỗ khác, nên lặp tới khi không còn gì tự sửa được, tối đa bốn vòng
    For vong = 1 To 4
        BaoBuoc "Đang sửa thể thức, vòng " & vong & "..."
        Set kq = KiemTraVanBan(doc)
        sua = lan
        Set ds = New Collection
        For Each l In kq
            If l.Loai = "xem" And l.Ma <> "phong_cu" And l.Ma <> "tu_dong" And Not CanHoi(doc, l.Ma) Then
                If CoTheSua(he, l) Then ds.Add l
            End If
        Next
        If ds.Count > 0 And he <> "" Then
            s = ChuSang(ds)
            daDoi = False
            Xong SuaViec(doc, he, ds), "", ghi, lan
            If lan > sua Then
                GhiThay thay, ds
                If s <> "" Then ghi.Add s
            End If
            Set kq = KiemTraVanBan(doc)       ' đoạn vừa sửa chữ thì vị trí các lỗi định dạng đã lệch
        End If
        Set ds = New Collection
        For Each l In kq
            If l.Loai = "sai" Then ds.Add l
        Next
        If ds.Count > 0 Then
            daDoi = False
            Xong SuaLoi(doc, ds), "", ghi, lan
            If lan > sua Then GhiThay thay, ds
        End If
        sach = (lan = sua)
        If sach Then Exit For
    Next
    daDoi = False
    Xong VeMotPhong(doc), "", ghi, lan       ' số trang, đường kẻ vừa thêm còn mang phông gốc của file
    If Not sach Then Set kq = KiemTraVanBan(doc)
    GhepTen thay, kq, ghi
    BaoBuoc ""
    Set XuLyHet = kq
End Function

' Chỉ sửa định dạng các dòng của trang bìa. Không soát chữ, không dọn dòng trống, không đụng tới phần bài phía sau.
Private Function XuLyBia(doc As Document, ghi As Collection, lan As Long) As Collection
    Dim n As Long, vong As Long, truoc As Long, kq As Collection, ds As Collection, l As clsLoi, thay As New Collection, s As String
    BaoBuoc "Đang xử lý trang bìa..."
    daDoi = False
    s = NhanDienBia(doc, n)
    Xong s, "Nhận ra " & n & " dòng của trang bìa", ghi, lan
    For vong = 1 To 3
        Set kq = KiemTraVanBan(doc)
        Set ds = New Collection
        For Each l In kq
            If l.Loai = "sai" Then ds.Add l
        Next
        If ds.Count = 0 Then Exit For
        daDoi = False
        truoc = lan
        Xong SuaLoi(doc, ds), "", ghi, lan
        If lan = truoc Then Exit For
        GhiThay thay, ds
    Next
    Set kq = KiemTraVanBan(doc)
    GhepTen thay, kq, ghi
    If doc.Content.Information(wdNumberOfPagesInDocument) > 1 And s = "" Then ghi.Add "Chỉ xử lý trang bìa, các trang sau giữ nguyên"
    BaoBuoc ""
    Set XuLyBia = kq
End Function

' Chỉ kể là đã sửa khi kiểm lại không còn thấy. "Nội dung: cỡ chữ", "Nội dung: căn lề" gộp thành một dòng.
Private Sub GhepTen(thay As Collection, con As Collection, ghi As Collection)
    Dim x As Variant, y As Variant, i As Long, dau As String, dong As String, da As String
    For Each x In thay
        i = InStr(1, x(1), ": ", vbBinaryCompare)
        dau = Left$(x(1), i)
        If CoMuc(con, x(0)) Then
            ' chưa hết thì nằm trong danh sách còn lại
        ElseIf i = 0 Then
            ghi.Add x(1) & IIf(x(2) > 1, " (" & x(2) & " chỗ)", "")
        ElseIf InStr(1, da, "|" & dau, vbBinaryCompare) = 0 Then
            da = da & "|" & dau
            dong = ""
            For Each y In thay
                If Left$(y(1), i) = dau And Not CoMuc(con, y(0)) Then dong = dong & IIf(dong = "", " ", ", ") & Mid$(y(1), i + 2)
            Next
            ghi.Add dau & dong
        End If
    Next
End Sub

Private Sub Xong(ByVal lyDo As String, ByVal chu As String, ghi As Collection, lan As Long)
    If lyDo <> "" Then
        ghi.Add "!" & lyDo
    ElseIf daDoi Then
        lan = lan + 1
        If chu <> "" Then ghi.Add chu
    End If
End Sub

' Chỗ tô sáng có khi là dấu nhắc của người soạn, nên bỏ rồi vẫn kể lại là chỗ nào
Private Function ChuSang(ds As Collection) As String
    Dim l As clsLoi, r As Range, n As Long
    For Each l In ds
        If l.Ma = "to_sang" Then
            For Each r In l.Vung
                n = n + 1
                If n < 6 Then ChuSang = ChuSang & IIf(n > 1, "; ", "") & Left$(ChuTrong(r.Text), 40)
            Next
        End If
    Next
    If n > 0 Then ChuSang = "Bỏ tô sáng " & n & " chỗ: " & ChuSang & IIf(n > 5, "...", "")
End Function

Private Sub GhiThay(thay As Collection, ds As Collection)
    Dim l As clsLoi
    For Each l In ds
        If l.Ma = "to_sang" Then
            ' đã ghi riêng kèm chữ từng chỗ
        ElseIf Not DaGhi(thay, l.Ma & "|" & l.Ten) Then thay.Add Array(l.Ma & "|" & l.Ten, l.Ten, l.Vung.Count), l.Ma & "|" & l.Ten
        End If
    Next
End Sub

Private Function DaGhi(ds As Collection, ByVal khoa As String) As Boolean
    Dim x As Variant
    For Each x In ds
        If x(0) = khoa Then DaGhi = True
    Next
End Function

Private Function ChapNhanSua(doc As Document) As String
    Dim loi As String
    MoDau doc, "Chấp nhận sửa đổi"
    On Error GoTo Hong
    daDoi = True
    ChapNhanHet doc
    If doc.Revisions.Count > 0 Then Err.Raise 1000, , "còn sửa đổi Word không cho chấp nhận tự động."
    ChapNhanSua = KetThucThay(doc, "", Len(TatCaChu(doc)))
    Exit Function
Hong:
    loi = Err.Description
    ChapNhanSua = KetThucThay(doc, loi, -1)
End Function
