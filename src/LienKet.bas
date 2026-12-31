Option Explicit
' Văn bản này sinh ra văn bản khác: nhân bản, trả lời, soạn tiếp, viện dẫn.
' Mọi thông tin lấy từ các đoạn đã nhận diện. Văn bản nguồn không bị sửa.

' Chữ của thành phần đầu tiên mang loại đó, nhiều đoạn liền nhau thì nối lại
Public Function ChuCua(doc As Document, ByVal loai As String) As String
    Dim p As Paragraph, s As String, dang As Boolean
    For Each p In doc.Paragraphs
        If Mid$(CStr(p.Style), 6) = loai Then
            s = ChuTrong(Replace(p.Range.Text, Chr$(11), " "))
            If s <> "" Then ChuCua = Trim$(ChuCua & " " & s)
            dang = True
        ElseIf dang Then
            Exit Function
        End If
    Next
End Function

' "SỞ KẾ HOẠCH VÀ ĐẦU TƯ" -> "Sở Kế hoạch và Đầu tư"
Public Function TenThuong(ByVal s As String) As String
    Dim m() As String, i As Long, j As Long, x As Variant
    If s <> UCase$(s) Then
        TenThuong = s
        Exit Function
    End If
    m = Split(LCase$(Trim$(s)), " ")
    For i = 0 To UBound(m)
        If m(i) <> "và" And m(i) <> "của" Then m(i) = UCase$(Left$(m(i), 1)) & Mid$(m(i), 2)
    Next
    s = Join(m, " ")
    For Each x In Split("Ủy ban nhân dân|Hội đồng nhân dân|Ban Chấp hành|Văn phòng|Kế hoạch và Đầu tư|Tài chính|Nội vụ|Tư pháp|Công Thương|Y tế|Giáo dục và Đào tạo|" & _
            "Xây dựng|Giao thông vận tải|Nông nghiệp và Môi trường|Nông nghiệp và Phát triển nông thôn|Tài nguyên và Môi trường|Khoa học và Công nghệ|Thông tin và Truyền thông|" & _
            "Văn hóa, Thể thao và Du lịch|Lao động - Thương binh và Xã hội|Dân tộc và Tôn giáo|Ngoại vụ|Du lịch|Thanh tra|Công an|Ban quản lý|Trung tâm|Trung học phổ thông|" & _
            "Trung học cơ sở|Tiểu học|Mầm non|Đại học|Cao đẳng|Học viện|Bệnh viện|Đa khoa|Chi cục|Cổ phần|Công ty|Tỉnh ủy|Thành ủy|Huyện ủy|Đảng ủy|Thành phố", "|")
        j = InStr(1, LCase$(s), LCase$(x), vbBinaryCompare)
        If j > 0 Then s = Left$(s, j - 1) & x & Mid$(s, j + Len(x))
    Next
    s = Replace(s, " Thành phố ", " thành phố ")
    s = Replace(s, " Tỉnh ", " tỉnh ")
    TenThuong = s
End Function

' "Công văn số 07/STD-VP ngày 06 tháng 01 năm 2026 của Sở Thí Dụ về việc ..." theo cách ghi của Nghị định 30.
' "" nếu không phải văn bản có số.
Public Function CauVienDan(doc As Document) As String
    Dim loai As String, so As String, ngay As String, trich As String, i As Long, k As String
    so = ChuCua(doc, "SoKyHieu")
    If so = "" Then Exit Function
    i = InStr(1, so, ":", vbBinaryCompare)
    If i = 0 Then i = 2             ' văn bản Đảng ghi "Số 12-CV/HU"
    so = Trim$(Mid$(so, i + 1))
    If Not so Like "*#*" Then so = "[số]" & Mid$(so, IIf(InStr(so, "/") > 0, InStr(so, "/"), Len(so) + 1))
    loai = ChuCua(doc, "TenLoai")
    trich = ChuCua(doc, "TrichYeu")
    If loai = "" Then
        loai = "Công văn"
        trich = ChuCua(doc, "TrichYeuCongVan")
    Else
        loai = UCase$(Left$(loai, 1)) & LCase$(Mid$(loai, 2))
    End If
    ngay = ChuCua(doc, "DiaDanh")
    i = InStr(1, ngay, "ngày ", vbBinaryCompare)
    If i > 0 Then ngay = Mid$(ngay, i) Else ngay = ""
    If Not ngay Like "ngày #*tháng #*năm ####*" Then ngay = "ngày [ngày ban hành]"
    trich = GocTrich(trich)
    k = KhongDau(trich)
    If trich <> "" And Not (k Like "ve *" Or k Like "quy dinh*" Or k Like "ban hanh*") Then trich = "về việc " & trich
    If trich <> "" Then trich = LCase$(Left$(trich, 1)) & Mid$(trich, 2)
    CauVienDan = loai & " số " & so & " " & ngay & " của " & TenThuong(ChuCua(doc, "CoQuanBanHanh")) & IIf(trich = "", "", " " & trich)
End Function

' Bỏ "V/v", "Về việc" ở đầu
Private Function GocTrich(ByVal s As String) As String
    s = Trim$(s)
    If LCase$(Left$(s, 4)) = "v/v " Then s = Trim$(Mid$(s, 5))
    If KhongDau(Left$(s, 8)) = "ve viec " Then s = Trim$(Mid$(s, 9))
    GocTrich = s
End Function

' Nơi gửi của văn bản đang mở, dạng "a; b"
Private Function NoiGui(doc As Document) As String
    Dim p As Paragraph, s As String, i As Long
    s = ChuCua(doc, "KinhGui")
    i = InStr(1, s, ":", vbBinaryCompare)
    If i > 0 Then NoiGui = BoCham(Mid$(s, i + 1))
    For Each p In doc.Paragraphs
        If Mid$(CStr(p.Style), 6) = "KinhGuiMuc" Then
            s = BoCham(ChuTrong(p.Range.Text))
            If s <> "" Then NoiGui = NoiGui & IIf(NoiGui = "", "", "; ") & s
        End If
    Next
End Function

Private Function BoCham(ByVal s As String) As String
    s = Trim$(s)
    If Left$(s, 1) = "-" Then s = Trim$(Mid$(s, 2))
    Do While Right$(s, 1) = ";" Or Right$(s, 1) = "."
        s = Left$(s, Len(s) - 1)
    Loop
    BoCham = s
End Function

' Bản mới y hệt, để trống số và ngày ban hành
Public Function NhanBan(doc As Document) As Document
    Dim d As Document, tep As String, p As Paragraph
    Set d = BanSao(doc)
    tep = Environ$("TEMP") & "\ND30ban" & Format$(Now, "hhnnss") & ".dotx"
    d.SaveAs2 FileName:=tep, FileFormat:=wdFormatXMLTemplate, AddToRecentFiles:=False
    d.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
    Set d = Documents.Add(Template:=tep)
    d.AttachedTemplate = ""
    On Error Resume Next
    Kill tep                         ' chứa nguyên chữ của văn bản
    On Error GoTo 0
    For Each p In d.Paragraphs
        Select Case Mid$(CStr(p.Style), 6)
            Case "SoKyHieu": XoaSo d, p.Range
            Case "DiaDanh": XoaNgay d, p.Range
        End Select
    Next
    d.UndoClear
    Set NhanBan = d
End Function

' "Số: 07/STD-VP" -> "Số:      /STD-VP"
Private Sub XoaSo(d As Document, r As Range)
    Dim i As Long, j As Long, t As String
    t = r.Text
    For i = 1 To Len(t)
        If Mid$(t, i, 1) Like "#" Then Exit For
    Next
    j = i
    Do While Mid$(t, j, 1) Like "#"
        j = j + 1
    Loop
    If j > i And (Mid$(t, j, 1) = "/" Or Mid$(t, j, 1) = "-") Then d.Range(r.Characters(i).Start, r.Characters(j - 1).End).Text = "     "
End Sub

Private Sub XoaNgay(d As Document, r As Range)
    Dim t As String, i As Long, j As Long, x As Variant, q As Range
    For Each x In Array("tháng ", "ngày ")
        t = r.Text
        i = InStr(1, t, x, vbBinaryCompare)
        If i > 0 Then
            i = i + Len(x)
            j = i
            Do While Mid$(t, j, 1) Like "#"
                j = j + 1
            Loop
            If j > i Then
                Set q = d.Range(r.Characters(i).Start, r.Characters(j - 1).End)
                q.Text = "    "
            End If
        End If
    Next
End Sub

Public Sub LenhLienKet(ByVal viec As String)
    Dim doc As Document, moi As Document, cau As String, gui As String
    Set doc = ActiveDocument
    If viec = "vien" Then
        ChenVienDan doc
        Exit Sub
    End If
    If HeCua(doc) = "" Then
        Bao "Tool chưa biết đâu là số, ngày, trích yếu của văn bản này. Bấm Xử lý văn bản trước rồi thử lại."
        Exit Sub
    End If
    cau = CauVienDan(doc)
    Select Case viec
        Case "nhan"
            NhanBan(doc).Activate
            Application.StatusBar = "Đã tạo bản mới giống hệt, để trống số và ngày. Văn bản gốc giữ nguyên."
        Case "traloi"
            Set moi = MoTao("18-cong-van", "trả lời " & IIf(cau = "", GocTrich(ChuCua(doc, "TrichYeu")), cau), TenThuong(ChuCua(doc, "CoQuanBanHanh")))
        Case "theo"
            gui = NoiGui(doc)
            Set moi = MoTao("02a-quyet-dinh-truc-tiep", GocTrich(ChuCua(doc, "TrichYeu") & ChuCua(doc, "TrichYeuCongVan")), gui, cau)
    End Select
End Sub

' Chọn một hay nhiều file, chèn câu viện dẫn đủ số, ngày, cơ quan, trích yếu vào chỗ con trỏ
Private Sub ChenVienDan(doc As Document)
    Dim x As Variant, s As String, kq As New Collection, hong As String, ra As String, h As Object
    Set h = Application.FileDialog(3)
    h.Title = "Chọn văn bản cần viện dẫn"
    h.AllowMultiSelect = True
    h.Filters.Clear
    h.Filters.Add "Văn bản Word", "*.docx;*.doc;*.docm"
    If h.Show <> -1 Then Exit Sub
    For Each x In h.SelectedItems
        s = VienDanTep(x)
        If s = "" Then hong = hong & " " & Mid$(x, InStrRev(x, "\") + 1) & ";" Else kq.Add s
    Next
    doc.Activate
    ra = GhepVienDan(kq, Len(ChuTrong(Selection.Paragraphs(1).Range.Text)) = 0)
    If ra <> "" Then ChenChu doc, ra
    If hong <> "" Then Bao "Không thấy số, ký hiệu trong:" & hong & " bạn tự ghi phần này."
End Sub

' Đang ở dòng trống thì viết thành các dòng "Căn cứ ...;", đang giữa câu thì chỉ chèn câu
Public Function GhepVienDan(ds As Collection, ByVal dongTrong As Boolean) As String
    Dim i As Long
    For i = 1 To ds.Count
        If dongTrong Then
            GhepVienDan = GhepVienDan & IIf(i > 1, vbCr, "") & "Căn cứ " & ds(i) & IIf(i < ds.Count, ";", ".")
        Else
            GhepVienDan = GhepVienDan & IIf(i > 1, "; ", "") & ds(i)
        End If
    Next
End Function

Private Sub ChenChu(doc As Document, ByVal s As String)
    Dim r As Range
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    r.InsertAfter s
    r.Collapse wdCollapseEnd
    r.Select
End Sub

Public Function VienDanTep(ByVal tep As String) As String
    Dim d As Document
    Set d = MoDeDoc(tep)
    If d Is Nothing Then Exit Function
    VienDanTep = CauVienDan(d)
    d.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
End Function

' Bản mở kín đã nhận diện, chỉ để đọc. Nơi gọi đóng lại không lưu rồi gọi DonTam. Nothing là không mở được.
Public Function MoDeDoc(ByVal tep As String, Optional ByVal khongHoi As Boolean = False) As Document
    Dim n As Long, hong As String
    Set MoDeDoc = MoBan(tep, khongHoi)
    If MoDeDoc Is Nothing Then Exit Function
    If HeCua(MoDeDoc) = "" Then hong = NhanDienVanBan(MoDeDoc, n)
End Function

' Bản để đọc, đóng không lưu. File đang mở thì lấy bản sao, có cả chữ chưa lưu.
Public Function MoBan(ByVal tep As String, ByVal khongHoi As Boolean) As Document
    Dim x As Document
    For Each x In Documents
        If LCase$(x.FullName) = LCase$(tep) Then
            Set MoBan = BanSao(x)
            Exit Function
        End If
    Next
    Set MoBan = MoKin(tep, True, khongHoi)
End Function
