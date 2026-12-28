Option Explicit

' kh: một dòng của DanhMuc đã tách. Ô nào để trống thì văn bản giữ nguyên chữ gợi ý.
Public Function TaoVanBan(kh() As String, ByVal trich As String, ByVal gui As String, ByVal soan As String, _
        ByVal nguoiKy As String, ByVal nhan As String) As Document
    Dim doc As Document, he As String, duong As String
    he = kh(0)
    ' Word tin thư mục Templates và Startup, không tin thư mục con của Startup: khung tải từ mạng để ở đó sẽ bị chặn
    If Left$(kh(1), 3) = "..\" Then
        duong = ThisDocument.Path & "\ND30-khung\" & Mid$(kh(1), 4) & ".dotx"
    Else
        duong = Environ$("APPDATA") & "\Microsoft\Templates\ND30-" & IIf(he = "DANG", "dang-", "hanh-chinh-") & kh(1) & ".dotx"
    End If
    If Dir$(duong) = "" Then
        Err.Raise vbObjectError + 1, , "Không thấy khung " & duong & ". Hãy chạy lại Cai-dat-ND30.cmd."
    End If
    On Error Resume Next
    Set doc = Documents.Add(Template:=duong)
    On Error GoTo 0
    If doc Is Nothing Then
        Err.Raise vbObjectError + 1, , "Word không mở được khung " & duong & ". Nếu là khung riêng tải từ mạng, Word chặn vì chưa tin file đó."
    End If
    doc.Variables.Add "ND30_khung", kh(1)
    Dien doc, "co_quan_ban_hanh", DocDonVi(he, "ban_hanh")
    If DocDonVi(he, "chu_quan") = "" And DocDonVi(he, "ban_hanh") <> "" Then
        XoaDoan doc, "co_quan_chu_quan"
    Else
        Dien doc, "co_quan_chu_quan", DocDonVi(he, "chu_quan")
    End If
    Dien doc, "ky_hieu_co_quan", DocDonVi(he, "tat")
    Dien doc, "dia_danh", DocDonVi(he, "dia_danh")
    Dien doc, "nam", CStr(Year(Date))
    If kh(1) Like "*-cong-van" Then trich = BoVeViec(trich)      ' khung đã in sẵn V/v
    Dien doc, "trich_yeu", trich
    Dien doc, "ky_hieu_don_vi", soan
    Dien doc, "don_vi_soan_thao", soan
    DienNguoiKy doc, he, nguoiKy
    DienKinhGui doc, gui
    DienNoiNhan doc, nhan
    If he = "ND30" Then KeDuoiCoQuan doc
    Set TaoVanBan = doc
End Function

Private Function BoVeViec(ByVal s As String) As String
    BoVeViec = Trim$(s)
    If LCase$(Left$(BoVeViec, 4)) = "v/v " Then BoVeViec = Trim$(Mid$(BoVeViec, 5))
    If KhongDau(Left$(BoVeViec, 8)) = "ve viec " Then BoVeViec = Trim$(Mid$(BoVeViec, 9))
End Function

Private Sub Dien(doc As Document, ByVal nhan As String, ByVal chu As String)
    Dim cc As ContentControl
    If chu = "" Then Exit Sub
    For Each cc In doc.SelectContentControlsByTag(nhan)
        cc.Range.Text = chu
        cc.Range.Style = doc.Styles(wdStyleDefaultParagraphFont)   ' bỏ màu xám của chữ gợi ý
    Next
End Sub

Private Sub XoaDoan(doc As Document, ByVal nhan As String)
    Dim cc As ContentControls
    Set cc = doc.SelectContentControlsByTag(nhan)
    If cc.Count > 0 Then cc(1).Range.Paragraphs(1).Range.Delete
End Sub

' "KT. GIÁM ĐỐC, PHÓ GIÁM ĐỐC: Trần Thị B": trước dấu : là chức vụ, dấu , là xuống dòng
Private Sub DienNguoiKy(doc As Document, ByVal he As String, ByVal s As String)
    Dim i As Long, cv As String, m() As String
    i = InStrRev(s, ":")
    Dien doc, "ho_ten_ky", Trim$(Mid$(s, i + 1))
    If i < 2 Then Exit Sub       ' chỉ gõ họ tên, không có chức vụ
    cv = Trim$(Left$(s, i - 1))
    If he = "DANG" Then
        m = Split(cv, ",", 2)
        If UBound(m) = 1 Then
            Dien doc, "quyen_han", Trim$(m(0))
            Dien doc, "chuc_vu_ky", Trim$(m(1))
        Else
            XoaDoan doc, "quyen_han"
            Dien doc, "chuc_vu_ky", cv
        End If
    Else
        Dien doc, "chuc_vu_ky", Replace(Replace(cv, ", ", ","), ",", Chr$(11))
    End If
End Sub

Public Function TachNoiNhan(ByVal gui As String) As Collection
    Dim kq As New Collection, x As Variant
    For Each x In Split(gui, ";")
        If Trim$(x) <> "" Then kq.Add Trim$(x)
    Next
    Set TachNoiNhan = kq
End Function

' Một nơi: viết cùng dòng. Từ hai nơi: mỗi nơi một dòng có gạch đầu dòng.
Private Sub DienKinhGui(doc As Document, ByVal gui As String)
    Dim noi As Collection, muc As New Collection, p As Paragraph, dau As Range, r As Range, i As Long, s As String
    Set noi = TachNoiNhan(gui)
    If noi.Count = 0 Then Exit Sub
    For Each p In doc.Paragraphs
        s = Mid$(CStr(p.Style), 6)
        If s = "KinhGuiMuc" Then
            muc.Add p.Range
        ElseIf s = "KinhGui" Or s = "KinhTrinh" Then
            Set dau = p.Range
        End If
    Next
    If dau Is Nothing Or muc.Count = 0 Then Exit Sub
    For i = muc.Count To 2 Step -1
        muc(i).Delete
    Next
    If noi.Count = 1 Then
        muc(1).Delete
        Set r = dau.Duplicate
        r.MoveEnd wdCharacter, -1
        r.InsertAfter " " & noi(1)
    Else
        s = ""
        For i = 1 To noi.Count
            s = s & "- " & noi(i) & IIf(i < noi.Count, ";" & vbCr, ".")
        Next
        Set r = muc(1)
        r.MoveEnd wdCharacter, -1
        r.Text = s
        r.Style = doc.Styles(wdStyleDefaultParagraphFont)
    End If
End Sub

' Mỗi nơi một dòng, đặt trước dòng Lưu có sẵn trong khung
Private Sub DienNoiNhan(doc As Document, ByVal nhan As String)
    Dim cc As ContentControls, noi As Collection, r As Range, i As Long, s As String
    Set noi = TachNoiNhan(nhan)
    Set cc = doc.SelectContentControlsByTag("noi_nhan_1")
    If noi.Count = 0 Or cc.Count = 0 Then Exit Sub
    For i = 1 To noi.Count
        s = s & IIf(i > 1, vbCr, "") & "- " & noi(i) & ";"
    Next
    Set r = cc(1).Range.Paragraphs(1).Range
    r.MoveEnd wdCharacter, -1
    r.Text = s
    r.Style = doc.Styles(wdStyleDefaultParagraphFont)
End Sub

' Khung riêng của đơn vị: mọi file .dotx trong ND30-khung\rieng. Dir$ chỉ đọc đúng tên file không dấu.
Public Function MoiKhung() As String
    Dim f As String, ten As String
    MoiKhung = DanhMuc()
    f = Dir$(ThisDocument.Path & "\ND30-khung\rieng\*.dotx")
    Do While f <> ""
        ten = Left$(f, Len(f) - 5)
        MoiKhung = MoiKhung & vbLf & "ND30|..\rieng\" & ten & "|" & Replace(ten, "-", " ") & _
            "|,trich_yeu,kinh_gui_1,ky_hieu_don_vi,ho_ten_ky,noi_nhan_1,|" & HinhMacDinh() & "||Khung riêng của đơn vị.|2"
        f = Dir$()
    Loop
End Function

' Đường kẻ dài 40% dòng chữ tên cơ quan (quy định từ 1/3 đến 1/2)
Private Sub KeDuoiCoQuan(doc As Document)
    Dim o As Range, ten As Range, ke As Paragraph, a As Double, b As Double, rong As Double, le As Double
    On Error GoTo Thoi   ' đo không được thì giữ đường kẻ sẵn có trong khung
    Set o = doc.Tables(1).Cell(1, 1).Range
    Set ke = o.Paragraphs(o.Paragraphs.Count)
    If CStr(ke.Style) <> "ND30 Ke" Then Exit Sub
    Set ten = o.Paragraphs(o.Paragraphs.Count - 1).Range
    rong = doc.Tables(1).Cell(1, 1).Width
    ten.MoveEnd wdCharacter, -1
    a = doc.Range(ten.Start, ten.Start).Information(wdHorizontalPositionRelativeToPage)
    b = doc.Range(ten.End, ten.End).Information(wdHorizontalPositionRelativeToPage)
    If doc.Range(ten.Start, ten.Start).Information(wdVerticalPositionRelativeToPage) <> _
       doc.Range(ten.End, ten.End).Information(wdVerticalPositionRelativeToPage) Then
        b = a + rong   ' tên dài hơn một dòng
    End If
    If b - a < 20 Then Exit Sub
    le = (rong - (b - a) * 0.4) / 2
    ke.LeftIndent = le
    ke.RightIndent = le
Thoi:
End Sub
