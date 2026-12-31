Option Explicit
' Soát mọi văn bản trong một thư mục rồi ghi ra một bảng chung. File được mở chỉ đọc và đóng không lưu, nên không file nào bị đổi.
Private Const TOI_DA As Long = 12       ' số mục kể tên cho mỗi loại, để một file nhiều lỗi không chiếm cả trang
Private tepTm As Collection
Private duongTm As String
Private conTm As Long                   ' số thư mục con, không soát nhưng phải nói ra
Private dangTm As Boolean, dungTm As Boolean
Private kqTm As Document

Public Sub MoThuMuc()
    Dim h As Object, s As String
    Set h = Application.FileDialog(4)
    h.Title = "Chọn thư mục có các văn bản cần soát"
    If h.Show <> -1 Then Exit Sub
    s = SoatThuMuc(h.SelectedItems(1))
    If s <> "" Then Bao s
End Sub

' Trả về lời báo khi không có gì để soát
Public Function SoatThuMuc(ByVal duong As String) As String
    Dim f As New frmHop, c As Object
    DocThuMuc duong
    If tepTm.Count = 0 Then
        SoatThuMuc = "Thư mục này không có file Word nào." & IIf(conTm > 0, " Tool không soát thư mục con, hãy chọn thẳng thư mục có văn bản.", "")
        Exit Function
    End If
    Set kqTm = Nothing
    dangTm = False: dungTm = False
    f.Tag = "thumuc"
    f.DatKho 360, 172
    Set c = f.Them("Label", "tong", 18, 16, 324, 22, "Soát " & tepTm.Count & " văn bản")
    c.Font.Size = 12.75
    c.Font.Bold = True
    f.Them "Label", "ct", 18, 44, 324, 70, "Chỉ đọc, không sửa file nào. Xong thì mở một bảng ghi lỗi của từng văn bản." & _
        IIf(conTm > 0, " Có " & conTm & " thư mục con không được soát.", "") & IIf(tepTm.Count > 20, " Nhiều file nên có thể mất vài phút, bấm Dừng lúc nào cũng được.", "")
    Set c = f.Nut("het", 18, 126, 324, 30, "Bắt đầu soát", "chinh")
    c.Default = True
    NutEsc f
    f.Mo
    f.Thao
    Unload f
    If Not kqTm Is Nothing Then kqTm.Activate
    Set kqTm = Nothing
End Function

Public Sub SuKienThuMuc(f As frmHop, ByVal ten As String)
    If ten <> "het" And ten <> "huy" Then Exit Sub
    If dangTm Then
        dungTm = True
        f.DatNut "het", "Đang dừng...", False
    ElseIf ten = "huy" Then
        f.Hide
    Else
        dangTm = True
        On Error GoTo Hong
        ChaySoat f
        dangTm = False
        f.Hide
    End If
    Exit Sub
Hong:
    dangTm = False
    Err.Raise Err.Number, , Err.Description
End Sub

' Dir$ không đọc được tên file có dấu
Private Sub DocThuMuc(ByVal duong As String)
    Dim fso As Object, x As Object, s As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set tepTm = New Collection
    duongTm = duong
    conTm = fso.GetFolder(duong).SubFolders.Count
    For Each x In fso.GetFolder(duong).Files
        s = LCase$(fso.GetExtensionName(x.Name))
        If (s = "docx" Or s = "doc" Or s = "docm") And Left$(x.Name, 2) <> Chr$(126) & "$" Then tepTm.Add CStr(x.Path)
    Next
End Sub

Private Sub ChaySoat(f As frmHop)
    Dim x As Variant, kq As New Collection, i As Long, ten As String, bao1 As Long, tuDien As String
    tuDien = DocTuDien()
    bao1 = Application.DisplayAlerts
    Application.DisplayAlerts = wdAlertsNone
    f.DatNut "het", "Dừng", True
    For Each x In tepTm
        i = i + 1
        ten = Mid$(x, InStrRev(x, "\") + 1)
        f.Controls("tong").Caption = "Đang soát " & i & " trên " & tepTm.Count
        f.Controls("ct").Caption = ten
        Application.StatusBar = "ND30: đang soát " & i & " trên " & tepTm.Count
        f.Repaint
        DoEvents                             ' để nút Dừng nhận được chuột
        If dungTm Or Not (f.Visible Or dangThu) Then Exit For
        kq.Add SoatTep(x, ten, tuDien)
    Next
    Application.DisplayAlerts = bao1
    Application.StatusBar = " "
    If kq.Count > 0 Then Set kqTm = VietBang(kq)
End Sub

' Array(tên, đường dẫn, số phải sửa, số cần xem, số chữ nghi sai, cụ thể). Số -1 là chưa soát được, trong bảng ghi dấu gạch.
Private Function SoatTep(ByVal duong As String, ByVal ten As String, ByVal tuDien As String) As Variant
    Dim d As Document, kq As Variant, l As clsLoi, n(2) As Long, chu(2) As String, i As Long, phongCu As Boolean, he As String, s As String, ds As Collection
    kq = Array(ten, duong, -1, -1, -1, "Không mở được. File hỏng, có mật khẩu hoặc Word không đọc được.")
    TatVe
    On Error GoTo Hong
    Set d = MoDeDoc(duong, True)
    If Not d Is Nothing Then
        he = HeCua(d)
        Set ds = KiemTraVanBan(d)
        For Each l In ds
            If l.Ma = "phong_cu" Then phongCu = True
            i = IIf(l.Loai = "sai", 0, 1)
            s = l.Ten
            If l.Dang <> "" And InStr(1, s, Left$(l.Dang, 20), vbBinaryCompare) = 0 Then s = s & " (" & Left$(l.Dang, 70) & IIf(Len(l.Dang) > 70, ChrW(8230), "") & ")"
            GhiMuc n(i), chu(i), s
        Next
        If he <> "KHAC" And Not phongCu Then     ' chữ phông cũ thì từ nào cũng thành sai
            Set ds = SoatVanBan(d, tuDien)
            For Each l In ds
                GhiMuc n(2), chu(2), l.Ten & IIf(l.Dung <> "", " " & ChrW(8594) & " " & l.Dung, "")
            Next
        End If
        Set l = Nothing
        Set ds = Nothing
        s = IIf(he = "", "Chưa nhận ra các phần của văn bản nên chỉ xét được khổ giấy, lề, số trang và chính tả." & Chr$(11), "")
        If he = "KHAC" Then s = s & "Trang bìa: chỉ xét định dạng các dòng của bìa." & Chr$(11)
        If phongCu Then s = s & "Có chữ phông cũ nên chưa soát chính tả." & Chr$(11)
        For i = 0 To 2
            If n(i) > TOI_DA Then chu(i) = chu(i) & "; và " & (n(i) - TOI_DA) & " mục nữa"
            If n(i) > 0 Then s = s & Choose(i + 1, "Phải sửa: ", "Cần xem: ", "Chữ nghi sai: ") & chu(i) & "." & Chr$(11)
        Next
        If n(0) + n(1) + n(2) = 0 Then s = s & "Không thấy chỗ sai." & Chr$(11)
        kq = Array(ten, duong, n(0), n(1), IIf(phongCu Or he = "KHAC", -1, n(2)), Left$(s, Len(s) - 1))
    End If
Xong:
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
    BatVe
    SoatTep = kq
    Exit Function
Hong:
    kq = Array(ten, duong, -1, -1, -1, "Chưa soát xong. Word báo: " & Sach(Err.Description))
    Resume Xong
End Function

Private Sub GhiMuc(n As Long, chu As String, ByVal s As String)
    n = n + 1
    If n <= TOI_DA Then chu = chu & IIf(chu = "", "", "; ") & Sach(s)
End Sub

' Tab và dấu xuống dòng trong chữ của văn bản sẽ làm lệch ô của bảng
Private Function Sach(ByVal s As String) As String
    Dim x As Variant
    For Each x In Array(vbTab, vbCr, vbLf, Chr$(7), Chr$(11), Chr$(12))
        s = Replace(s, x, " ")
    Next
    Sach = Trim$(s)
End Function

Private Function VietBang(kq As Collection) As Document
    Dim d As Document, t As Table, x As Variant, s As String, i As Long, sach1 As Long, hong As Long, r As Range
    For Each x In kq
        i = i + 1
        If x(2) < 0 Then
            hong = hong + 1
        ElseIf x(2) = 0 And x(3) = 0 And x(4) <= 0 Then
            sach1 = sach1 + 1
        End If
        s = s & vbCr & i & vbTab & Sach(x(0)) & vbTab & SoO(x(2)) & vbTab & SoO(x(3)) & vbTab & SoO(x(4)) & vbTab
    Next
    TatVe
    Set t = BangNgang("KẾT QUẢ SOÁT THƯ MỤC" & vbCr & duongTm & vbCr & _
        "Đã soát " & kq.Count & " trên " & tepTm.Count & " văn bản, ngày " & Format$(Now, "dd\/mm\/yyyy") & ". Có chỗ cần sửa hoặc xem lại: " & (kq.Count - sach1 - hong) & _
        ". Không thấy chỗ sai: " & sach1 & ". Không đọc được: " & hong & "." & _
        IIf(kq.Count < tepTm.Count, " Bạn đã bấm Dừng, còn " & (tepTm.Count - kq.Count) & " văn bản chưa soát.", "") & _
        IIf(conTm > 0, " Có " & conTm & " thư mục con không được soát.", "") & vbCr & _
        "Bấm giữ Ctrl rồi bấm vào tên để mở văn bản. Không file nào bị sửa. Kết quả chỉ để tham khảo, người soạn vẫn phải đọc lại.", _
        "TT" & vbTab & "Văn bản" & vbTab & "Phải sửa" & vbTab & "Cần xem" & vbTab & "Chữ nghi sai" & vbTab & "Cụ thể" & s, Array(28, 170, 46, 46, 50, 416), 5)
    Set d = t.Range.Document
    i = 1
    For Each x In kq
        i = i + 1
        Set r = t.Cell(i, 2).Range
        r.MoveEnd wdCharacter, -1
        d.Hyperlinks.Add Anchor:=r, Address:=x(1)
        t.Cell(i, 6).Range.Text = x(5)       ' ghi sau khi có bảng, vì dấu xuống dòng làm ConvertToTable tách hàng
        If x(2) <> 0 Then t.Cell(i, 3).Range.Font.Color = MauSai()
    Next
    BatVe
    Set VietBang = d
End Function

' Văn bản mới khổ A4 ngang: dau gồm bốn đoạn, dòng đầu là tiêu đề, rồi tới bảng. Cột từ 3 đến cotGiua và cột 1 căn giữa.
Public Function BangNgang(ByVal dau As String, ByVal hang As String, rong As Variant, ByVal cotGiua As Long) As Table
    Dim d As Document, t As Table, i As Long
    Set d = Documents.Add
    d.PageSetup.Orientation = wdOrientLandscape
    d.PageSetup.PageWidth = 841.9: d.PageSetup.PageHeight = 595.3
    d.PageSetup.LeftMargin = MillimetersToPoints(15): d.PageSetup.RightMargin = MillimetersToPoints(15)
    d.PageSetup.TopMargin = MillimetersToPoints(15): d.PageSetup.BottomMargin = MillimetersToPoints(15)
    d.Content.Text = dau & vbCr & hang
    With d.Content
        .Font.Name = "Times New Roman"
        .Font.Size = 11
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 4
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .NoProofing = True
    End With
    d.Paragraphs(1).Range.Font.Size = 14
    d.Paragraphs(1).Range.Font.Bold = True
    Set t = d.Range(d.Paragraphs(5).Range.Start, d.Content.End).ConvertToTable(Separator:=wdSeparateByTabs, NumColumns:=UBound(rong) + 1)
    t.Borders.Enable = True
    t.AllowAutoFit = False
    t.Rows.AllowBreakAcrossPages = False
    d.Paragraphs(d.Paragraphs.Count).Range.Font.Size = 1       ' đoạn trống sau bảng, để cỡ thường thì có khi thành một trang trắng
    d.Paragraphs(d.Paragraphs.Count).SpaceAfter = 0
    For i = 1 To UBound(rong) + 1
        t.Columns(i).Width = rong(i - 1)
        If i = 1 Or (i > 2 And i <= cotGiua) Then CanGiua t, i
    Next
    t.Rows(1).HeadingFormat = True
    t.Rows(1).Range.Font.Bold = True
    t.Rows(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Set BangNgang = t
End Function

Private Function SoO(ByVal n As Long) As String
    SoO = IIf(n < 0, "-", CStr(n))
End Function

Private Sub CanGiua(t As Table, ByVal cot As Long)
    Dim i As Long
    For i = 1 To t.Rows.Count
        t.Cell(i, cot).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Next
End Sub
