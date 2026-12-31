Option Explicit
' "Mẫu của tôi": người dùng lưu văn bản của mình thành mẫu có ô điền, lần sau chỉ điền các ô đó.
' Mỗi mẫu là một file ND30mau-<mã>.dotx trong thư mục Templates của Word. Tên, nhóm, ghim nằm trong registry,
' giá trị đã điền nằm ở mục riêng của registry nên không bao giờ đi theo file mẫu.
Private Const UNGDUNG As String = "ND30-AddIn"
Private Const NHAN_O As String = "nd30mau"
Private Const KHONG_GIAN As String = "urn:nd30:bo-mau"
Private soTam As Long

Public Function DuongMau(ByVal id As String) As String
    DuongMau = Environ$("APPDATA") & "\Microsoft\Templates\ND30mau-" & id & ".dotx"
End Function

Public Function MaMoi() As String
    Dim i As Long
    Do
        i = i + 1
        MaMoi = Format$(Now, "yymmddhhnnss") & i
    Loop While Dir$(DuongMau(MaMoi)) <> ""
End Function

' ---------- Danh sách ----------
' Mỗi mục là Array(mã, tên, nhóm, ghim). Mẫu ghim đứng trước, rồi theo nhóm và tên.
Public Function DsMau(Optional ByVal tim As String = "") As Collection
    Dim kq As New Collection, f As String, id As String, m() As String, khoa As String, i As Long, q As String
    Dim cacKhoa As New Collection
    q = KhongDau(Trim$(tim))
    f = Dir$(DuongMau("*"))
    Do While f <> ""
        id = Mid$(f, 9, Len(f) - 13)
        m = Split(ThongTin(id), vbLf)
        If q = "" Or InStr(KhongDau(m(0) & " " & m(1)), q) > 0 Then
            khoa = IIf(m(2) = "1", "0", "1") & KhongDau(m(1)) & vbTab & KhongDau(m(0))
            For i = 1 To kq.Count
                If khoa < cacKhoa(i) Then Exit For
            Next
            If i > kq.Count Then
                kq.Add Array(id, m(0), m(1), m(2))
                cacKhoa.Add khoa
            Else
                kq.Add Array(id, m(0), m(1), m(2)), , i
                cacKhoa.Add khoa, , i
            End If
        End If
        f = Dir$()
    Loop
    Set DsMau = kq
End Function

Private Function ThongTin(ByVal id As String) As String
    ThongTin = V(GetSetting(UNGDUNG, "mau", id, ""))
    If UBound(Split(ThongTin & vbLf, vbLf)) < 3 Then ThongTin = "Mẫu " & id & vbLf & vbLf
End Function

Public Sub GhiThongTin(ByVal id As String, ByVal ten As String, ByVal nhom As String, ByVal ghim As String)
    SaveSetting UNGDUNG, "mau", id, MaHoa(ten & vbLf & nhom & vbLf & ghim)
End Sub

' Mã của mẫu trùng tên, "" là chưa có
Public Function MauTrungTen(ByVal ten As String) As String
    Dim x As Variant
    For Each x In DsMau()
        If LCase$(x(1)) = LCase$(Trim$(ten)) Then MauTrungTen = x(0)
    Next
End Function

Public Function TenKhac(ByVal ten As String) As String
    Dim i As Long
    i = 1
    Do
        i = i + 1
        TenKhac = ten & " (" & i & ")"
    Loop While MauTrungTen(TenKhac) <> ""
End Function

Public Sub XoaMau(ByVal id As String)
    Kill DuongMau(id)
    XoaGiaTri id
    On Error Resume Next             ' mẫu chưa có thông tin trong registry thì lệnh này báo lỗi
    DeleteSetting UNGDUNG, "mau", id
End Sub

' ---------- Giá trị đã điền ----------
Public Function DocGiaTri(ByVal id As String, ByVal o As String) As String
    DocGiaTri = V(GetSetting(UNGDUNG, "mau_" & id, MaHoa(o), ""))
End Function

Public Sub GhiGiaTri(ByVal id As String, ByVal o As String, ByVal s As String)
    SaveSetting UNGDUNG, "mau_" & id, MaHoa(o), MaHoa(s)
End Sub

Public Sub XoaGiaTri(ByVal id As String)
    On Error Resume Next             ' chưa nhớ gì thì không có mục để xóa
    DeleteSetting UNGDUNG, "mau_" & id
End Sub

' ---------- Lưu ----------
' cho: mỗi mục là Array(tên ô, Range trong doc). Làm trên bản sao, văn bản của người dùng không bị đụng tới.
' Trả về "" nếu xong.
Public Function LuuMau(doc As Document, cho As Collection, ByVal id As String, ByVal ten As String, ByVal nhom As String, ByVal ghim As String) As String
    Dim moi As Document, x As Variant, r As Range, cc As ContentControl, rs As New Collection, i As Long, bao1 As Long
    If doc.Revisions.Count > 0 Then
        LuuMau = "Văn bản còn sửa đổi chưa chấp nhận, chữ đã xóa vẫn nằm trong file. Vào tab Xem lại, chấp nhận hoặc từ chối hết rồi lưu lại."
        Exit Function
    End If
    bao1 = Application.DisplayAlerts
    On Error GoTo Hong
    Application.DisplayAlerts = wdAlertsNone
    Set moi = MoXml(doc.WordOpenXML)
    If moi Is Nothing Then Err.Raise 1000, , "Word không mở được bản sao của văn bản."
    If moi.Content.Text <> doc.Content.Text Then Err.Raise 1000, , "bản sao không giống văn bản gốc."
    moi.TrackRevisions = False
    For Each x In cho
        Set r = moi.Range(x(1).Start, x(1).End)
        If r.Text <> x(1).Text Then Err.Raise 1000, , "không tìm lại được chỗ của ô " & x(0) & "."
        rs.Add r
    Next
    ' ô cũ và ô của khung nằm đúng chỗ đánh dấu thì gỡ vỏ, chỉ giữ chữ
    For i = moi.ContentControls.Count To 1 Step -1
        If moi.ContentControls(i).Tag = NHAN_O Then moi.ContentControls(i).Delete False
    Next
    For i = 1 To rs.Count
        GoVo rs(i)
        Set r = rs(i)
        r.Text = "[" & cho(i)(0) & "]"
        Set cc = moi.ContentControls.Add(wdContentControlText, r)
        cc.Title = Left$(cho(i)(0), 64)
        cc.Tag = NHAN_O
        cc.MultiLine = True
    Next
    If moi.Comments.Count > 0 Then moi.DeleteAllComments
    moi.RemoveDocumentInformation wdRDIDocumentProperties
    GhiMau moi, id, ten, nhom, ghim, doc
    Set moi = Nothing
    DonTam
    Application.DisplayAlerts = bao1
    Exit Function
Hong:
    LuuMau = "Chưa lưu được mẫu: " & Err.Description
    On Error Resume Next
    If Not moi Is Nothing Then moi.Close SaveChanges:=wdDoNotSaveChanges
    DonTam
    Application.DisplayAlerts = bao1
End Function

Private Sub GoVo(r As Range)
    Dim cc As ContentControl, i As Long
    Set cc = r.ParentContentControl
    If Not cc Is Nothing Then
        cc.LockContentControl = False
        cc.LockContents = False
        If cc.ShowingPlaceholderText Then cc.Range.Text = "x"
        If cc.Range.Text = "x" Then r.SetRange cc.Range.Start, cc.Range.End
        cc.Delete False
    End If
    For i = r.ContentControls.Count To 1 Step -1
        r.ContentControls(i).LockContentControl = False
        r.ContentControls(i).Delete False
    Next
End Sub

Private Sub GhiMau(d As Document, ByVal id As String, ByVal ten As String, ByVal nhom As String, ByVal ghim As String, Optional goc As Document = Nothing)
    Dim tam As String
    DatBien d, "ND30_mau_ten", ten
    DatBien d, "ND30_mau_nhom", nhom
    ' ghi ra tên tạm trước, ghi xong mới thay mẫu cũ, để hỏng giữa chừng thì mẫu cũ còn nguyên
    tam = DuongMau(id & "m")
    d.SaveAs2 FileName:=tam, FileFormat:=wdFormatXMLTemplate, AddToRecentFiles:=False
    d.Close SaveChanges:=wdDoNotSaveChanges
    If Not goc Is Nothing Then
        If LCase$(goc.FullName) = LCase$(DuongMau(id)) Then goc.Close SaveChanges:=wdDoNotSaveChanges   ' đang sửa chính file mẫu này
    End If
    If Dir$(DuongMau(id)) <> "" Then Kill DuongMau(id)
    Name tam As DuongMau(id)
    GhiThongTin id, ten, nhom, ghim
End Sub

Private Sub DatBien(d As Document, ByVal ten As String, ByVal s As String)
    Dim x As Variable
    For Each x In d.Variables
        If x.Name = ten Then
            x.Delete
            Exit For
        End If
    Next
    If s <> "" Then d.Variables.Add ten, s
End Sub

Public Function DocBien(d As Document, ByVal ten As String) As String
    Dim x As Variable
    For Each x In d.Variables
        If x.Name = ten Then DocBien = x.Value
    Next
End Function

Public Function BanSao(doc As Document) As Document
    Set BanSao = MoXml(doc.WordOpenXML)
    If BanSao Is Nothing Then Err.Raise 1000, , "Word không mở được bản sao của văn bản."
End Function

' Bản sao đủ mọi phần, kể cả chữ chưa lưu, mà không đổi tên hay trạng thái của văn bản gốc
Private Function MoXml(ByVal s As String) As Document
    Dim b() As Byte, n As Integer, tepTam As String
    soTam = soTam + 1            ' hai bản sao mở trong cùng một giây không được trùng tên
    tepTam = Environ$("TEMP") & "\ND30mau" & Format$(Now, "hhnnss") & "-" & soTam & ".xml"
    b = ChrW(&HFEFF) & Mid$(s, InStr(s, "?>") + 2)      ' ghi UTF-16 nên bỏ dòng khai báo mã hóa cũ
    n = FreeFile
    Open tepTam For Binary Access Write As #n
    Put #n, , b
    Close #n
    Set MoXml = MoKin(tepTam, False)
End Function

' khongHoi: file có mật khẩu thì bỏ qua, không hiện hộp hỏi. File không có mật khẩu thì Word bỏ qua chữ này.
' File từ nơi khác có thể trỏ tới một file mẫu chứa macro ở xa, nên tắt macro trong lúc mở
Public Function MoKin(ByVal duong As String, ByVal chiDoc As Boolean, Optional ByVal khongHoi As Boolean = False) As Document
    Dim muc As Long
    muc = Application.AutomationSecurity
    Application.AutomationSecurity = 3
    On Error Resume Next
    Set MoKin = Documents.Open(FileName:=duong, ConfirmConversions:=False, ReadOnly:=chiDoc, AddToRecentFiles:=False, PasswordDocument:=IIf(khongHoi, "ND30-khong-hoi", ""), Visible:=False)
    On Error GoTo 0
    Application.AutomationSecurity = muc
End Function

Public Sub DonTam()
    Dim s As String, ds As String, x As Variant
    On Error Resume Next
    s = Dir$(Environ$("TEMP") & "\ND30mau*.xml")
    Do While s <> ""
        ds = ds & "|" & s
        s = Dir$()
    Loop
    ' Chứa nguyên chữ của văn bản nên không để lại. File Word còn đang mở thì không xóa được, lần gọi sau sẽ xóa.
    For Each x In Split(Mid$(ds, 2), "|")
        Kill Environ$("TEMP") & "\" & x
    Next
End Sub

' Các chỗ khác có đúng chữ đó, để một ô thay được mọi chỗ và chữ cũ không sót lại trong mẫu
Public Function ChoGiong(doc As Document, r As Range) As Collection
    Dim kq As New Collection, t As Range, s As String
    Set ChoGiong = kq
    s = r.Text
    If Len(s) < 4 Or Len(s) > 200 Then Exit Function
    Set t = doc.Content
    t.Find.ClearFormatting
    Do While t.Find.Execute(FindText:=Replace(s, "^", "^^"), MatchCase:=True, MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop)
        If t.Text = s And (t.End <= r.Start Or t.Start >= r.End) Then
            If Not LaChuSo(doc, t.Start - 1) And Not LaChuSo(doc, t.End) Then kq.Add t.Duplicate
        End If
        t.Collapse wdCollapseEnd
    Loop
End Function

Private Function LaChuSo(doc As Document, ByVal cho As Long) As Boolean
    Dim s As String
    If cho < 0 Or cho >= doc.Content.End Then Exit Function
    s = doc.Range(cho, cho + 1).Text
    LaChuSo = (LCase$(s) <> UCase$(s)) Or s Like "#"
End Function

' ---------- Dùng mẫu ----------
' Các ô của một mẫu đang mở: mỗi mục là Array(tên ô, Range)
Public Function CacCho(d As Document) As Collection
    Dim cc As ContentControl, kq As New Collection
    For Each cc In d.ContentControls
        If cc.Tag = NHAN_O Then kq.Add Array(cc.Title, cc.Range)
    Next
    Set CacCho = kq
End Function

' Tên các ô theo thứ tự trong văn bản, mỗi tên một lần
Public Function TenCacO(ByVal id As String) As Collection
    Dim d As Document, x As Variant, kq As New Collection
    Set d = MoMauMoi(id, False)
    For Each x In CacCho(d)
        If Not CoMuc2(kq, x(0)) Then kq.Add CStr(x(0)), "k" & MaHoa(x(0))
    Next
    d.Close SaveChanges:=wdDoNotSaveChanges
    Set TenCacO = kq
End Function

Private Function CoMuc2(ds As Collection, ByVal ten As String) As Boolean
    Dim x As Variant
    For Each x In ds
        If x = ten Then CoMuc2 = True
    Next
End Function

Private Function MoMauMoi(ByVal id As String, ByVal hien As Boolean) As Document
    On Error Resume Next
    Set MoMauMoi = Documents.Add(Template:=DuongMau(id), Visible:=hien)
    On Error GoTo 0
    If MoMauMoi Is Nothing Then Err.Raise 1000, , "Word không mở được file mẫu " & DuongMau(id) & "."
End Function

' ten, gt: hai danh sách cùng thứ tự. Ô để trống thì giữ chữ [tên ô] cho người dùng thấy mà điền sau.
Public Function TaoTuMau(ByVal id As String, ten As Collection, gt As Collection, Optional ByVal hien As Boolean = True) As Document
    Dim d As Document, cc As ContentControl, i As Long, j As Long
    Set d = MoMauMoi(id, hien)
    For i = d.ContentControls.Count To 1 Step -1
        Set cc = d.ContentControls(i)
        If cc.Tag = NHAN_O Then
            For j = 1 To ten.Count
                If ten(j) = cc.Title And gt(j) <> "" Then
                    cc.Range.Text = gt(j)
                    cc.Delete False
                    Exit For
                End If
            Next
        End If
    Next
    DatBien d, "ND30_mau_ten", ""
    DatBien d, "ND30_mau_nhom", ""
    d.AttachedTemplate = ""          ' còn gắn thì Word giữ file, không xóa hay lưu đè mẫu được
    d.UndoClear
    Set TaoTuMau = d
End Function

' ---------- Xuất, nhập ----------
Public Sub XuatMau(ByVal id As String, ByVal duong As String)
    Dim d As Document
    Set d = Documents.Open(FileName:=DuongMau(id), ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    On Error GoTo Hong
    d.SaveAs2 FileName:=duong, FileFormat:=wdFormatXMLTemplate, AddToRecentFiles:=False
    d.Close SaveChanges:=wdDoNotSaveChanges
    Exit Sub
Hong:
    duong = Err.Description
    d.Close SaveChanges:=wdDoNotSaveChanges
    Err.Raise 1000, , duong
End Sub

' Cả bộ nằm trong một file .docx: mỗi mẫu là một phần dữ liệu XML ẩn, trang giấy chỉ có lời chỉ dẫn.
' Để Word tự ghi file vì lệnh ghi file của VBA không đọc được thư mục có tên tiếng Việt.
Public Function XuatBo(ByVal duong As String) As Long
    Dim bo As Document, x As Variant, loi As String
    Set bo = Documents.Add(Visible:=False)
    On Error GoTo Hong
    For Each x In DsMau()
        ThemMauVao bo, x(0)
        XuatBo = XuatBo + 1
        loi = loi & vbCr & XuatBo & ". " & x(1)
    Next
    bo.Content.Text = "Bộ mẫu ND30. Để dùng, mở Word, vào tab Thể thức, bấm Mẫu của tôi, bấm Nhập từ file rồi chọn file này. Đừng sửa và lưu lại file." & vbCr & "Các mẫu trong file:" & loi
    bo.RemoveDocumentInformation wdRDIDocumentProperties
    bo.SaveAs2 FileName:=duong, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    bo.Close SaveChanges:=wdDoNotSaveChanges
    Exit Function
Hong:
    loi = Err.Description
    bo.Close SaveChanges:=wdDoNotSaveChanges
    Err.Raise 1000, , loi
End Function

Public Sub ThemMauVao(bo As Document, ByVal id As String)
    Dim d As Document, s As String
    Set d = Documents.Open(FileName:=DuongMau(id), ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    s = d.WordOpenXML
    d.Close SaveChanges:=wdDoNotSaveChanges
    bo.CustomXMLParts.Add "<bo xmlns=""" & KHONG_GIAN & """>" & Replace(Replace(Replace(s, "&", "&amp;"), "<", "&lt;"), ">", "&gt;") & "</bo>"
End Sub

' Mọi chữ còn nằm trong mẫu, để người xuất đọc trước khi gửi đi
Public Function ChuTrongMau(ByVal id As String) As String
    Dim d As Document
    Set d = Documents.Open(FileName:=DuongMau(id), ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    ChuTrongMau = Replace(Replace(Replace(TatCaChu(d), Chr$(7), vbCr), vbFormFeed, vbCr), vbCr, vbCrLf)
    d.Close SaveChanges:=wdDoNotSaveChanges
End Function

' Các mẫu trong một file bộ, mỗi mục là chuỗi XML của một mẫu. File mẫu thường thì danh sách rỗng.
Public Function MauTrongBo(d As Document) As Collection
    Dim p As Object, kq As New Collection
    For Each p In d.CustomXMLParts.SelectByNamespace(KHONG_GIAN)
        kq.Add CStr(p.DocumentElement.Text)
    Next
    Set MauTrongBo = kq
End Function

Public Function MoMauTrongBo(ByVal xml As String) As Document
    Set MoMauTrongBo = MoXml(xml)
    If MoMauTrongBo Is Nothing Then
        DonTam
        Err.Raise 1000, , "Một mẫu trong bộ bị hỏng, Word không đọc được."
    End If
End Function

Public Function MoTepMau(ByVal duong As String) As Document
    If Not (LCase$(duong) Like "*.dotx" Or LCase$(duong) Like "*.docx") Then
        Err.Raise 1000, , "Chỉ nhận file .dotx hoặc .docx. Loại file khác có thể chứa macro."
    End If
    Set MoTepMau = MoKin(duong, True)
    If MoTepMau Is Nothing Then
        Err.Raise 1000, , "Word chưa cho mở file này, thường vì file tải từ mạng. Nếu tin người gửi, bạn mở file bằng Word, bấm Bật tính năng chỉnh sửa, lưu lại rồi nhập."
    End If
End Function

' Ghi văn bản đang mở từ file nhập vào thành mẫu trên máy
Public Sub NhanTep(d As Document, ByVal id As String, ByVal ten As String, ByVal ghim As String)
    If d.HasVBProject Then Err.Raise 1000, , "File có macro nên không nhập."
    If d.Type <> wdTypeTemplate Then d.AttachedTemplate = ""      ' file .dotx thì Word không cho đổi
    GhiMau d, id, ten, DocBien(d, "ND30_mau_nhom"), ghim
    DonTam
End Sub

' ---------- Tạo hàng loạt từ Excel ----------
' Trả về bảng chữ (hàng, cột) của trang tính đầu tiên, hàng 1 là tên ô. Lấy chữ đúng như Excel đang hiện.
Public Function DocExcel(ByVal duong As String) As Variant
    Dim xl As Object, wb As Object, vung As Object, h As Long, c As Long, kq() As String, loi As String
    On Error Resume Next
    Set xl = CreateObject("Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then Err.Raise 1000, , "Không mở được Excel. Tính năng này cần Excel cài trên máy."
    On Error GoTo Hong
    xl.DisplayAlerts = False
    xl.AutomationSecurity = 3
    Set wb = xl.Workbooks.Open(duong, 0, True)
    Set vung = wb.Worksheets(1).UsedRange
    If vung.Rows.Count > 1001 Or vung.Columns.Count > 100 Then Err.Raise 1000, , "Bảng quá lớn. Mỗi lần nhận tối đa 1000 hàng và 100 cột."
    vung.Columns.AutoFit                 ' cột hẹp thì số hiện thành ####
    ReDim kq(1 To vung.Rows.Count, 1 To vung.Columns.Count)
    For h = 1 To vung.Rows.Count
        For c = 1 To vung.Columns.Count
            kq(h, c) = Trim$(Replace(vung.Cells(h, c).Text, vbLf, Chr$(11)))
        Next
    Next
    wb.Close False
    xl.Quit
    DocExcel = kq
    Exit Function
Hong:
    loi = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    xl.Quit
    On Error GoTo 0
    Err.Raise 1000, , loi
End Function

' Cột của từng ô trong bảng, 0 là không có. Không phân biệt chữ hoa, chữ thường.
Public Function CotCuaO(bang As Variant, ByVal ten As String) As Long
    Dim c As Long
    For c = UBound(bang, 2) To 1 Step -1
        If LCase$(bang(1, c)) = LCase$(Trim$(ten)) Then CotCuaO = c
    Next
End Function

Public Function HangTrong(bang As Variant, ByVal h As Long) As Boolean
    Dim c As Long
    HangTrong = True
    For c = 1 To UBound(bang, 2)
        If bang(h, c) <> "" Then HangTrong = False
    Next
End Function

' dau: phần đầu của tên file, đã có thư mục. Trả về số văn bản đã tạo.
Public Function TaoHangLoat(ByVal id As String, bang As Variant, ByVal dau As String) As Long
    Dim ten As Collection, gt As Collection, x As Variant, h As Long, c As Long, d As Document, s As String, loi As String
    Set ten = TenCacO(id)
    On Error GoTo Hong
    For h = 2 To UBound(bang, 1)
        If Not HangTrong(bang, h) Then
            Set gt = New Collection
            s = ""
            For Each x In ten
                c = CotCuaO(bang, x)
                If c = 0 Then
                    gt.Add ""
                Else
                    gt.Add bang(h, c)
                    If s = "" Then s = bang(h, c)
                End If
            Next
            Set d = TaoTuMau(id, ten, gt, False)
            d.SaveAs2 FileName:=dau & Format$(TaoHangLoat + 1, "000") & " " & Trim$(Left$(TenTep(s), 40)) & ".docx", FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
            d.Close SaveChanges:=wdDoNotSaveChanges
            Set d = Nothing
            TaoHangLoat = TaoHangLoat + 1
            Application.StatusBar = "Đã tạo " & TaoHangLoat & " văn bản."
        End If
    Next
    Exit Function
Hong:
    loi = "Đã tạo được " & TaoHangLoat & " văn bản rồi dừng ở hàng " & h & " của bảng. " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    On Error GoTo 0
    Err.Raise 1000, , loi
End Function

' Bỏ các ký tự Windows không cho đặt trong tên file
Public Function TenTep(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If InStr(1, "\/:*?""<>|", Mid$(s, i, 1), vbBinaryCompare) > 0 Or AscW(Mid$(s, i, 1)) < 32 And AscW(Mid$(s, i, 1)) >= 0 Then Mid$(s, i, 1) = "-"
    Next
    Do While Right$(s, 1) = "." Or Right$(s, 1) = " "
        s = Left$(s, Len(s) - 1)
    Loop
    TenTep = s
End Function

' ---------- Đoạn hay dùng ----------
' Chỉ giữ chữ, khi chèn thì theo định dạng của chỗ đang gõ. Mỗi mục là Array(tên, chữ), xếp theo tên.
Public Function DsHayDung() As Collection
    Dim a As Variant, i As Long, j As Long, ten As String, kq As New Collection
    a = GetAllSettings(UNGDUNG, "doan")
    If Not IsEmpty(a) Then
        For i = LBound(a, 1) To UBound(a, 1)
            ten = V(a(i, 0))
            For j = 1 To kq.Count
                If KhongDau(ten) < KhongDau(kq(j)(0)) Then Exit For
            Next
            If j > kq.Count Then kq.Add Array(ten, V(a(i, 1))) Else kq.Add Array(ten, V(a(i, 1))), , j
        Next
    End If
    Set DsHayDung = kq
End Function

Public Sub GhiDoan(ByVal ten As String, ByVal s As String)
    SaveSetting UNGDUNG, "doan", MaHoa(ten), MaHoa(s)
End Sub

Public Sub XoaDoanLuu(ByVal ten As String)
    DeleteSetting UNGDUNG, "doan", MaHoa(ten)
End Sub
