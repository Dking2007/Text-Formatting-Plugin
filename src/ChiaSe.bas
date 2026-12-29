Option Explicit
' Bộ khung: một file .docx mang quy tắc của một Bộ chuẩn và các mẫu đi kèm sang máy khác.
' Dữ liệu nằm trong phần XML ẩn, trang giấy chỉ ghi cách dùng. Mẫu dùng chung kiểu phần ẩn với Xuất cả bộ của Mẫu của tôi.
' Không bao giờ ghi tên file gốc, người ký, nơi nhận. Khi nhập chỉ nhận khóa tool biết và số hợp lý.
Private Const KG_KHUNG As String = "urn:nd30:bo-khung"
Private Const DAU_FILE As String = "ND30-BO-KHUNG"
Private Const BAN_DINH_DANG As Long = 2            ' 2: có trang bìa. Bộ hành chính, Đảng vẫn ghi 1 để bản cũ đọc được

' ---------- Lọc ----------
Private Function LaSo(ByVal s As String, ByVal tu As Double, ByVal den As Double) As Boolean
    If s = "" Or Len(s) > 8 Then Exit Function
    If s Like "*[!0-9.-]*" Or Not s Like "*#*" Then Exit Function
    LaSo = (Val(s) >= tu And Val(s) <= den)
End Function

' Dùng cho cả lúc xuất lẫn lúc nhập. Người ký và nơi nhận không nằm trong danh sách nên luôn bị bỏ.
Public Function KhoaHopLe(ByVal he As String, ByVal k As String, ByVal gt As String) As Boolean
    Dim i As Long, loai As String, duoi As String
    i = InStr(1, k, ".", vbBinaryCompare)
    If i < 2 Or Len(k) > 60 Or Len(gt) > 200 Then Exit Function
    loai = Left$(k, i - 1)
    duoi = Mid$(k, i + 1)
    If gt <> ChuSach(gt) Then Exit Function
    If loai = "id" Then
        KhoaHopLe = (duoi = "file" And Len(gt) >= 2 And Len(gt) <= 20 And Not gt Like "*[!a-z0-9]*")
        Exit Function
    ElseIf he = "KHAC" And loai <> "le" Then
        KhoaHopLe = KhoaBia(loai, duoi, gt)
        Exit Function
    End If
    Select Case loai
        Case "le": KhoaHopLe = InStr(1, ",tren,duoi,trai,phai,", "," & duoi & ",", vbBinaryCompare) > 0 And LaSo(gt, 1, 80)
        Case "phan": KhoaHopLe = (QuyTacCua(he & " " & duoi) <> "" And gt = "1")
        Case "chu": KhoaHopLe = InStr(1, ",CoQuanBanHanh,CoQuanChuQuan,DiaDanh,", "," & duoi & ",", vbBinaryCompare) > 0 And gt = ChuSach(gt)
        Case Else
            If QuyTacCua(he & " " & loai) = "" Then Exit Function
            Select Case duoi
                Case "co": KhoaHopLe = LaSo(gt, 6, 72)
                Case "dam", "ng": KhoaHopLe = (gt = "0" Or gt = "1")
                Case "can": KhoaHopLe = LaSo(gt, 0, 9)
                Case "thut": KhoaHopLe = (loai = "NoiDung" And LaSo(gt, -60, 60))
                Case "dong": KhoaHopLe = (loai = "NoiDung" And LaSo(gt, -100, 100) And Val(gt) <> 0)
                Case "cach"
                    i = InStr(1, gt, "/", vbBinaryCompare)
                    If i > 1 Then KhoaHopLe = (loai = "NoiDung" And LaSo(Left$(gt, i - 1), 0, 100) And LaSo(Mid$(gt, i + 1), 0, 100))
            End Select
    End Select
End Function

' Bỏ ký tự điều khiển, để chữ từ file lạ không làm vỡ chỗ lưu
Private Function ChuSach(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If (AscW(Mid$(s, i, 1)) And &HFFFF&) >= 32 Then ChuSach = ChuSach & Mid$(s, i, 1)
    Next
End Function

' ---------- Xuất ----------
' Nội dung phần ẩn: mỗi dòng "tên|giá trị", "do|" mở số đo của một văn bản, "-|" là một số đo, "chinh|" là quy tắc người dùng tự đổi
Public Function ChuKhung(b As Variant) As String
    Dim x As Variant, y As Variant, i As Long, m() As String, k As String, gt As String, chung As Object
    Set chung = CreateObject("Scripting.Dictionary")
    For Each x In LuatCua(b(0), b(2))             ' chữ cố định chỉ gửi khi đang là quy tắc, tên người và tên đề tài thì không
        If x(5) And x(0) Like "neo#.*" Then
            If GuiDuoc(Mid$(x(0), 6), x(1)) Then chung(x(0)) = x(1)
        End If
    Next
    ChuKhung = DAU_FILE & "|" & IIf(b(2) = "KHAC", 2, 1) & vbLf & "ten|" & b(1) & vbLf & "he|" & b(2) & vbLf & "loai|" & b(3) & vbLf & "cq|" & b(4) & _
        vbLf & "ngay|" & Format$(Date, "yyyy-mm-dd")
    For Each x In DsTp(b(0))
        ChuKhung = ChuKhung & vbLf & "tp|" & Join(x, "|")
    Next
    For Each x In FileCuaBo(b(0))
        ChuKhung = ChuKhung & vbLf & "do|"
        For Each y In Split(x(1), vbLf)
            i = InStr(1, y, "=", vbBinaryCompare)
            If i > 1 Then
                k = Left$(y, i - 1)
                gt = Mid$(y, i + 1)
                If k Like "neo#.*" Then
                    If Not chung.Exists(k) Then
                        gt = "?"
                    ElseIf chung(k) <> gt Then
                        gt = "?"
                    End If
                End If
                If k <> "id.file" And KhoaHopLe(b(2), k, gt) Then ChuKhung = ChuKhung & vbLf & "-|" & k & "=" & gt
            End If
        Next
        ChuKhung = ChuKhung & vbLf & "-|id.file=" & MaFile(x(0), x(1))
    Next
    For Each y In Split(DocO(b(0), "chinh"), vbLf)
        i = InStr(1, y, "=", vbBinaryCompare)
        If i > 1 Then
            m = Split(Mid$(y, i + 1) & "|", "|")
            If ChinhHopLe(b(2), Left$(y, i - 1), m(1)) Then ChuKhung = ChuKhung & vbLf & "chinh|" & y
        End If
    Next
End Function

' Quy tắc chỉ bật tắt thì không kèm số
Private Function ChinhHopLe(ByVal he As String, ByVal k As String, ByVal gt As String) As Boolean
    If gt <> "" Then
        ChinhHopLe = KhoaHopLe(he, k, gt)
    Else
        ChinhHopLe = KhoaHopLe(he, k, "1") Or KhoaHopLe(he, k, "12") Or KhoaHopLe(he, k, "6/6")
    End If
End Function

Private Function ThoatXml(ByVal s As String) As String
    ThoatXml = Replace(Replace(Replace(s, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
End Function

' mau: mã các mẫu đi kèm
Public Sub XuatKhung(b As Variant, mau As Collection, ByVal duong As String)
    Dim bo As Document, x As Variant, loi As String
    Set bo = Documents.Add(Visible:=False)
    On Error GoTo Hong
    bo.CustomXMLParts.Add "<khung xmlns=""" & KG_KHUNG & """>" & ThoatXml(MaHoa(ChuKhung(b))) & "</khung>"
    For Each x In mau
        ThemMauVao bo, x
    Next
    bo.Content.Text = "Bộ khung ND30: " & b(1) & vbCr & "Để dùng: mở Word, vào tab Thể thức, bấm Mẫu của tôi, chọn Bộ chuẩn, bấm Nhập bộ khung rồi chọn file này. Đừng sửa và lưu lại file." & vbCr & _
        "Trong file có quy tắc trình bày" & IIf(mau.Count > 0, " và " & mau.Count & " mẫu.", ".")
    bo.RemoveDocumentInformation wdRDIDocumentProperties
    bo.SaveAs2 FileName:=duong, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    bo.Close SaveChanges:=wdDoNotSaveChanges
    Exit Sub
Hong:
    loi = Err.Description
    bo.Close SaveChanges:=wdDoNotSaveChanges
    Err.Raise 1000, , loi
End Sub

' ---------- Nhập ----------
' Trả về Dictionary: ten, he, loai, cq, ngay, chinh, do (Collection số đo từng văn bản), bo (số dòng lạ đã bỏ)
Public Function DocKhung(d As Document) As Object
    Dim p As Object, s As String
    If d.HasVBProject Then Err.Raise 1000, , "File có macro nên không nhập."
    For Each p In d.CustomXMLParts.SelectByNamespace(KG_KHUNG)
        s = CStr(p.DocumentElement.Text)
    Next
    If s = "" Then Err.Raise 1000, , "File này không phải bộ khung."
    Set DocKhung = TachKhung(s)
End Function

Public Function TachKhung(ByVal maHoaChu As String) As Object
    Dim kq As Object, x As Variant, i As Long, ten As String, gt As String, s As String, mot As String, dangDo As Boolean, cacDo As New Collection, cacTp As New Collection, bo As Long, chinh As String, m() As String
    On Error Resume Next             ' chữ bị sửa tay thì V báo lỗi kiểu
    s = V(maHoaChu)
    On Error GoTo 0
    If Left$(s, Len(DAU_FILE) + 1) <> DAU_FILE & "|" Or Len(s) > 2000000 Then Err.Raise 1000, , "Bộ khung bị hỏng, không đọc được."
    If Val(Mid$(s, Len(DAU_FILE) + 2)) > BAN_DINH_DANG Then Err.Raise 1000, , "Bộ khung này tạo từ bản ND30 mới hơn. Cập nhật add-in rồi nhập lại."
    Set kq = CreateObject("Scripting.Dictionary")
    For Each x In Array("ten", "he", "loai", "cq", "ngay")
        kq(x) = ""
    Next
    For Each x In Split(s, vbLf)
        i = InStr(1, x, "|", vbBinaryCompare)
        If i > 0 Then
            ten = Left$(x, i - 1)
            gt = Mid$(x, i + 1)
            Select Case ten
                Case DAU_FILE
                Case "ten", "he", "loai", "cq", "ngay": kq(ten) = Left$(ChuSach(gt), 100)
                Case "tp"
                    m = Split(ChuSach(gt) & "|||", "|")
                    If kq("he") = "KHAC" And MaDung(m(0)) And m(1) <> "" And Len(gt) <= 500 And Not CoMuc(cacTp, m(0)) And cacTp.Count < 60 Then
                        cacTp.Add Array(m(0), Left$(m(1), 60), Left$(m(2), 200), Left$(m(3), 200)), m(0)
                    Else
                        bo = bo + 1
                    End If
                Case "do"
                    If dangDo Then cacDo.Add mot
                    dangDo = True
                    mot = ""
                Case "-"
                    i = InStr(1, gt, "=", vbBinaryCompare)
                    If i > 1 And dangDo And KhoaHopLe(kq("he"), Left$(gt, IIf(i > 1, i - 1, 0)), Mid$(gt, i + 1)) Then
                        mot = mot & IIf(mot = "", "", vbLf) & gt
                    Else
                        bo = bo + 1
                    End If
                Case "chinh"
                    i = InStr(1, gt, "=", vbBinaryCompare)
                    m = Split(Mid$(gt, i + 1) & "||", "|")
                    If i > 1 And (m(0) = "0" Or m(0) = "1") And ChinhHopLe(kq("he"), Left$(gt, IIf(i > 1, i - 1, 0)), m(1)) Then
                        chinh = chinh & IIf(chinh = "", "", vbLf) & Left$(gt, i) & m(0) & "|" & m(1)
                    Else
                        bo = bo + 1
                    End If
                Case Else: bo = bo + 1
            End Select
        ElseIf x <> "" Then
            bo = bo + 1
        End If
    Next
    If dangDo Then cacDo.Add mot
    If (kq("he") <> "ND30" And kq("he") <> "DANG" And Not (kq("he") = "KHAC" And cacTp.Count > 0)) Or kq("loai") = "" Or kq("ten") = "" Or cacDo.Count = 0 Or cacDo.Count > 500 Then Err.Raise 1000, , "Bộ khung thiếu thông tin nên không nhập được."
    kq("chinh") = chinh
    kq("bo") = bo
    kq.Add "do", cacDo
    kq.Add "tp", cacTp
    Set TachKhung = kq
End Function

' Ghi vào kho. tat: để ở trạng thái tạm tắt. Quy tắc khác Nghị định thì về chờ bật, kể cả khi người gửi đã bật.
Public Function GhiKhung(kq As Object, ByVal ten As String, ByVal tat As Boolean) As String
    Dim id As String, x As Variant, i As Long
    id = MaBoMoi()
    GhiBo id, ten, kq("he"), kq("loai"), kq("cq"), IIf(tat, "1", "")
    For Each x In kq("do")
        i = i + 1
        GhiO id, "f_Văn bản " & Format$(i, "000") & " của bộ khung", x
    Next
    If kq("tp").Count > 0 Then GhiTp id, kq("tp")
    If kq("chinh") <> "" Then GhiO id, "chinh", kq("chinh")
    For Each x In LuatCua(id, kq("he"))
        If x(5) And Not x(4) Then ChinhLuat id, x(0), False, IIf(DoiDuocSo(x(0)), x(1), "")
    Next
    GhiO id, "goc", kq("ngay") & vbLf & i & vbLf & DocO(id, "chinh")
    GhiKhung = id
End Function

' Gộp số đo của người khác vào bộ đang có, như thể mọi file được học trên một máy. File đã có thì bỏ qua.
' Quy tắc người dùng máy này tự bật, tắt, đổi số thì giữ, của người gửi thì không lấy. Trả về số file vừa thêm.
Public Function GopKhung(kq As Object, ByVal id As String) As Long
    Dim x As Variant, co As Object, ma As String
    Set co = CreateObject("Scripting.Dictionary")
    For Each x In FileCuaBo(id)
        co(MaFile(x(0), x(1))) = 1
    Next
    For Each x In kq("do")
        ma = MaFile("", x)
        If Not co.Exists(ma) Then
            co(ma) = 1
            GhiO id, "f_Gộp " & ma, x
            GopKhung = GopKhung + 1
        End If
    Next
    If kq("tp").Count > 0 Then GhiTp id, GopTp(DsTp(id), kq("tp"), False)
End Function

' "" là bộ tự học. Bộ nhập từ file thì cho biết còn nguyên hay đã sửa.
Public Function NguonGoc(ByVal id As String) As String
    Dim m() As String
    If DocO(id, "goc") = "" Then Exit Function
    m = Split(DocO(id, "goc"), vbLf, 3)
    NguonGoc = "Nhập từ bộ khung ngày " & m(0) & IIf(Val(m(1)) = FileCuaBo(id).Count And m(2) = DocO(id, "chinh"), ", còn nguyên.", ", đã sửa khác bản gốc.")
End Function
