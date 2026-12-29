Option Explicit
' Trang bìa: giấy tờ ngoài Nghị định 30, hệ KHAC. Không có quy định chung nên chỉ theo quy tắc của bộ người dùng đã học.
' Mỗi dòng của bìa là một thành phần do người dùng đặt tên, style "KHAC TenDeTai". Danh sách thành phần nằm ở ô "tp" của bộ,
' mỗi dòng: mã|tên|cách viết|ví dụ, đứng theo thứ tự trên trang.
' Dòng trống trên bìa chỉ đếm và báo, không bao giờ tự xóa hay thêm.
Private Const NHIEU As Long = 9999999
Private Const BIEN As String = "ND30_bia"        ' biến ẩn trong văn bản: mã bộ người dùng đã chọn
Public Const LOAI_BIA As String = "trang bia"
Private Const DO_RIENG As String = ",phong,co,dam,ng,can,trai,truoc,trong,rong,cao,cot,nhieu,"
Private tenTp As Object                          ' mã thành phần -> Array(tên, cách viết, ví dụ), gom từ mọi bộ
Public traBia As String                          ' lúc tự kiểm: bộ sẽ chọn khi có hai bộ cùng khớp

' ---------- Thành phần ----------
' "Tên đề tài" -> "TenDeTai"
Public Function MaTp(ByVal ten As String) As String
    Dim i As Long, c As String, hoa As Boolean
    ten = KhongDau(Trim$(ten))
    hoa = True
    For i = 1 To Len(ten)
        c = Mid$(ten, i, 1)
        If c Like "[a-z0-9]" Then
            MaTp = MaTp & IIf(hoa, UCase$(c), c)
            hoa = False
        Else
            hoa = True
        End If
    Next
    If MaTp Like "#*" Then MaTp = "P" & MaTp
    MaTp = Left$(MaTp, 40)
End Function

Public Function MaDung(ByVal ma As String) As Boolean
    MaDung = Len(ma) <= 40 And ma Like "[A-Z]*" And Not ma Like "*[!A-Za-z0-9]*"
End Function

' Mỗi mục là Array(mã, tên, cách viết, ví dụ), khóa là mã
Public Function DsTp(ByVal id As String) As Collection
    Dim x As Variant, m() As String, kq As New Collection
    For Each x In Split(DocO(id, "tp"), vbLf)
        m = Split(x & "|||", "|")
        If m(0) <> "" And Not CoMuc(kq, m(0)) Then kq.Add Array(m(0), m(1), m(2), m(3)), m(0)
    Next
    Set DsTp = kq
End Function

Public Sub GhiTp(ByVal id As String, ds As Collection)
    Dim x As Variant, s As String
    For Each x In ds
        s = s & IIf(s = "", "", vbLf) & x(0) & "|" & BoGach(x(1)) & "|" & BoGach(x(2)) & "|" & BoGach(x(3))
    Next
    GhiO id, "tp", s
    Set tenTp = Nothing
End Sub

Private Function BoGach(ByVal s As String) As String
    BoGach = Left$(Trim$(Replace(Replace(Replace(s, "|", "/"), vbCr, " "), vbLf, " ")), 200)
End Function

' Thành phần mới của moi xếp ngay sau thành phần đứng trước nó. Hai bên cùng có lời hướng dẫn thì giữ bên cu, trừ khi layMoi.
Public Function GopTp(cu As Collection, moi As Collection, ByVal layMoi As Boolean) As Collection
    Dim x As Variant, y As Variant, truoc As String, kq As New Collection
    For Each x In cu
        y = x
        If CoMuc(moi, x(0)) Then
            If layMoi Or x(2) & x(3) = "" Then y = moi(x(0))
        End If
        kq.Add y, x(0)
    Next
    For Each x In moi
        If CoMuc(kq, x(0)) Then
            ' đã có
        ElseIf truoc <> "" Then
            kq.Add x, x(0), , truoc
        ElseIf kq.Count > 0 Then
            kq.Add x, x(0), 1
        Else
            kq.Add x, x(0)
        End If
        truoc = x(0)
    Next
    Set GopTp = kq
End Function

Public Sub QuenBia()
    Set tenTp = Nothing
End Sub

' stt: 0 tên hiện, 1 cách viết, 2 ví dụ
Private Function LoiTp(ByVal ma As String, ByVal stt As Long) As String
    Dim b As Variant, x As Variant
    If tenTp Is Nothing Then
        Set tenTp = CreateObject("Scripting.Dictionary")
        For Each b In DsBo()
            If b(2) = "KHAC" Then
                For Each x In DsTp(b(0))
                    If Not tenTp.Exists(x(0)) Then tenTp.Add x(0), Array(x(1), x(2), x(3))
                Next
            End If
        Next
    End If
    If tenTp.Exists(ma) Then
        LoiTp = tenTp(ma)(stt)
    ElseIf stt = 0 Then
        LoiTp = ma
    End If
End Function

' Dòng quy tắc của hệ KHAC, cùng dạng với QuyTacCua: không có khoảng quy định nên để rộng hết cỡ
Public Function QuyTacBia(ByVal ma As String) As String
    If ma <> "" Then QuyTacBia = "6|72|-1|-1|-1|14|" & LoiTp(ma, 0) & "|than"
End Function

Public Function CachVietBia(ByVal ma As String) As String
    CachVietBia = LoiTp(ma, 1) & "|" & LoiTp(ma, 2)
End Function

' ---------- Đọc các dòng ----------
Private Function LaAnh(p As Paragraph) As Boolean
    If KhongCoChu(p) Then LaAnh = p.Range.InlineShapes.Count > 0
End Function

' Các dòng của bìa: đoạn có chữ hoặc có ảnh, tới chỗ ngắt trang đầu tiên hoặc hết trang 1
' shortcut: chỉ xem 150 đoạn đầu, khi có bìa dài hơn thế thì tăng số này
Public Function DongBia(doc As Document) As Collection
    Dim kq As New Collection, p As Paragraph, i As Long, ngat As Boolean, mot As Boolean
    i = doc.Content.End
    If doc.Paragraphs.Count > 150 Then i = doc.Paragraphs(150).Range.End
    ngat = (InStr(1, doc.Range(0, i).Text, Chr$(12), vbBinaryCompare) > 0)
    i = 0
    mot = Not ngat And doc.Paragraphs.Count <= 80
    If mot Then mot = doc.Content.Information(wdNumberOfPagesInDocument) <= 2     ' file chỉ có bìa, cỡ chữ sai nên tràn sang trang 2
    For Each p In doc.Paragraphs
        i = i + 1
        If i > 150 Then Exit For
        If i > 1 And p.PageBreakBefore Then Exit For
        If Not mot And i > 1 Then
            If doc.Range(p.Range.Start, p.Range.Start).Information(wdActiveEndPageNumber) > IIf(ngat, 2, 1) Then Exit For
        End If
        If Not KhongCoChu(p) Or LaAnh(p) Then kq.Add p
        If InStr(1, p.Range.Text, Chr$(12), vbBinaryCompare) > 0 Then Exit For
    Next
    Set DongBia = kq
End Function

' Bìa làm bằng hộp chữ thì các dòng không nằm trong thân văn bản
Public Function BiaHopChu(doc As Document) As Boolean
    Dim h As Shape
    For Each h In doc.Shapes
        If h.Type = msoTextBox Then
            If h.TextFrame.HasText Then
                If h.Anchor.Information(wdActiveEndPageNumber) = 1 Then BiaHopChu = True
            End If
        End If
    Next
End Function

Private Function CotCua(p As Paragraph) As Long
    If p.Range.Information(wdWithInTable) Then CotCua = p.Range.Information(wdStartOfRangeColumnNumber)
End Function

' Phần chữ dùng để nhận ra dòng: tới dấu hai chấm nếu có, số thành #. "GVHD: Trần Văn A" -> "GVHD:"
Public Function ChuNhan(p As Paragraph) As String
    Dim s As String, i As Long
    If LaAnh(p) Then
        ChuNhan = "[ảnh]"
        Exit Function
    End If
    s = Replace(Replace(Replace(ChuTrong(p.Range.Text), vbTab, " "), Chr$(11), " "), "=", " ")
    i = InStr(1, s, ":", vbBinaryCompare)
    If i > 2 Then s = Left$(s, i)
    For i = 0 To 9
        s = Replace(s, CStr(i), "#")
    Next
    Do While InStr(1, s, "##", vbBinaryCompare) > 0
        s = Replace(s, "##", "#")
    Loop
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace(s, "  ", " ")
    Loop
    ChuNhan = Left$(s, 120)
End Function

Private Function KhoaNhan(ByVal s As String) As String
    KhoaNhan = KhongDau(s)
    If Right$(KhoaNhan, 1) = ":" Then KhoaNhan = Trim$(Left$(KhoaNhan, Len(KhoaNhan) - 1))
End Function

' Số dòng trống ngay trên đoạn này
Private Function DongTrong(p As Paragraph) As Long
    Dim q As Paragraph
    Set q = p.Previous
    Do While Not q Is Nothing
        If Not KhongCoChu(q) Or q.Range.InlineShapes.Count > 0 Then Exit Do
        If q.Range.Information(wdWithInTable) Then          ' ô bên cạnh không phải khoảng cách ở trên
            If Not p.Range.Information(wdWithInTable) Then Exit Do
            If q.Range.Cells(1).Range.Start <> p.Range.Cells(1).Range.Start Then Exit Do
        End If
        DongTrong = DongTrong + 1
        Set q = q.Previous
    Loop
End Function

' ---------- Đo ----------
Private Sub Dem(d As Object, ByVal khoa As String, ByVal n As Long)
    d(khoa) = d(khoa) + n
End Sub

' ma(i): mã thành phần của dòng thứ i, "" là không tính. Trả về các dòng "khóa=giá trị" như DoVanBan.
Public Function DoBia(doc As Document, ds As Collection, ma() As String) As String
    Dim d As Object, gap As Object, p As Paragraph, i As Long, n As Long, k As String, f As Font, r As Range, x As Variant, y As Variant, s As String, lon As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set gap = CreateObject("Scripting.Dictionary")
    With doc.Sections(1).PageSetup
        d("le.tren=" & SoMay(Mm(.TopMargin))) = 1
        d("le.duoi=" & SoMay(Mm(.BottomMargin))) = 1
        d("le.trai=" & SoMay(Mm(.LeftMargin))) = 1
        d("le.phai=" & SoMay(Mm(.RightMargin))) = 1
    End With
    d("vien.kieu=" & VienCua(doc, True)) = 1
    d("vien.day=" & VienCua(doc, False)) = 1
    For Each p In ds
        i = i + 1
        k = ma(i)
        If k <> "" Then
            Set r = p.Range
            r.MoveEnd wdCharacter, -1
            Set f = r.Font
            n = r.End - r.Start
            gap(k) = gap(k) + 1
            If gap(k) = 1 Then
                d("phan." & k & "=1") = 1
                d(k & ".trong=" & DongTrong(p)) = 1
                d(k & ".truoc=" & SoMay(p.SpaceBefore)) = 1
            End If
            If gap(k) = 2 Then d(k & ".nhieu=1") = 1
            If gap(k) <= 9 Then d("neo" & gap(k) & "." & k & "=" & ChuNhan(p)) = 1
            Dem d, k & ".can=" & p.Alignment, n
            Dem d, k & ".cot=" & CotCua(p), n
            If p.Alignment <> wdAlignParagraphCenter Then Dem d, k & ".trai=" & SoMay(Mm(p.LeftIndent + p.FirstLineIndent)), n
            If LaAnh(p) Then
                d(k & ".rong=" & SoMay(Mm(p.Range.InlineShapes(1).Width))) = 1
                d(k & ".cao=" & SoMay(Mm(p.Range.InlineShapes(1).Height))) = 1
            Else
                If f.Name <> "" Then Dem d, k & ".phong=" & f.Name, n
                If f.Size <> NHIEU Then Dem d, k & ".co=" & SoMay(f.Size), n
                If f.Bold <> NHIEU Then Dem d, k & ".dam=" & IIf(f.Bold <> 0, 1, 0), n
                If f.Italic <> NHIEU Then Dem d, k & ".ng=" & IIf(f.Italic <> 0, 1, 0), n
            End If
        End If
    Next
    ' mỗi khóa lấy giá trị có nhiều chữ nhất
    Set lon = CreateObject("Scripting.Dictionary")
    For Each x In d.Keys
        s = Left$(x, InStr(1, x, "=", vbBinaryCompare) - 1)
        If Not lon.Exists(s) Then
            lon(s) = x
        ElseIf d(x) > d(lon(s)) Then
            lon(s) = x
        End If
    Next
    For Each y In lon.Items
        DoBia = DoBia & IIf(DoBia = "", "", vbLf) & y
    Next
End Function

Private Function VienCua(doc As Document, ByVal kieu As Boolean) As String
    With doc.Sections(1).Borders(wdBorderTop)
        If .LineStyle = wdLineStyleNone Then VienCua = "0" Else VienCua = CStr(IIf(kieu, .LineStyle, .LineWidth))
    End With
End Function

' Dùng cho cả lúc xuất lẫn lúc nhập bộ khung
Public Function KhoaBia(ByVal loai As String, ByVal duoi As String, ByVal gt As String) As Boolean
    If loai = "vien" Then
        KhoaBia = (duoi = "kieu" Or duoi = "day") And gt Like "#*" And Not gt Like "*[!0-9]*" And Len(gt) <= 3
    ElseIf loai = "phan" Then
        KhoaBia = MaDung(duoi) And gt = "1"
    ElseIf loai Like "neo#" Then
        KhoaBia = MaDung(duoi) And gt <> "" And Len(gt) <= 120
    ElseIf MaDung(loai) And InStr(1, DO_RIENG, "," & duoi & ",", vbBinaryCompare) > 0 Then
        Select Case duoi
            Case "phong": KhoaBia = gt <> "" And Len(gt) <= 40
            Case "co": KhoaBia = gt Like "#*" And Not gt Like "*[!0-9.-]*" And Val(gt) >= 6 And Val(gt) <= 72 And Len(gt) <= 9
            Case "dam", "ng", "nhieu": KhoaBia = (gt = "0" Or gt = "1")
            Case Else: KhoaBia = gt Like "*#*" And Not gt Like "*[!0-9.-]*" And Val(gt) >= -60 And Val(gt) <= 300 And Len(gt) <= 7
        End Select
    End If
End Function

' Câu này gửi cho người khác được không. Phần ghi tên người thì chỉ gửi nhãn đứng đầu dòng như "GVHD:", không bao giờ gửi tên.
Public Function GuiDuoc(ByVal ma As String, ByVal cau As String) As Boolean
    Dim x As Variant, k As String
    GuiDuoc = True
    If Not (ma Like "Nguoi*" Or ma Like "*Ten" Or ma Like "*SinhVien*" Or ma Like "*GiangVien*" Or ma Like "*HocVien*" Or ma Like "*TacGia*" Or ma Like "*GVHD*" Or ma Like "*SVTH*") Then Exit Function
    GuiDuoc = False
    If Right$(cau, 1) <> ":" Then Exit Function
    k = KhongDau(cau)
    For Each x In Array("nguoi", "giang vien", "giao vien", "can bo", "sinh vien", "hoc vien", "nhom", "tac gia", "gvhd", "svth", "ho ten", "ho va ten", "mssv")
        If k Like x & "*" Then GuiDuoc = True
    Next
End Function

' Các file chuẩn đều đúng nên cỡ chữ khác nhau là một khoảng: tên đề tài dài được giảm cỡ
Public Function KhoangCo(d As Object, ByVal k As String) As String
    Dim x As Variant, a As Double, b As Double, y As Double
    For Each x In d.Keys
        If Left$(x, Len(k) + 1) = k & "=" Then
            y = Val(Mid$(x, Len(k) + 2))
            If a = 0 Or y < a Then a = y
            If y > b Then b = y
        End If
    Next
    KhoangCo = IIf(a = b, SoMay(a), SoMay(a) & "-" & SoMay(b))
End Function

' ---------- Nhận ra ----------
' Mã thành phần của từng dòng, "" là chưa chắc. Theo thứ tự: đã có style, chữ giống file chuẩn,
' nằm giữa hai dòng đã nhận ra mà chỉ có một thành phần cùng cách căn, cùng cột.
Public Function KhopBia(ds As Collection, ByVal id As String) As String()
    Dim kq() As String, neo As Object, tt As Object, thuTu As Object, x As Variant, y As Variant, i As Long, j As Long, k As String, p As Paragraph, m() As String
    Dim a As Long, b As Long, truoc() As Long, sau() As Long, n As Long, ma As String, can As String, cot As String, cuoi As Long
    ReDim kq(0 To ds.Count)
    KhopBia = kq
    If ds.Count = 0 Then Exit Function
    Set neo = CreateObject("Scripting.Dictionary")
    Set tt = CreateObject("Scripting.Dictionary")
    Set thuTu = CreateObject("Scripting.Dictionary")
    For Each x In DsTp(id)
        thuTu(x(0)) = thuTu.Count + 1
    Next
    For Each x In FileCuaBo(id)
        For Each y In Split(x(1), vbLf)
            i = InStr(1, y, "=", vbBinaryCompare)
            If i > 1 Then
                m = Split(Left$(y, i - 1), ".")
                If m(0) Like "neo#" And Mid$(y, i + 1) <> "?" Then
                    k = KhoaNhan(Mid$(y, i + 1))
                    If Not neo.Exists(k) Then
                        neo(k) = m(1)
                    ElseIf neo(k) <> m(1) Then
                        neo(k) = ""                     ' một câu dùng cho hai thành phần thì không nhận theo chữ được
                    End If
                ElseIf m(1) = "can" Or m(1) = "cot" Or m(1) = "nhieu" Then
                    tt(Left$(y, i - 1)) = tt(Left$(y, i - 1)) & "," & Mid$(y, i + 1) & ","
                End If
            End If
        Next
    Next
    i = 0
    For Each p In ds
        i = i + 1
        k = CStr(p.Style)
        If Left$(k, 5) = "KHAC " And thuTu.Exists(Mid$(k, 6)) Then
            kq(i) = Mid$(k, 6)
        Else
            k = KhoaNhan(ChuNhan(p))
            If neo.Exists(k) Then kq(i) = neo(k)
            If kq(i) <> "" And Not thuTu.Exists(kq(i)) Then kq(i) = ""
            If kq(i) <> "" And CotCua(p) = 0 Then
                If thuTu(kq(i)) < cuoi Then kq(i) = ""  ' giống chữ mà đứng sai thứ tự thì chưa chắc
            End If
        End If
        If kq(i) <> "" Then cuoi = thuTu(kq(i))
    Next
    ReDim truoc(0 To ds.Count + 1)
    ReDim sau(0 To ds.Count + 1)
    For i = 1 To ds.Count
        truoc(i) = truoc(i - 1)
        If kq(i) <> "" Then truoc(i) = thuTu(kq(i))
    Next
    For i = ds.Count To 1 Step -1
        sau(i) = sau(i + 1)
        If kq(i) <> "" Then sau(i) = thuTu(kq(i))
    Next
    i = 0
    For Each p In ds
        i = i + 1
        If kq(i) = "" And truoc(i) > 0 And sau(i) > 0 And Not LaAnh(p) Then
            a = truoc(i): b = sau(i)
            can = "," & p.Alignment & ","
            cot = "," & CotCua(p) & ","
            n = 0
            For Each x In thuTu.Keys
                j = thuTu(x)
                If (j > a And j < b) Or ((j = a Or j = b) And tt.Exists(x & ".nhieu")) Then
                    If InStr(1, tt(x & ".can"), can, vbBinaryCompare) > 0 And InStr(1, tt(x & ".cot"), cot, vbBinaryCompare) > 0 Then
                        n = n + 1
                        ma = x
                    End If
                End If
            Next
            If n = 1 Then kq(i) = ma
        End If
    Next
    KhopBia = kq
End Function

' Thành phần file chuẩn nào cũng có. Mới học một file thì coi như phải có đủ.
Private Function DuBatBuoc(ByVal id As String, kq() As String) As Boolean
    Dim x As Variant, co As Object, i As Long, n As Long
    Set co = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(kq)
        co(kq(i)) = 1
    Next
    DuBatBuoc = True
    For Each x In LuatCua(id, "KHAC")
        If x(0) Like "phan.*" And x(5) Then
            n = n + 1
            If Not co.Exists(Mid$(x(0), 6)) Then DuBatBuoc = False
        End If
    Next
    If n > 0 Then Exit Function
    For Each x In DsTp(id)
        n = n + 1
        If Not co.Exists(x(0)) Then DuBatBuoc = False
    Next
    If n = 0 Then DuBatBuoc = False
End Function

' Mã các bộ khớp đủ thành phần bắt buộc
Public Function BoKhop(ds As Collection) As Collection
    Dim b As Variant, kq() As String
    Set BoKhop = New Collection
    If ds.Count = 0 Then Exit Function
    For Each b In DsBo()
        If b(2) = "KHAC" And b(5) <> "1" Then
            kq = KhopBia(ds, b(0))
            If DuBatBuoc(b(0), kq) Then BoKhop.Add CStr(b(0))
        End If
    Next
End Function

Public Function CoBoBia() As Boolean
    Dim b As Variant
    For Each b In DsBo()
        If b(2) = "KHAC" And b(5) <> "1" Then CoBoBia = True
    Next
End Function

Private Function TenBoCua(ByVal id As String) As String
    Dim b As Variant
    For Each b In DsBo()
        If b(0) = id And b(5) <> "1" Then TenBoCua = b(1)
    Next
End Function

' Bộ của bìa này, không hỏi: bộ đã chọn lần trước, không có thì bộ đầu tiên khớp đủ
Public Function BoCuaBia(doc As Document) As String
    Dim b As Variable, ds As Collection
    For Each b In doc.Variables
        If b.Name = BIEN Then BoCuaBia = b.Value
    Next
    If BoCuaBia <> "" Then
        If TenBoCua(BoCuaBia) <> "" Then Exit Function
        BoCuaBia = ""
    End If
    If Not CoBoBia() Then Exit Function
    Set ds = BoKhop(DongBia(doc))
    If ds.Count > 0 Then BoCuaBia = ds(1)
End Function

' Trang đầu có phải bìa tool đã học không. Văn bản hành chính, văn bản Đảng đã gắn loại thì không xét.
Public Function LaBia(doc As Document) As Boolean
    Dim he As String, ds As Collection
    he = HeCua(doc)
    If he = "KHAC" Then
        LaBia = True
    ElseIf he = "" Then
        If CoBoBia() Then
            Set ds = BoKhop(DongBia(doc))
            LaBia = ds.Count > 0
        End If
    End If
End Function

Private Function HoiBo(ds As Collection) As String
    Dim tra As String
    HoiBo = ds(1)
    If ds.Count = 1 Then Exit Function
    If traBia <> "" Then
        HoiBo = traBia
        Exit Function
    End If
    ' shortcut: chỉ đưa hai bộ khớp đầu tiên ra hỏi, khi có người dùng từ ba bộ bìa giống nhau thì làm danh sách
    tra = Hoi("Trang bìa này khớp hai bộ. Theo bộ nào?" & vbCrLf & "1. " & TenBoCua(ds(1)) & vbCrLf & "2. " & TenBoCua(ds(2)), "Bộ 1", "Bộ 2", "Thôi")
    HoiBo = IIf(tra = "n1", ds(1), IIf(tra = "n2", ds(2), ""))
End Function

' Gắn style cho các dòng đã chắc. Chỉ gắn loại, không đổi cách trình bày. n: số dòng vừa gắn.
Public Function NhanDienBia(doc As Document, n As Long) As String
    Dim ds As Collection, id As String, khop As Collection, kq() As String
    Set ds = DongBia(doc)
    id = ""
    If HeCua(doc) = "KHAC" Then id = BoCuaBia(doc)
    If id = "" Then
        Set khop = BoKhop(ds)
        If khop.Count > 0 Then id = HoiBo(khop)
    End If
    If id = "" Then
        NhanDienBia = "Chưa chọn được bộ khung cho trang bìa này."
        Exit Function
    End If
    kq = KhopBia(ds, id)
    NhanDienBia = GanBia(doc, ds, kq, id, n)
End Function

Public Function GanBia(doc As Document, ds As Collection, ma() As String, ByVal id As String, n As Long) As String
    Dim p As Paragraph, i As Long, loi As String
    MoDau doc, "Nhận diện trang bìa"
    n = 0
    On Error GoTo Hong
    For Each p In ds
        i = i + 1
        If ma(i) <> "" And CStr(p.Style) <> "KHAC " & ma(i) Then
            GanStyle doc, p, "KHAC " & ma(i)
            n = n + 1
        End If
    Next
    GanBia = KetThuc(doc, "", False)
    If GanBia = "" Then NhoBo doc, id
    Exit Function
Hong:
    loi = Err.Description
    GanBia = KetThuc(doc, loi, False)
End Function

Private Sub NhoBo(doc As Document, ByVal id As String)
    Dim b As Variable
    For Each b In doc.Variables
        If b.Name = BIEN Then
            If b.Value <> id Then b.Value = id
            Exit Sub
        End If
    Next
    doc.Variables.Add BIEN, id
End Sub

' ---------- Kiểm ----------
Private Sub BaoBia(kq As Collection, ByVal ma As String, ByVal ten As String, ByVal dang As String, ByVal dung As String, r As Range)
    ThemLoi kq, "xem", ma, ten, Left$(dang, 60), dung, 0, "than", r
End Sub

' Một dòng đã gắn loại. Dùng chung cho nút Chỉ kiểm tra và Gợi ý khi soạn.
Public Sub KiemDongBia(kq As Collection, p As Paragraph)
    Dim ma As String, ten As String, r As Range, f As Font, m() As String, x As String, dau As Boolean, q As Paragraph
    ma = Mid$(CStr(p.Style), 6)
    ten = LoiTp(ma, 0)
    Set r = p.Range
    r.MoveEnd wdCharacter, -1
    If r.End <= r.Start Then Exit Sub
    x = LuatGt(ma & ".can")
    If x <> "" Then
        If p.Alignment <> Val(x) Then ThemLoi kq, "sai", "can", ten & ": căn lề", TenCan(p.Alignment), TenCan(Val(x)), Val(x), "than", p.Range
    End If
    x = LuatGt(ma & ".trai")
    If x <> "" And p.Alignment <> wdAlignParagraphCenter Then
        If Abs(Mm(p.LeftIndent + p.FirstLineIndent) - Val(x)) > 0.5 Then ThemLoi kq, "sai", "trai_doan", ten & ": thụt lề", SoGon(Mm(p.LeftIndent + p.FirstLineIndent)) & " mm", SoGon(Val(x)) & " mm", Val(x), "than", p.Range
    End If
    Set q = p.Previous
    Do While Not q Is Nothing
        If Not KhongCoChu(q) Or q.Range.InlineShapes.Count > 0 Then Exit Do
        Set q = q.Previous
    Loop
    dau = q Is Nothing
    If Not dau Then dau = CStr(q.Style) <> CStr(p.Style)
    If dau Then KiemCach kq, p, ma, ten
    If LaAnh(p) Then
        x = LuatGt(ma & ".rong")
        If x <> "" Then
            If Abs(Mm(p.Range.InlineShapes(1).Width) - Val(x)) > 1 Then BaoBia kq, "bia_anh", ten & ": chiều rộng", SoGon(Mm(p.Range.InlineShapes(1).Width)) & " mm", SoGon(Val(x)) & " mm, bấm vào ảnh rồi kéo góc", p.Range
        End If
        Exit Sub
    End If
    ' dòng vừa đậm vừa thường, hay lẫn cỡ chữ, là do người soạn cố ý nên không ép
    Set f = r.Font
    x = LuatGt(ma & ".phong")
    If x <> "" And f.Name <> "" Then
        If f.Name <> x Then ThemLoi kq, "sai", "phong_bia", ten & ": phông chữ", f.Name, x, 0, "than", r
    End If
    If LuatGt(ma & ".co") <> "" And f.Size <> NHIEU Then
        m = Split(QuyTac("KHAC " & ma), "|")
        If f.Size < Val(m(0)) Or f.Size > Val(m(1)) Then
            ThemLoi kq, "sai", "co", ten & ": cỡ chữ", SoGon(f.Size), SoGon(Val(m(0))) & IIf(m(0) = m(1), "", " đến " & SoGon(Val(m(1)))), IIf(f.Size < Val(m(0)), Val(m(0)), Val(m(1))), "than", r
        End If
    End If
    x = LuatGt(ma & ".dam")
    If x <> "" And f.Bold <> NHIEU Then
        If (f.Bold <> 0) <> (x = "1") Then ThemLoi kq, "sai", "dam", ten & ": chữ đậm", IIf(x = "1", "Không đậm", "Đậm"), IIf(x = "1", "Đậm", "Không đậm"), Val(x), "than", r
    End If
    x = LuatGt(ma & ".ng")
    If x <> "" And f.Italic <> NHIEU Then
        If (f.Italic <> 0) <> (x = "1") Then ThemLoi kq, "sai", "nghieng", ten & ": chữ nghiêng", IIf(x = "1", "Đứng", "Nghiêng"), IIf(x = "1", "Nghiêng", "Đứng"), Val(x), "than", r
    End If
End Sub

' Bộ dùng dòng trống thì chỉ nhắc số dòng. Bộ dùng khoảng cách đoạn thì mới sửa, và chỉ khi số dòng trống đã đúng.
Private Sub KiemCach(kq As Collection, p As Paragraph, ByVal ma As String, ByVal ten As String)
    Dim x As String, n As Long
    x = LuatGt(ma & ".trong")
    If x = "" Then Exit Sub
    n = DongTrong(p)
    If n <> Val(x) Then
        BaoBia kq, "bia_trong", ten & ": dòng trống ở trên", n & " dòng", x & " dòng", p.Range
        Exit Sub
    End If
    x = LuatGt(ma & ".truoc")
    If x = "" Then Exit Sub
    If Abs(p.SpaceBefore - Val(x)) > 0.5 Then ThemLoi kq, "sai", "truoc_bia", ten & ": khoảng cách trên", SoGon(p.SpaceBefore) & " pt", SoGon(Val(x)) & " pt", Val(x), "than", p.Range
End Sub

' ChonBo đã nạp quy tắc của bộ
Public Sub KiemBia(doc As Document, kq As Collection)
    Dim ds As Collection, p As Paragraph, x As Variant, s As String, co As String, thuTu As Object, i As Long, cuoi As Long, dong1 As Range, sec As Section, rieng As Boolean, le As Double
    Set ds = DongBia(doc)
    If ds.Count = 0 Then Exit Sub
    Set dong1 = ds(1).Range
    If BoDangDung() = "" Then
        BaoBia kq, "bia_bo", "Chưa có bộ khung cho trang bìa này", "", "Vào Bộ chuẩn, bấm Nhập bộ khung hoặc Thêm trang bìa", dong1
        Exit Sub
    End If
    Set thuTu = CreateObject("Scripting.Dictionary")
    For Each x In DsTp(BoCuaBia(doc))
        thuTu(x(0)) = thuTu.Count + 1
    Next
    co = ","
    For Each p In ds
        s = CStr(p.Style)
        If Left$(s, 5) = "KHAC " Then
            s = Mid$(s, 6)
            KiemDongBia kq, p
            co = co & s & ","
            If thuTu.Exists(s) And CotCua(p) = 0 Then
                i = thuTu(s)
                If i < cuoi Then BaoBia kq, "bia_thu_tu", LoiTp(s, 0) & ": đứng sai thứ tự", Left$(ChuTrong(p.Range.Text), 40), "Xem lại thứ tự các dòng so với bìa chuẩn", p.Range
                If i > cuoi Then cuoi = i
            End If
        Else
            BaoBia kq, "bia_la", "Chưa rõ dòng này là phần nào", ChuTrong(p.Range.Text), "Bấm Gắn loại, chọn Các phần của trang bìa rồi đặt tên cho dòng", p.Range
        End If
    Next
    For Each x In PhanBatBuoc()
        If InStr(1, co, "," & x & ",", vbBinaryCompare) = 0 Then BaoBia kq, "bia_thieu", "Thiếu: " & LoiTp(x, 0), "Không thấy trên bìa", "Bìa chuẩn nào của bộ cũng có phần này", dong1
    Next
    ' Bìa chung section với bài thì đổi lề là hỏng cả bài, nên chỉ nhắc
    Set sec = doc.Sections(1)
    Set p = ds(ds.Count)
    If p.Range.End <= sec.Range.End Then rieng = (ChuTrong(Replace(doc.Range(p.Range.End - 1, sec.Range.End).Text, Chr$(1), "x")) = "")
    For Each x In Array("tren|Lề trên", "duoi|Lề dưới", "trai|Lề trái", "phai|Lề phải")
        s = Left$(x, 4)
        If LuatGt("le." & s) <> "" Then
            Select Case s
                Case "tren": le = Mm(sec.PageSetup.TopMargin)
                Case "duoi": le = Mm(sec.PageSetup.BottomMargin)
                Case "trai": le = Mm(sec.PageSetup.LeftMargin)
                Case Else: le = Mm(sec.PageSetup.RightMargin)
            End Select
            If Abs(le - Val(LuatGt("le." & s))) > 0.3 Then
                If rieng Then
                    ThemLoi kq, "sai", "le_" & s, Mid$(x, 6), SoGon(le) & " mm", SoGon(Val(LuatGt("le." & s))) & " mm", Val(LuatGt("le." & s)), "than", dong1
                Else
                    BaoBia kq, "bia_le", Mid$(x, 6) & " của bìa", SoGon(le) & " mm", SoGon(Val(LuatGt("le." & s))) & " mm. Chèn ngắt section sau bìa thì tool mới sửa được mà không ảnh hưởng bài", dong1
                End If
            End If
        End If
    Next
    s = LuatGt("vien.kieu")
    If s <> "" Then
        If s <> VienCua(doc, True) Then
            BaoBia kq, "bia_vien", "Khung viền trang", IIf(VienCua(doc, True) = "0", "Không có", "Có"), IIf(s = "0", "Bìa chuẩn không có khung viền", "Cùng kiểu với bìa chuẩn, chọn ở Thiết kế, Viền trang"), dong1
        ElseIf LuatGt("vien.day") <> "" And LuatGt("vien.day") <> VienCua(doc, False) Then
            BaoBia kq, "bia_vien", "Độ dày khung viền", SoGon(Val(VienCua(doc, False)) / 8) & " pt", SoGon(Val(LuatGt("vien.day")) / 8) & " pt", dong1
        End If
    End If
    If p.Range.Information(wdActiveEndPageNumber) > 1 And ds(1).Range.Information(wdActiveEndPageNumber) = 1 Then
        If doc.Range(p.Range.Start, p.Range.Start).Information(wdActiveEndPageNumber) > 1 Then BaoBia kq, "bia_tran", "Bìa tràn sang trang 2", ChuTrong(p.Range.Text), "Bớt dòng trống hoặc giảm cỡ tên đề tài trong khoảng cho phép", p.Range
    End If
End Sub

' ---------- Học ----------
' Ghi số đo của một bìa đã đặt tên từng dòng. id rỗng thì lập bộ mới tên tenBo. Trả về mã bộ.
Public Function HocBia(doc As Document, ds As Collection, ma() As String, tp As Collection, ByVal tenTep As String, ByVal id As String, ByVal tenBo As String) As String
    If id = "" Then
        id = MaBoMoi()
        GhiBo id, Left$(tenBo, 80), "KHAC", LOAI_BIA, Left$(tenBo, 80), ""
    End If
    GhiSoDo id, tenTep, DoBia(doc, ds, ma)
    GhiTp id, GopTp(DsTp(id), tp, True)
    HocBia = id
End Function

' Nhãn đoán sẵn cho từng dòng khi chưa có bộ nào, người dùng xem lại trước khi học
Public Function DoanTenBia(ds As Collection) As String()
    Dim kq() As String, p As Paragraph, i As Long, k As String, s As String, dang As String, cot As Long, cotCu As Long, deTai As Boolean, nguoi As Boolean
    ReDim kq(0 To ds.Count)
    For Each p In ds
        i = i + 1
        s = ChuTrong(p.Range.Text)
        k = KhongDau(s)
        cot = CotCua(p)
        If cot <> cotCu Then dang = ""
        cotCu = cot
        If LaAnh(p) Then
            kq(i) = "Logo"
        ElseIf k Like "*thang * nam *#" Or k Like "*[,-] *20##" Or k Like "*nam 20##" Then
            kq(i) = "Nơi và năm"
        ElseIf k Like "*huong dan*" Or k Like "gvhd*" Then
            nguoi = True
            kq(i) = IIf(k Like "*:?*", "Người hướng dẫn", "Nhãn hướng dẫn")
            dang = "Người hướng dẫn"
        ElseIf k Like "*thuc hien*" Or k Like "svth*" Or k Like "sinh vien*" Or k Like "hoc vien*:*" Or k Like "nhom *" Then
            nguoi = True
            kq(i) = IIf(k Like "*:?*", "Người thực hiện", "Nhãn thực hiện")
            dang = "Người thực hiện"
        ElseIf k Like "lop*" Or k Like "nganh*" Or k Like "chuyen nganh*" Or k Like "khoa hoc:*" Or k Like "mssv*" Or k Like "ma so*" Then
            kq(i) = "Lớp, ngành, mã số"
        ElseIf nguoi Then
            kq(i) = dang
        ElseIf (k Like "bo *" And Not k Like "bo mon *") Or k Like "uy ban *" Or k Like "ubnd *" Or k Like "tong *" Then
            If Not deTai Then kq(i) = "Cơ quan chủ quản"
        ElseIf Not deTai And (k Like "truong *" Or k Like "dai hoc *" Or k Like "khoa *" Or k Like "vien *" Or k Like "hoc vien *" Or k Like "phong *" Or k Like "bo mon *") Then
            kq(i) = "Đơn vị"
        ElseIf k Like "*bao cao*" Or k Like "*do an*" Or k Like "*khoa luan*" Or k Like "*luan van*" Or k Like "*luan an*" Or k Like "*tieu luan*" Or k Like "bai tap*" Or k Like "chuyen de*" Then
            If Not deTai Then kq(i) = "Loại tài liệu"
            deTai = True
        ElseIf deTai Then
            kq(i) = IIf(k = "de tai" Or k = "de tai:", "Nhãn đề tài", "Tên đề tài")
        End If
    Next
    DoanTenBia = kq
End Function
