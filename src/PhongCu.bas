Option Explicit
' Chuyển chữ gõ bằng TCVN3, VNI, VPS, VISCII hoặc dấu rời sang Unicode dựng sẵn, phông Times New Roman.
' Nhận bằng tên phông, và bằng chính nội dung khi file đã bị đổi phông nên chữ vỡ.
' Bảng mã sinh từ src/phong_cu.py.
Private Const DA_KHAC As Long = 9999999      ' Word trả số này khi vùng có nhiều kiểu lẫn nhau
Private lan As Boolean          ' đoạn vừa có chữ Unicode đúng vừa có phông cũ
Private kieuDoan As String      ' bảng mã đoán từ nội dung, dùng cho mảnh chữ mà tên phông không nói gì

Public Function KieuPhong(ByVal phong As String) As String
    If phong Like ".Vn*" Then KieuPhong = "tcvn"
    If phong Like "VNI-*" Then KieuPhong = "vni"
    If phong Like "VPS *" Then KieuPhong = "vps"
    If phong Like "VI *" Or phong Like "VISCII*" Then KieuPhong = "viscii"
End Function

' Đổi một đoạn chữ. hoa: phông .VnTimeH chứa chữ thường nhưng hiện thành chữ hoa.
Public Function DoiMa(ByVal s As String, ByVal kieu As String, ByVal hoa As Boolean) As String
    Dim i As Long, j As Long, c As String, kq As String, tu As String, ra As String, doi As String
    If kieu = "tcvn" Then
        tu = TcvnTu(): ra = TcvnRa()
        s = Replace(s, Chr$(31), ChrW(173))      ' chữ ư của TCVN3 trùng mã gạch nối mềm, Word lưu thành ký tự 31
    ElseIf kieu = "vps" Then
        tu = VpsTu(): ra = VpsRa()
    ElseIf kieu = "viscii" Then
        tu = VisciiTu(): ra = VisciiRa()
    ElseIf kieu = "tohop" Then
        DoiMa = GhepDau(s)
        Exit Function
    Else
        tu = VniTu(): ra = VniRa(): doi = VniDoi()
    End If
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        j = 0
        If kieu = "vni" And i < Len(s) Then j = InStr(1, doi, "|" & LCase$(Mid$(s, i, 2)), vbBinaryCompare)
        If j > 0 Then
            If c = LCase$(c) Then kq = kq & Mid$(doi, j + 3, 1) Else kq = kq & UCase$(Mid$(doi, j + 3, 1))
            i = i + 2
        Else
            j = InStr(1, tu, c, vbBinaryCompare)
            If j > 0 Then kq = kq & Mid$(ra, j, 1) Else kq = kq & c
            i = i + 1
        End If
    Loop
    If hoa Then
        kq = UCase$(kq)
    ElseIf kieu = "tcvn" Then
        kq = HoaTheoChu(kq)
    End If
    DoiMa = kq
End Function

' TCVN3 không có mã cho chữ hoa có dấu, đọc ra thành "CộNG HòA": chữ quanh viết hoa thì viết hoa theo
Private Function HoaTheoChu(ByVal s As String) As String
    Dim t As Variant, i As Long, n As Long, ca As Boolean, m As Long, tieng As Long
    For i = 1 To Len(s)
        m = AscW(Mid$(s, i, 1)) And &HFFFF&
        If m >= 65 And m <= 90 Then n = n + 1
    Next
    For Each t In Split(s, " ")
        If Len(t) > 1 Then tieng = tieng + 1
    Next
    ca = (n > 3 Or (n > 0 And tieng > 1)) And Not s Like "*[a-z0-9]*"
    For Each t In Split(s, " ")
        n = 0
        For i = 1 To Len(t)
            m = AscW(Mid$(t, i, 1)) And &HFFFF&
            If m >= 65 And m <= 90 Then n = n + 1
        Next
        HoaTheoChu = HoaTheoChu & " " & IIf(ca Or (n > 1 And Not t Like "*[a-z]*"), UCase$(t), t)
    Next
    HoaTheoChu = Mid$(HoaTheoChu, 2)
End Function

Private Function LaDauRoi(ByVal c As String) As Boolean
    Dim m As Long
    If c = "" Then Exit Function
    m = AscW(c) And &HFFFF&
    LaDauRoi = (m >= &H300 And m <= &H303) Or m = &H306 Or m = &H309 Or m = &H31B Or m = &H323
End Function

' Chữ gốc kèm dấu rời (hay gặp khi chép từ Zalo, máy Mac, PDF) thành một ký tự
Private Function GhepDau(ByVal s As String) As String
    Dim i As Long, j As Long, c As String, kq As String, bang As String
    bang = ToHop()
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        j = 0
        If kq <> "" And LaDauRoi(c) Then j = InStr(1, bang, "|" & c & Right$(kq, 1), vbBinaryCompare)
        If j > 0 Then
            kq = Left$(kq, Len(kq) - 1) & Mid$(bang, j + 3, 1)
        Else
            kq = kq & c
        End If
    Next
    GhepDau = kq
End Function

' Có chữ Việt dựng sẵn mà bảng mã cũ không thể sinh ra. Đổi mã đoạn như vậy sẽ làm hỏng chữ.
Private Function DaUnicode(ByVal s As String) As Boolean
    Dim i As Long, m As Long
    For i = 1 To Len(s)
        m = AscW(Mid$(s, i, 1)) And &HFFFF&
        If m > &H101 Then
            If (m >= &H1EA0 And m <= &H1EF9) Or m = &H102 Or m = &H103 Or m = &H110 Or m = &H111 Or m = &H128 Or m = &H129 _
                Or m = &H168 Or m = &H169 Or m = &H1A0 Or m = &H1A1 Or m = &H1AF Or m = &H1B0 Then
                DaUnicode = True
                Exit Function
            End If
        End If
    Next
End Function

' Bảng mã của một đoạn chữ vỡ, "" nếu chữ đang đúng: thử từng bảng, lấy bảng đọc ra nhiều tiếng Việt nhất.
' chinh: bảng mã chính của cả văn bản, để kết luận được cả dòng chỉ có một tiếng có dấu.
Public Function DoanMa(ByVal s As String, Optional ByVal chinh As String = "") As String
    Dim x As Variant, i As Long, dung As Long, tong As Long, d As Long, t As Long, hon As Double, coDau As Boolean, ra As String
    For i = 1 To Len(s)
        If LaDauRoi(Mid$(s, i, 1)) Then
            If GhepDau(s) <> s Then DoanMa = "tohop"
            Exit Function
        End If
        If (AscW(Mid$(s, i, 1)) And &HFFFF&) > 127 Then coDau = True
    Next
    If Not coDau Then Exit Function
    If DaUnicode(s) Then Exit Function
    If chinh <> "" Then       ' dòng "Số:", tên loại văn bản ngắn quá, chữ vỡ vẫn ra tiếng đọc được
        ra = DoiMa(s, chinh, False)
        If ra <> s And (Left$(ra, 2) = "Số" Or InStr(1, TenCacLoai(), "," & KhongDau(ChuTrong(ra)) & ",", vbBinaryCompare) > 0) Then
            DoanMa = chinh
            Exit Function
        End If
    End If
    DemTieng s, dung, tong
    If tong = 0 Or dung = tong Then Exit Function
    If chinh <> "" Then       ' cả văn bản gõ mã này thì một tiếng vỡ giữa câu cũng tính, miễn là đọc lại đúng hết
        DemTieng ra, d, t
        If d = t Then
            DoanMa = chinh
            Exit Function
        End If
    End If
    If dung > 0.7 * tong Then Exit Function
    hon = 0.79
    For Each x In Array(chinh, "tcvn", "vni", "vps", "viscii")
        t = 0
        If x <> "" Then DemTieng DoiMa(s, x, False), d, t
        If t > 1 Or (t = 1 And x = chinh) Then
            If d / t > hon Then
                hon = d / t
                DoanMa = x
                If x = chinh Then Exit Function      ' chữ ngắn đọc theo bảng nào cũng ra tiếng, nên theo cả văn bản
            End If
        End If
    Next
End Function

Private Function MaChinh(doc As Document) As String
    Dim p As Paragraph, k As String, gom As String
    For Each p In doc.Paragraphs
        k = DoanMa(p.Range.Text)
        If k <> "" And k <> "tohop" Then
            If p.Range.Font.AllCaps <> True Then gom = gom & p.Range.Text
        End If
        If Len(gom) > 600 Then Exit For
    Next
    MaChinh = DoanMa(gom)
End Function

Public Function ChuyenPhong(doc As Document, n As Long) As String
    Dim r As Range, x As Range, p As Paragraph, loi As String, mong As String, dai As Long, chinh As String, coCu As Boolean, caHoa As Boolean
    If doc.Revisions.Count > 0 Or doc.TrackRevisions Then
        ChuyenPhong = "Văn bản đang theo dõi thay đổi. Vào tab Xem lại, chấp nhận hết thay đổi và tắt theo dõi rồi bấm lại."
        Exit Function
    End If
    MoDau doc, "Chuyển phông cũ"
    dai = Len(TatCaChu(doc))
    On Error GoTo Hong
    chinh = MaChinh(doc)
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            For Each p In x.Paragraphs
                mong = ""
                kieuDoan = ""
                coCu = CoPhongCu(p.Range)
                If Not coCu Then
                    caHoa = False
                    If chinh <> "" Then caHoa = (p.Range.Font.AllCaps = True)
                    If caHoa Then p.Range.Font.AllCaps = False      ' phải bỏ kiểu in hoa mới đọc được mã gốc
                    kieuDoan = DoanMa(p.Range.Text, chinh)
                    If caHoa Then p.Range.Font.AllCaps = True
                End If
                lan = DaUnicode(p.Range.Text)
                If kieuDoan <> "" Or coCu Then
                    dai = dai - Len(p.Range.Text)
                    ChuyenVung p.Range, mong
                    If p.Range.Text <> mong Then Err.Raise 1000, , "chữ sau khi chuyển không như dự tính: " & Left$(p.Range.Text, 60) & " | " & Left$(mong, 60)
                    dai = dai + Len(mong)
                    n = n + 1
                End If
            Next
            Set x = x.NextStoryRange
        Loop
    Next
    ChuyenPhong = KetThucThay(doc, "", dai)
    Exit Function
Hong:
    loi = Err.Description
    ChuyenPhong = KetThucThay(doc, loi, -1)
End Function

Private Function CoPhongCu(r As Range) As Boolean
    Dim a As Range, b As Range
    If r.Font.Name <> "" Then
        CoPhongCu = KieuPhong(r.Font.Name) <> ""
    ElseIf r.End - r.Start > 1 Then
        TachDoi r, a, b
        CoPhongCu = CoPhongCu(a)
        If Not CoPhongCu Then CoPhongCu = CoPhongCu(b)
    End If
End Function

Private Sub TachDoi(r As Range, a As Range, b As Range)
    Dim giua As Long
    giua = (r.Start + r.End) \ 2
    Set a = r.Duplicate
    Set b = r.Duplicate
    a.SetRange r.Start, giua
    b.SetRange giua, r.End
    ' VNI viết một chữ bằng hai ký tự (a rồi dấu), không được cắt giữa cặp
    If giua + 1 < r.End Then
        If InStr(1, "ùøûõïâáàåãäêéèúüë", LCase$(Left$(b.Text & " ", 1)), vbBinaryCompare) > 0 Then
            a.SetRange r.Start, giua + 1
            b.SetRange giua + 1, r.End
        End If
    End If
    Do While b.End - b.Start > 1 And LaDauRoi(Left$(b.Text, 1))
        a.SetRange r.Start, a.End + 1
        b.SetRange a.End, r.End
    Loop
End Sub

' Chia đôi tới khi mỗi mảnh chỉ còn một kiểu chữ, để giữ đậm, nghiêng, cỡ. Làm nửa sau trước vì chữ VNI đổi độ dài.
Private Sub ChuyenVung(r As Range, mong As String)
    Dim a As Range, b As Range, sau As String, truoc As String, kieu As String, moi As String, s As String, hoa As Boolean
    If r.End - r.Start > 1 And Not MotKieu(r) Then
        TachDoi r, a, b
        ChuyenVung b, sau
        ChuyenVung a, truoc
        mong = truoc & sau
        Exit Sub
    End If
    hoa = (r.Font.AllCaps = True)      ' Word trả chữ đã đổi sang hoa, tra bảng mã sẽ sai
    kieu = KieuPhong(r.Font.Name)
    If kieu = "" Then kieu = kieuDoan
    If hoa And kieu <> "" Then r.Font.AllCaps = False
    s = r.Text
    mong = s
    If kieu = "" Then Exit Sub
    moi = s
    If lan And kieu <> "tohop" And s <> "" Then
        If DocDuoc(s) Then kieu = "giu"
    End If
    If kieu <> "giu" And (kieu = "tohop" Or Not DaUnicode(s)) And (Not CoKyTuDacBiet(s) Or s = Chr$(31)) Then moi = DoiMa(s, kieu, hoa Or (kieu = "tcvn" And r.Font.Name Like "*H"))
    If moi <> s Then
        r.Text = moi
        daDoi = True
        mong = moi
    End If
    If kieu <> "tohop" Then r.Font.Name = "Times New Roman"
    daDoi = True
End Sub

' Mọi chữ về Times New Roman, trừ phông ký hiệu và công thức. Đặt tiếng Việt để Word thôi gạch đỏ cả trang.
' NameOther là phông của chữ có dấu: hay bị lệch khi file được sửa ở nhiều máy, nhìn thì chữ có dấu khác hẳn chữ không dấu.
Public Function VeMotPhong(doc As Document) As String
    Dim r As Range, x As Range, p As Paragraph, loi As String, sai As Boolean
    MoDau doc, "Đưa về một phông chữ"
    On Error GoTo Hong
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            ' Phần rỗng và dấu hết bảng thì Word không nhận phông mới, nên chỉ nhìn đoạn có chữ
            ' Ghi chú bên lề không phải nội dung văn bản, đổi phông ở đó Word còn tự thêm bớt chữ
            sai = False
            For Each p In x.Paragraphs
                If x.StoryType = wdCommentsStory Then Exit For
                If Not KhongCoChu(p) Then
                    If Not DungPhong(p.Range) Then sai = CoLan(p.Range)
                    If Not sai Then sai = p.Range.LanguageID <> wdVietnamese Or p.Range.NoProofing <> True
                    If sai Then Exit For
                End If
            Next
            If sai Then
                For Each p In x.Paragraphs
                    If CoRieng(p.Range) Then
                        DatPhong p.Range
                    Else
                        p.Range.Font.Name = "Times New Roman"      ' đặt cả đoạn: hỏi phông của vùng rộng thì Word bỏ qua dấu cách khác phông
                        p.Range.Font.NameOther = "Times New Roman"
                    End If
                Next
                x.LanguageID = wdVietnamese
                x.NoProofing = True
                daDoi = True
            End If
            Set x = x.NextStoryRange
        Loop
    Next
    VeMotPhong = KetThuc(doc, "", False)
    Exit Function
Hong:
    loi = Err.Description
    VeMotPhong = KetThuc(doc, loi, False)
End Function

' Lẫn phông mà không phải do phông ký hiệu
Private Function CoLan(r As Range) As Boolean
    Dim a As Range, b As Range
    If DungPhong(r) Then Exit Function
    If r.Font.Name = "" And r.End - r.Start > 1 Then
        TachDoi r, a, b
        CoLan = CoLan(a)
        If Not CoLan Then CoLan = CoLan(b)
    Else
        CoLan = Not PhongRieng(r.Font.Name)
    End If
End Function

Private Function CoRieng(r As Range) As Boolean
    Dim a As Range, b As Range
    If r.Font.Name = "" And r.End - r.Start > 1 Then
        TachDoi r, a, b
        CoRieng = CoRieng(a)
        If Not CoRieng Then CoRieng = CoRieng(b)
    Else
        CoRieng = PhongRieng(r.Font.Name)
    End If
End Function

Private Function DungPhong(r As Range) As Boolean
    DungPhong = r.Font.Name = "Times New Roman" And r.Font.NameOther = "Times New Roman"
End Function

Private Sub DatPhong(r As Range)
    Dim a As Range, b As Range
    If DungPhong(r) Then Exit Sub
    If r.Font.Name = "" And r.End - r.Start > 1 Then
        TachDoi r, a, b
        DatPhong a
        DatPhong b
    ElseIf Not PhongRieng(r.Font.Name) Then
        r.Font.Name = "Times New Roman"
        r.Font.NameOther = "Times New Roman"
        daDoi = True
    End If
End Sub

Private Function DocDuoc(ByVal s As String) As Boolean
    Dim dung As Long, tong As Long
    DemTieng s, dung, tong
    DocDuoc = (dung = tong)
End Function

Private Function MotKieu(r As Range) As Boolean
    With r.Font
        MotKieu = .Name <> "" And .Size <> DA_KHAC And .Bold <> DA_KHAC And .Italic <> DA_KHAC And .Underline <> DA_KHAC _
            And .Color <> DA_KHAC And .Superscript <> DA_KHAC And .Subscript <> DA_KHAC
    End With
    ' Trường, ảnh, dấu hết đoạn, hết ô: tách riêng để không ghi đè
    If MotKieu Then MotKieu = (Len(r.Text) = r.End - r.Start) And Not CoKyTuDacBiet(r.Text)
End Function

Private Function CoKyTuDacBiet(ByVal s As String) As Boolean
    Dim i As Long, m As Long
    For i = 1 To Len(s)
        m = AscW(Mid$(s, i, 1)) And &HFFFF&
        If m < 32 And m <> 9 And m <> 11 And m <> 31 Then
            CoKyTuDacBiet = True
            Exit Function
        End If
    Next
End Function
