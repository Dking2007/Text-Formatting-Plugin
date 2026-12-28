Option Explicit
' Chuyển chữ gõ bằng phông TCVN3 (.VnTime) và VNI (VNI-Times) sang Unicode, phông Times New Roman.
' Bảng mã sinh từ src/phong_cu.py.
Private Const DA_KHAC As Long = 9999999      ' Word trả số này khi vùng có nhiều kiểu lẫn nhau

Public Function KieuPhong(ByVal phong As String) As String
    If phong Like ".Vn*" Then KieuPhong = "tcvn"
    If phong Like "VNI-*" Then KieuPhong = "vni"
End Function

' Đổi một đoạn chữ. hoa: phông .VnTimeH chứa chữ thường nhưng hiện thành chữ hoa.
Public Function DoiMa(ByVal s As String, ByVal kieu As String, ByVal hoa As Boolean) As String
    Dim i As Long, j As Long, c As String, kq As String, tu As String, ra As String, doi As String
    If kieu = "tcvn" Then
        tu = TcvnTu(): ra = TcvnRa()
        s = Replace(s, Chr$(31), ChrW(173))      ' chữ ư của TCVN3 trùng mã gạch nối mềm, Word lưu thành ký tự 31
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
    If hoa Then kq = UCase$(kq)
    DoiMa = kq
End Function

' Đã là Unicode mà chỉ mang tên phông cũ thì đổi mã sẽ làm hỏng chữ
Private Function DaUnicode(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If (AscW(Mid$(s, i, 1)) And &HFFFF&) >= &H102 And (AscW(Mid$(s, i, 1)) And &HFFFF&) < &H1F00 Then
            DaUnicode = True
            Exit Function
        End If
    Next
End Function

Public Function ChuyenPhong(doc As Document, n As Long) As String
    Dim r As Range, x As Range, p As Paragraph, loi As String, mong As String, dai As Long
    If doc.Revisions.Count > 0 Or doc.TrackRevisions Then
        ChuyenPhong = "Văn bản đang theo dõi thay đổi. Vào tab Xem lại, chấp nhận hết thay đổi và tắt theo dõi rồi bấm lại."
        Exit Function
    End If
    MoDau doc, "Chuyển phông cũ"
    dai = Len(TatCaChu(doc))
    On Error GoTo Hong
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            For Each p In x.Paragraphs
                mong = ""
                If CoPhongCu(p.Range) Then
                    dai = dai - Len(p.Range.Text)
                    ChuyenVung p.Range, mong
                    If p.Range.Text <> mong Then Err.Raise 1000, , "chữ sau khi chuyển không như dự tính"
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
End Sub

' Chia đôi tới khi mỗi mảnh chỉ còn một kiểu chữ, để giữ đậm, nghiêng, cỡ. Làm nửa sau trước vì chữ VNI đổi độ dài.
Private Sub ChuyenVung(r As Range, mong As String)
    Dim a As Range, b As Range, sau As String, truoc As String, kieu As String, moi As String, s As String
    If r.End - r.Start > 1 And Not MotKieu(r) Then
        TachDoi r, a, b
        ChuyenVung b, sau
        ChuyenVung a, truoc
        mong = truoc & sau
        Exit Sub
    End If
    s = r.Text
    mong = s
    kieu = KieuPhong(r.Font.Name)
    If kieu = "" Then Exit Sub
    moi = s
    If Not DaUnicode(s) And (Not CoKyTuDacBiet(s) Or s = Chr$(31)) Then moi = DoiMa(s, kieu, kieu = "tcvn" And r.Font.Name Like "*H")
    If moi <> s Then
        r.Text = moi
        daDoi = True
        mong = moi
    End If
    r.Font.Name = "Times New Roman"
    daDoi = True
End Sub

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
