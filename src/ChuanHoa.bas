Option Explicit

Private chuTruoc As String
Private ur As UndoRecord
Private tatVe1 As Long         ' số việc đang tắt vẽ màn hình, lồng nhau được
Public daDoi As Boolean      ' đã sửa ít nhất một chỗ, nếu chưa thì không được Undo nhầm việc của người dùng

Public Sub TatVe()
    tatVe1 = tatVe1 + 1
    Application.ScreenUpdating = False
End Sub

' het: có lỗi giữa chừng thì bật lại ngay, không đếm nữa
Public Sub BatVe(Optional ByVal het As Boolean = False)
    If tatVe1 > 0 Then tatVe1 = tatVe1 - 1
    If het Then tatVe1 = 0
    If tatVe1 = 0 Then Application.ScreenUpdating = True
End Sub

' Mọi lệnh sửa văn bản đều nằm giữa MoDau và KetThuc: gộp thành một bước Ctrl+Z,
' so chữ trước và sau, lệch thì tự hoàn tác.
Public Sub MoDau(doc As Document, ByVal ten As String)
    chuTruoc = TatCaChu(doc)
    daDoi = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord ten
    TatVe
End Sub

' loi: lỗi Word báo giữa chừng. gopTrang: lệnh có dọn khoảng trắng nên chỉ so thứ tự các từ.
Public Function KetThuc(doc As Document, ByVal loi As String, ByVal gopTrang As Boolean) As String
    Dim sau As String, cho As String
    ur.EndCustomRecord
    BatVe
    sau = TatCaChu(doc)
    If loi = "" Then
        If gopTrang Then
            If GopTrang1(sau) = GopTrang1(chuTruoc) Then Exit Function
        ElseIf sau = chuTruoc Then
            Exit Function
        End If
    End If
    cho = ChoLech(IIf(gopTrang, GopTrang1(chuTruoc), chuTruoc), IIf(gopTrang, GopTrang1(sau), sau))
    If daDoi Or sau <> chuTruoc Then doc.Undo 1
    If TatCaChu(doc) <> chuTruoc Then
        KetThuc = "Chữ trong văn bản bị thay đổi. Bấm Ctrl+Z để trả lại như cũ, và đừng lưu file."
    ElseIf loi = "" Then
        KetThuc = "Chữ trong văn bản bị thay đổi nên đã tự hoàn tác. " & cho
    Else
        KetThuc = "Không làm được nên đã trả lại như cũ. Word báo: " & loi
    End If
End Function

' Chỗ đầu tiên hai bản chữ khác nhau, để người dùng và người sửa tool biết tìm ở đâu
Private Function ChoLech(ByVal a As String, ByVal b As String) As String
    Dim duoi As Long, tren As Long, giua As Long
    tren = IIf(Len(a) < Len(b), Len(a), Len(b))
    Do While duoi < tren
        giua = (duoi + tren + 1) \ 2
        If Left$(a, giua) = Left$(b, giua) Then duoi = giua Else tren = giua - 1
    Loop
    ChoLech = "Lệch gần: “" & GopTrang1(Mid$(a, IIf(duoi > 20, duoi - 20, 1), 40)) & "”"
End Function

' Lệnh có đổi chữ thì so với con số tính trước: tổng số chữ, và tổng mã chữ nếu có
Public Function KetThucThay(doc As Document, ByVal loi As String, ByVal daiMong As Long, Optional ByVal maMong As Double = -1) As String
    Dim sau As String
    ur.EndCustomRecord
    BatVe
    sau = TatCaChu(doc)
    If loi = "" And Len(sau) = daiMong Then
        If maMong < 0 Then Exit Function
        If TongMa(sau) = maMong Then Exit Function
    End If
    If loi = "" Then loi = "Chữ sau khi sửa không khớp: " & Len(sau) & " ký tự, tính trước " & daiMong & "."
    If daDoi Then doc.Undo 1
    If TatCaChu(doc) = chuTruoc Then
        KetThucThay = "Không sửa được nên đã trả lại như cũ. " & loi
    Else
        KetThucThay = "Chữ bị đổi ngoài ý muốn. Bấm Ctrl+Z để trả lại như cũ, và đừng lưu file. " & loi
    End If
End Function

Public Function TongMa(ByVal s As String) As Double
    Dim i As Long
    For i = 1 To Len(s)
        TongMa = TongMa + AscW(Mid$(s, i, 1))
    Next
End Function

Private Function GopTrang1(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(s, vbCr, " "), vbTab, " "), ChrW(160), " "), Chr$(11), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Replace(Replace(s, "( ", "("), " )", ")")
    GopTrang1 = Trim$(Replace(Replace(s, " " & vbFormFeed, vbFormFeed), vbFormFeed & " ", vbFormFeed))
End Function

' Sửa các lỗi "sai" trong ds. Trả về "" nếu tốt, nếu không trả về lý do.
' motDoan: gợi ý khi soạn chỉ được đụng vào đoạn đang nhắc, nên không căn lại bố cục cả văn bản
Public Function SuaLoi(doc As Document, ds As Collection, Optional ByVal motDoan As Boolean = False) As String
    Dim l As clsLoi, loi As String, ke As Boolean, bo As Boolean, he As String, rong As Boolean, t As Table
    bo = ds.Count > 1
    ke = ds.Count > 1            ' đổi cỡ chữ làm dòng chữ dài ngắn khác đi, nên đường kẻ phải đo lại sau cùng
    MoDau doc, "Chuẩn hóa thể thức"
    On Error GoTo Hong
    For Each l In ds
        If l.Loai = "sai" Then
            SuaMot l
            daDoi = True
            If l.Ma = "ke" Or l.Ma = "mot_dong" Then ke = True
            If l.Ma = "bo_cuc" Or l.Ma = "khoang" Then bo = True
            If l.Ma = "bang_rong" Or l.Ma = "kho" Or l.Ma Like "le_*" Then rong = True      ' đổi lề xong bảng đang vừa có thể thành tràn
        End If
    Next
    he = HeCua(doc)
    If motDoan Or he = "KHAC" Then         ' bìa không có đường kẻ, khối ký để căn lại, bảng của bài thì không đụng tới
        ke = False
        bo = False
        rong = False
    End If
    If rong Then
        For Each t In doc.Tables
            If LaBangSoLieu(t) Then
                If TranLe(t) Then VuaLe t
            End If
        Next
    End If
    If (ke Or bo) And he <> "" Then DuyetKe doc, he, Nothing, bo
    SuaLoi = KetThuc(doc, "", False)
    Exit Function
Hong:
    loi = Err.Description
    SuaLoi = KetThuc(doc, loi, False)
End Function

Private Sub SuaMot(l As clsLoi)
    Dim r As Range, ps As PageSetup, ngang As Boolean
    For Each r In l.Vung
        Select Case l.Ma
            Case "phong": r.Font.Name = "Times New Roman"
            Case "phong_bia": r.Font.Name = l.Dung
            Case "truoc_bia"
                r.ParagraphFormat.SpaceBeforeAuto = False
                r.ParagraphFormat.SpaceBefore = l.GiaTri
            Case "trai_doan"
                r.ParagraphFormat.FirstLineIndent = 0
                r.ParagraphFormat.LeftIndent = MillimetersToPoints(l.GiaTri)
            Case "co": r.Font.Size = l.GiaTri
            Case "dam": r.Font.Bold = (l.GiaTri = 1)
            Case "nghieng": r.Font.Italic = (l.GiaTri = 1)
            Case "gach": r.Font.Underline = wdUnderlineNone
            Case "can": r.ParagraphFormat.Alignment = l.GiaTri
            Case "thut": r.ParagraphFormat.FirstLineIndent = MillimetersToPoints(l.GiaTri)
            Case "cach"
                r.ParagraphFormat.SpaceAfterAuto = False
                r.ParagraphFormat.SpaceAfter = l.GiaTri
            Case "dieu_dam": r.Font.Bold = True
            Case "khoang"
                r.ParagraphFormat.SpaceBeforeAuto = False
                r.ParagraphFormat.SpaceAfterAuto = False
                r.ParagraphFormat.SpaceBefore = 0
                r.ParagraphFormat.SpaceAfter = l.GiaTri
            Case "mau"
                r.Font.Color = wdColorAutomatic
                r.Font.Shading.Texture = wdTextureNone
                r.Font.Shading.BackgroundPatternColor = wdColorAutomatic
            Case "bang_chu": XetBang r.Tables(1), True
            Case "anh": XetAnh r.InlineShapes(1), True
            Case "ke", "mot_dong", "bo_cuc", "bang_rong"    ' SuaLoi làm sau cùng
            Case "cach_bo"
                r.ParagraphFormat.SpaceBeforeAuto = False
                r.ParagraphFormat.SpaceAfterAuto = False
                r.ParagraphFormat.SpaceBefore = Int(l.GiaTri / 1000)      ' trước * 1000 + sau
                r.ParagraphFormat.SpaceAfter = l.GiaTri - 1000 * Int(l.GiaTri / 1000)
            Case "dong"
                If l.GiaTri = 0 Then
                    r.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
                Else
                    r.ParagraphFormat.LineSpacingRule = IIf(l.GiaTri < 0, wdLineSpaceExactly, wdLineSpaceMultiple)
                    r.ParagraphFormat.LineSpacing = Abs(l.GiaTri)
                End If
            Case "dong_dang"
                r.ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
                r.ParagraphFormat.LineSpacing = 18
            Case Else
                Set ps = r.Sections(1).PageSetup
                Select Case l.Ma
                    Case "kho"
                        ngang = ps.PageWidth > ps.PageHeight
                        ps.PageWidth = MillimetersToPoints(IIf(ngang, 297, 210))
                        ps.PageHeight = MillimetersToPoints(IIf(ngang, 210, 297))
                    Case "le_tren": ps.TopMargin = MillimetersToPoints(l.GiaTri)
                    Case "le_duoi": ps.BottomMargin = MillimetersToPoints(l.GiaTri)
                    Case "le_trai": ps.LeftMargin = MillimetersToPoints(l.GiaTri)
                    Case "le_phai": ps.RightMargin = MillimetersToPoints(l.GiaTri)
                End Select
        End Select
    Next
End Sub

' Chữ ở mọi phần: thân, đầu trang, chân trang, chú thích, hộp chữ
' Số trang ở đầu trang, chân trang tự đổi theo trang đang xem, không phải chữ bị sửa
' shortcut: bỏ mọi chữ số ở phần đó, khi nào có lệnh sửa số trong đầu trang thì phải so kỹ hơn
Private Function BoSoTrang(x As Range) As String
    Dim i As Long
    BoSoTrang = x.Text
    If x.StoryType < wdEvenPagesHeaderStory Or x.StoryType > wdFirstPageFooterStory Then Exit Function
    If x.Fields.Count = 0 Then Exit Function
    For i = 0 To 9
        BoSoTrang = Replace(BoSoTrang, CStr(i), "")
    Next
End Function

Public Function TatCaChu(doc As Document) As String
    Dim r As Range, x As Range, kq As String
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            ' Word tự thêm bớt đầu trang, chân trang rỗng, không phải chữ của người dùng
            If x.Text <> vbCr Then kq = kq & BoSoTrang(x) & vbFormFeed
            Set x = x.NextStoryRange
        Loop
    Next
    ' dấu cuối hàng của bảng: Word lúc trả 13+7, lúc chỉ trả 7, dù chữ không đổi
    TatCaChu = Replace(kq, vbCr & Chr$(7), Chr$(7))
End Function
