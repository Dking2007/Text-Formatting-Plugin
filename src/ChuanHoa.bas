Option Explicit

' Sửa các lỗi "sai" trong ds. Trả về "" nếu tốt, nếu không trả về lý do và văn bản đã được trả lại như cũ.
Public Function SuaLoi(doc As Document, ds As Collection) As String
    Dim truoc As String, l As clsLoi, ur As UndoRecord, daSua As Boolean, loi As String
    truoc = TatCaChu(doc)
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Chuẩn hóa thể thức"
    On Error GoTo Hong
    For Each l In ds
        If l.Loai = "sai" Then
            SuaMot l
            daSua = True
        End If
    Next
    ur.EndCustomRecord
    On Error GoTo 0
    If TatCaChu(doc) <> truoc Then
        doc.Undo 1
        If TatCaChu(doc) = truoc Then
            SuaLoi = "Chữ trong văn bản bị thay đổi nên đã tự hoàn tác."
        Else
            SuaLoi = "Chữ trong văn bản bị thay đổi. Bấm Ctrl+Z để trả lại như cũ, và đừng lưu file."
        End If
    End If
    Exit Function
Hong:
    loi = Err.Description
    ur.EndCustomRecord
    If daSua Then doc.Undo 1
    SuaLoi = "Không sửa được nên đã trả lại như cũ. Word báo: " & loi
End Function

Private Sub SuaMot(l As clsLoi)
    Dim r As Range, ps As PageSetup, ngang As Boolean
    For Each r In l.Vung
        Select Case l.Ma
            Case "phong": r.Font.Name = "Times New Roman"
            Case "co": r.Font.Size = l.GiaTri
            Case "dam": r.Font.Bold = (l.GiaTri = 1)
            Case "nghieng": r.Font.Italic = (l.GiaTri = 1)
            Case "can": r.ParagraphFormat.Alignment = l.GiaTri
            Case "thut": r.ParagraphFormat.FirstLineIndent = MillimetersToPoints(l.GiaTri)
            Case "cach"
                r.ParagraphFormat.SpaceAfterAuto = False
                r.ParagraphFormat.SpaceAfter = l.GiaTri
            Case "dong": r.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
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
Public Function TatCaChu(doc As Document) As String
    Dim r As Range, x As Range, kq As String
    For Each r In doc.StoryRanges
        Set x = r
        Do While Not x Is Nothing
            kq = kq & x.Text & vbFormFeed
            Set x = x.NextStoryRange
        Loop
    Next
    TatCaChu = kq
End Function
