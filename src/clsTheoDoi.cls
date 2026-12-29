Option Explicit
' Nối sự kiện của Word về GoiY. Word báo khi con trỏ sang chỗ khác hoặc bấm Enter, không báo từng chữ gõ.
Private WithEvents ung As Word.Application

Public Sub GanUng()
    Set ung = Application
End Sub

Private Sub ung_WindowSelectionChange(ByVal Sel As Selection)
    ConTroDoi Sel
End Sub

Private Sub ung_DocumentChange()
    DoiVanBan
End Sub

Private Sub ung_DocumentBeforeClose(ByVal Doc As Document, Cancel As Boolean)
    If Documents.Count <= 1 Then DongGoiY
End Sub

Private Sub ung_Quit()
    DongGoiY
End Sub
