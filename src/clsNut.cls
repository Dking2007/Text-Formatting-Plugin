Option Explicit
' Nối sự kiện của nút thêm lúc chạy về một chỗ: GiaoDien.SuKien
Private WithEvents nut As MSForms.CommandButton
Private WithEvents hopDs As MSForms.ListBox
Private WithEvents oChu As MSForms.TextBox
Private WithEvents nhan As MSForms.Label
Private WithEvents chon As MSForms.OptionButton
Private hop As frmHop
Private tenNut As String

Public Sub Gan(f As frmHop, c As Object, ByVal loai As String)
    Set hop = f
    tenNut = c.Name
    Select Case loai
        Case "CommandButton": Set nut = c
        Case "ListBox": Set hopDs = c
        Case "TextBox": Set oChu = c
        Case "Label": Set nhan = c
        Case "OptionButton": Set chon = c
    End Select
End Sub

Public Sub Thao()
    Set nut = Nothing
    Set hopDs = Nothing
    Set oChu = Nothing
    Set nhan = Nothing
    Set chon = Nothing
    Set hop = Nothing
End Sub

Private Sub nut_Click()
    SuKien hop, tenNut, "bam"
End Sub

Private Sub nhan_Click()
    SuKien hop, tenNut, "bam"
End Sub

Private Sub chon_Click()
    SuKien hop, tenNut, "bam"
End Sub

Private Sub hopDs_Click()
    SuKien hop, tenNut, "chon"
End Sub

Private Sub oChu_Change()
    SuKien hop, tenNut, "doi"
End Sub

Private Sub oChu_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    SuKien hop, tenNut, "vao"
End Sub

Private Sub oChu_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SuKien hop, tenNut, "vao"
End Sub
