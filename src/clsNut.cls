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
    ' Mặt nút và các mảnh của một hàng đều tính là chính nút đó, hàng đó
    If tenNut Like "[vw]_*" Then tenNut = Mid$(tenNut, 3)
    If tenNut Like "h[btnki]_*" Then tenNut = "hang" & Mid$(tenNut, 4)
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

Private Sub nut_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If tenNut <> "loi" Then Exit Sub      ' danh sách tự vẽ: phím mũi tên đổi hàng
    If KeyCode = 38 Then
        KeyCode = 0
        SuKien hop, tenNut, "len"
    ElseIf KeyCode = 40 Then
        KeyCode = 0
        SuKien hop, tenNut, "xuong"
    End If
End Sub

Private Sub nut_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not hop Is Nothing Then hop.VaoO tenNut
End Sub

Private Sub nhan_Click()
    If hop.BamDuoc(tenNut) Then SuKien hop, tenNut, "bam"
End Sub

' Bấm nhanh hai lần thì lần sau Word báo là DblClick, không báo Click
Private Sub nhan_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If hop.BamDuoc(tenNut) Then SuKien hop, tenNut, "bam"
End Sub

Private Sub nhan_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    hop.Luot tenNut
End Sub

Private Sub nhan_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    hop.NhanXuong tenNut
End Sub

Private Sub nhan_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not hop Is Nothing Then hop.NhanXuong ""
End Sub

Private Sub chon_Click()
    SuKien hop, tenNut, "bam"
End Sub

Private Sub hopDs_Click()
    SuKien hop, tenNut, "chon"
End Sub

Private Sub hopDs_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    hop.Luot ""
End Sub

Private Sub oChu_Change()
    SuKien hop, tenNut, "doi"
End Sub

Private Sub oChu_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If hop Is Nothing Then Exit Sub
    hop.VaoO tenNut
    SuKien hop, tenNut, "vao"
End Sub

Private Sub oChu_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    hop.VaoO tenNut
    SuKien hop, tenNut, "vao"
End Sub

Private Sub oChu_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    hop.Luot ""
End Sub
