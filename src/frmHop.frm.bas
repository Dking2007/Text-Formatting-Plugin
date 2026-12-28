Option Explicit
' Hộp thoại trống dùng chung. Mọi nút và ô được thêm lúc chạy nên chữ tiếng Việt không bị vỡ.
Private dk As New Collection

Public Sub DatKho(ByVal rong As Double, ByVal cao As Double)
    Me.Width = rong + (Me.Width - Me.InsideWidth)
    Me.Height = cao + (Me.Height - Me.InsideHeight)
    Me.BackColor = RGB(244, 245, 247)
End Sub

Public Sub Mo(Optional ByVal kieu As Long = 1)
    If dangThu Then ThuHop Me Else Me.Show kieu
End Sub

Public Function Them(ByVal loai As String, ByVal ten As String, ByVal x As Double, ByVal y As Double, _
        ByVal w As Double, ByVal h As Double, Optional ByVal chu As String = "") As Object
    Dim c As Object, k As clsNut
    Set c = Me.Controls.Add("Forms." & loai & ".1", ten, True)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9.75
    c.ForeColor = RGB(27, 36, 48)
    Select Case loai
        Case "Label"
            c.BackStyle = 0
            c.Caption = chu
        Case "CommandButton", "OptionButton"
            c.Caption = chu
        Case "TextBox"
            c.Text = chu
    End Select
    Set k = New clsNut
    k.Gan Me, c, loai
    dk.Add k
    Set Them = c
End Function

Public Sub Thao()
    Dim k As clsNut
    For Each k In dk
        k.Thao
    Next
    Set dk = New Collection
End Sub

' Bấm X chỉ ẩn đi. Nơi mở hộp sẽ dọn, tránh hủy hộp khi một nút của nó còn đang chạy.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub
