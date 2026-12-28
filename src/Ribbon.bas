Option Explicit
Private Const TRANG As String = "https://github.com/Dking2007/Text-Formatting-Plugin#readme"

' Mọi nút trên tab đều gọi về đây, phân biệt bằng Tag
Public Sub Lenh(control As Object)
    On Error GoTo Hong
    Select Case control.Tag
        Case "tao": MoTao
        Case "donvi": MoDonVi 0
        Case "huongdan": ThisDocument.FollowHyperlink TRANG
        Case "kiem", "chuan"
            If Documents.Count = 0 Then
                Bao "Chưa mở văn bản nào."
            Else
                MoKiem control.Tag = "chuan"
            End If
        Case Else: MoTao control.Tag
    End Select
    Exit Sub
Hong:
    Bao "Có lỗi, chưa làm xong. Word báo: " & Err.Description
End Sub
