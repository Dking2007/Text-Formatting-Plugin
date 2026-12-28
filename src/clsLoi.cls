Option Explicit
Public Loai As String      ' sai: sửa được; xem: người dùng tự xem
Public Ma As String        ' việc phải sửa
Public Ten As String
Public Dang As String
Public Dung As String
Public GiaTri As Double    ' giá trị sẽ đặt khi sửa
Public O As String         ' ô trên tờ giấy thu nhỏ
Public Vung As Collection  ' các chỗ có lỗi

Private Sub Class_Initialize()
    Set Vung = New Collection
End Sub
