Option Explicit
Private Const TRANG As String = "https://github.com/Dking2007/Text-Formatting-Plugin#readme"

' Mọi nút trên tab đều gọi về đây, phân biệt bằng Tag
Public Sub Lenh(control As Object)
    Dim t As String
    On Error GoTo Hong
    NoiTheoDoi
    AnGoiY
    t = control.Tag
    Select Case t
        Case "tao": MoTao
        Case "docanh": Bao "Ra màn hình nền, mở biểu tượng Ảnh thành văn bản rồi chọn ảnh. Dò lại chữ, bấm Mở trong Word, sau đó bấm Xử lý văn bản. Chưa có biểu tượng thì tải gói ND30-day-du.zip và cài lại."
        Case "mau": MoMau
        Case "doan": MoDoan
        Case "bochuan": MoBoChuan
        Case "donvi": MoDonVi 0
        Case "tukiem": ChayTuKiem
        Case "congcu": MoCongCu
        Case "huongdan": ThisDocument.FollowHyperlink TRANG
        Case "kiem", "chuan", "nhan", "don", "noi", "so", "chinhta", "suact", "phong", "sotd", "luumau", "xuly", "bia"
            LenhVanBan t
        Case Else
            If Left$(t, 4) = "gan:" Or Left$(t, 3) = "lk:" Then
                LenhVanBan t
            ElseIf Left$(t, 3) = "cc:" Then
                MoCongCu Mid$(t, 4)
            Else
                MoTao t
            End If
    End Select
    GoiYLamLai
    DoiVanBan
    Exit Sub
Hong:
    BatVe True
    Bao "Có lỗi ở lệnh " & t & ", chưa làm xong. Word báo: " & Err.Description & " (ND30 " & PhienBan() & ")"
End Sub

' Các lệnh cần có văn bản đang mở
Private Sub LenhVanBan(ByVal t As String)
    If Documents.Count = 0 Then
        Bao "Chưa mở văn bản nào."
        Exit Sub
    End If
    Select Case t
        Case "kiem": MoKiem False
        Case "chuan": MoKiem True
        Case "nhan": NhanDienRoiKiem ActiveDocument
        Case "don": DonRoiBao
        Case "noi": NoiDongChon
        Case "phong": ChuyenPhongRoiBao
        Case "sotd": DoiSoRoiBao
        Case "luumau": MoLuuMau
        Case "bia": GanBiaDangMo ActiveDocument
        Case "so": ChenSoBangChu
        Case "chinhta": MoChinhTa False
        Case "suact": MoChinhTa True
        Case "xuly": MoKiem False, True
        Case Else: If Left$(t, 3) = "lk:" Then LenhLienKet Mid$(t, 4) Else GanDoanChon Mid$(t, 5)
    End Select
End Sub
