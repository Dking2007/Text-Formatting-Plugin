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
        Case "docanh": MoDocAnh
        Case "mau": MoMau
        Case "doan": MoDoan
        Case "bochuan": MoBoChuan
        Case "donvi": MoDonVi 0
        Case "tukiem": ChayTuKiem
        Case "congcu": MoCongCu
        Case "thumuc": MoThuMuc
        Case "sosanh": MoSoSanh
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

' Khung đọc ảnh là add-in COM riêng (doc-anh/), chỉ có trong gói đầy đủ. Word chỉ nạp nó từ lần bấm đầu tiên.
Public Function DocAnhCom() As Object
    Dim a As Object
    For Each a In Application.COMAddIns
        If a.ProgID = "ND30.DocAnh" Then
            If Not a.Connect Then a.Connect = True
            Set DocAnhCom = a.Object
            Exit Function
        End If
    Next
End Function

Private Sub MoDocAnh()
    Dim k As Object, s As String
    Set k = DocAnhCom()
    If k Is Nothing Then
        Bao "Máy này chưa có phần đọc ảnh. Tải gói ND30-day-du.zip, đóng Word rồi chạy lại Cai-dat-ND30.cmd."
        Exit Sub
    End If
    s = k.Mo()
    If s <> "" Then Bao s
End Sub

' Khung đọc ảnh gọi về sau khi đưa chữ vào văn bản mới
Public Sub XuLyTuAnh()
    LenhVanBan "xuly"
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
