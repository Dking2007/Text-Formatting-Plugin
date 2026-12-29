Option Explicit
' Hộp thoại trống dùng chung. Mọi nút và ô được thêm lúc chạy nên chữ tiếng Việt không bị vỡ.
' Nút và danh sách tự vẽ bằng nhãn phẳng: sáng lên khi rê chuột, đậm đi khi nhấn. Không gọi Windows API,
' vì máy cơ quan có thể chặn macro gọi API.
Private Const CAO_HANG As Double = 26
Private dk As New Collection
Private oLuot As String          ' phần đang có chuột ở trên
Private oNhan As String          ' phần đang bị nhấn
Private oVao As String           ' phần đang nhận phím
Private muc As New Collection    ' các hàng của danh sách: Array(tên, nhãn, màu)
Private soHang As Long
Private xDs As Double, rongDs As Double
Private coIcon As Boolean        ' máy có phông biểu tượng Segoe MDL2 Assets (Windows 10 trở lên)
Private mucDau As Long           ' số mục nằm trước hàng đầu tiên đang hiện
Public MucChon As Long           ' mục đang chọn, 0 là chưa chọn

Public Sub DatKho(ByVal rong As Double, ByVal cao As Double)
    Me.Width = rong + (Me.Width - Me.InsideWidth)
    Me.Height = cao + (Me.Height - Me.InsideHeight)
    Me.BackColor = RGB(255, 255, 255)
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
    If loai = "TextBox" Or loai = "ListBox" Or loai = "ComboBox" Then
        c.SpecialEffect = 0
        c.BorderStyle = 1
        c.BorderColor = RGB(190, 198, 209)
    End If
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

Private Function Co(ByVal ten As String) As Boolean
    Dim c As Object
    On Error Resume Next
    Set c = Me.Controls(ten)
    Co = Not c Is Nothing
    Err.Clear
End Function

' ---------- Nút ----------
' Nút thật nằm ngoài mép để nhận Tab, Enter, phím cách. Mặt nút là hai nhãn: v_ là nền, w_ là chữ.
' kieu: chinh (nền xanh), phu (viền), chu (chỉ có chữ)
Public Function Nut(ByVal ten As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
        ByVal chu As String, Optional ByVal kieu As String = "phu") As Object
    Dim c As Object
    Set Nut = Them("CommandButton", ten, -400, y, 60, h, chu)
    Set c = Them("Label", "v_" & ten, x, y, w, h)
    c.BackStyle = 1
    c.Tag = kieu
    Set c = Them("Label", "w_" & ten, x + 1, y + (h - 14) / 2, w - 2, 14, chu)
    c.TextAlign = 2
    If kieu = "chinh" Then c.Font.Bold = True      ' gán False thì Word lại vẽ đậm
    VeNut ten
End Function

Public Sub DatNut(ByVal ten As String, ByVal chu As String, ByVal bat As Boolean)
    If chu <> "" And Me.Controls("w_" & ten).Caption <> chu Then
        Me.Controls("w_" & ten).Caption = chu
        Me.Controls(ten).Caption = chu
    End If
    If Me.Controls(ten).Enabled <> bat Then
        Me.Controls(ten).Enabled = bat
        VeNut ten
    End If
End Sub

' Đổi nút giữa nền xanh và viền, dùng cho hàng nút chọn nhóm
Public Sub KieuNut(ByVal ten As String, ByVal kieu As String)
    Me.Controls("v_" & ten).Tag = kieu
    VeNut ten
End Sub

Public Function BamDuoc(ByVal ten As String) As Boolean
    BamDuoc = True
    If Co("v_" & ten) Then BamDuoc = Me.Controls(ten).Enabled
End Function

Private Sub VeNut(ByVal ten As String)
    Dim nen As Long, vien As Long, chu As Long, mat As Object
    Set mat = Me.Controls("v_" & ten)
    chu = RGB(27, 36, 48)
    nen = RGB(255, 255, 255)
    vien = RGB(200, 207, 217)
    If mat.Tag = "chinh" Then
        chu = RGB(255, 255, 255)
        nen = RGB(29, 75, 143)
        If ten = oLuot Then nen = RGB(38, 93, 173)
        If ten = oNhan Then nen = RGB(20, 54, 105)
        vien = nen
    Else
        If mat.Tag = "chu" Then chu = RGB(29, 75, 143)
        If ten = oLuot Then nen = RGB(237, 243, 251)
        If ten = oNhan Then nen = RGB(212, 225, 244)
        If mat.Tag = "chu" Then
            vien = nen
        ElseIf ten = oLuot Then
            vien = RGB(29, 75, 143)
        End If
    End If
    If Not Me.Controls(ten).Enabled Then
        chu = RGB(125, 134, 147)
        nen = IIf(mat.Tag = "chu", RGB(255, 255, 255), RGB(244, 245, 247))
        vien = IIf(mat.Tag = "chu", nen, RGB(226, 230, 236))
    ElseIf ten = oVao Then
        vien = RGB(27, 36, 48)
    End If
    mat.BackColor = nen
    mat.BorderStyle = 1
    mat.BorderColor = vien
    Me.Controls("w_" & ten).ForeColor = chu
End Sub

' ---------- Chuột và bàn phím ----------
Private Sub VeLai(ByVal ten As String)
    If ten Like "hang#*" Then
        VeHang Val(Mid$(ten, 5))
    ElseIf ten = "loi" Then
        If soHang > 0 Then VeHang MucChon - mucDau
    ElseIf ten <> "" Then
        If Co("v_" & ten) Then VeNut ten
    End If
End Sub

Public Sub Luot(ByVal ten As String)
    Dim cu As String
    If ten = oLuot Then Exit Sub
    cu = oLuot
    oLuot = ten
    VeLai cu
    VeLai ten
End Sub

Public Sub NhanXuong(ByVal ten As String)
    Dim cu As String
    If ten = oNhan Then Exit Sub
    cu = oNhan
    oNhan = ten
    VeLai cu
    VeLai ten
End Sub

Public Sub VaoO(ByVal ten As String)
    Dim cu As String, x As Variant
    If ten = oVao Then Exit Sub
    cu = oVao
    oVao = ten
    For Each x In Array(cu, ten)
        VeLai x
        If x <> "" Then
            If TypeName(Me.Controls(x)) = "TextBox" Then
                Me.Controls(x).BorderColor = IIf(x = oVao, RGB(29, 75, 143), RGB(190, 198, 209))
            End If
        End If
    Next
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Luot ""
End Sub

' ---------- Danh sách ----------
' Mỗi hàng gồm nền hb_, vạch chọn hk_, tên ht_, nhãn hn_. Nút ẩn "loi" nhận phím mũi tên.
' Trả về mép dưới của danh sách.
Public Function DungDs(ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal so As Long) As Double
    Dim i As Long, c As Object, t As Double
    soHang = so
    xDs = x: rongDs = w
    coIcon = CoPhongIcon()
    Them "CommandButton", "loi", -400, y, 60, 20
    For i = 1 To so
        t = y + (i - 1) * CAO_HANG
        Set c = Them("Label", "hb_" & i, x, t, w, CAO_HANG - 1)
        c.BackStyle = 1
        Set c = Them("Label", "hk_" & i, x, t, 3, CAO_HANG - 1)
        c.BackStyle = 1
        Them "Label", "ht_" & i, x + 11, t, w - 73, 25
        Set c = Them("Label", "hi_" & i, x + 10, t + 5.5, 18, 16)
        If coIcon Then c.Font.Name = "Segoe MDL2 Assets"
        c.Font.Size = 11.25
        c.ForeColor = RGB(29, 75, 143)
        Set c = Them("Label", "hn_" & i, x + w - 58, t + 5.5, 52, 14)
        c.BackStyle = 1
        c.TextAlign = 2
        c.Font.Size = 8.25
    Next
    t = y + so * CAO_HANG + 1
    Nut "truoc", x + w - 58, t, 28, 18, ChrW(&H2039), "phu"
    Nut "sau", x + w - 28, t, 28, 18, ChrW(&H203A), "phu"
    Set c = Them("Label", "trang", x, t + 3, w - 66, 14)
    c.ForeColor = RGB(86, 97, 115)
    c.Font.Size = 8.25
    DungDs = t + 23
End Function

Public Sub XoaMuc()
    Set muc = New Collection
    MucChon = 0
    mucDau = 0
End Sub

Public Sub ThemMuc(ByVal ten As String, ByVal nhan As String, ByVal mau As Long, Optional ByVal icon As String = "")
    muc.Add Array(ten, nhan, mau, icon)
End Sub

Public Sub VeDs()
    Dim i As Long, nhieu As Boolean, x As Variant
    If mucDau >= muc.Count Then mucDau = 0
    For i = 1 To soHang
        VeHang i
    Next
    nhieu = muc.Count > soHang
    For Each x In Array("v_truoc", "w_truoc", "v_sau", "w_sau", "trang")
        Me.Controls(x).Visible = nhieu
    Next
    DatNut "truoc", "", nhieu And mucDau > 0
    DatNut "sau", "", nhieu And mucDau + soHang < muc.Count
    Me.Controls("trang").Caption = (mucDau + 1) & " - " & IIf(mucDau + soHang < muc.Count, mucDau + soHang, muc.Count) & " trong " & muc.Count & " mục"
End Sub

Private Sub VeHang(ByVal i As Long)
    Dim m As Variant, x As Variant, co1 As Boolean, dangChon As Boolean, nen As Long
    If i < 1 Or i > soHang Then Exit Sub
    co1 = mucDau + i <= muc.Count
    For Each x In Array("hb_", "hk_", "ht_", "hn_", "hi_")
        Me.Controls(x & i).Visible = co1
    Next
    If Not co1 Then Exit Sub
    m = muc(mucDau + i)
    dangChon = (mucDau + i = MucChon)
    nen = RGB(248, 249, 251)
    If oLuot = "hang" & i Then nen = RGB(237, 243, 251)
    If dangChon Or oNhan = "hang" & i Then nen = RGB(222, 233, 248)
    Me.Controls("hb_" & i).BackColor = nen
    Me.Controls("hb_" & i).BorderStyle = IIf(dangChon And oVao = "loi", 1, 0)
    Me.Controls("hk_" & i).BackColor = IIf(dangChon, RGB(29, 75, 143), nen)
    Me.Controls("hi_" & i).Visible = coIcon And m(3) <> ""
    If coIcon And m(3) <> "" Then Me.Controls("hi_" & i).Caption = ChrW(CLng("&H" & m(3)))
    With Me.Controls("ht_" & i)
        .Left = xDs + IIf(coIcon And m(3) <> "", 33, 11)
        .Width = rongDs - IIf(coIcon And m(3) <> "", 95, 73)
        .Caption = m(0)
        .Font.Size = IIf(Len(m(0)) > 34, 8.25, 9.75)      ' tên dài xuống hai dòng
        .Top = Me.Controls("hb_" & i).Top + IIf(Len(m(0)) > 34, 0.5, 5)
    End With
    Me.Controls("hn_" & i).Visible = m(1) <> ""
    With Me.Controls("hn_" & i)
        .Caption = m(1)
        .ForeColor = m(2)
        .BackColor = MauNhat(m(2))
    End With
End Sub

' Nền nhạt cho nhãn: pha màu chữ với 88% trắng
Private Function MauNhat(ByVal mau As Long) As Long
    MauNhat = RGB(224 + (mau And 255) * 0.12, 224 + ((mau \ 256) And 255) * 0.12, 224 + ((mau \ 65536) And 255) * 0.12)
End Function

' Hàng đang hiện thứ i là mục nào
Public Function MucCuaHang(ByVal i As Long) As Long
    MucCuaHang = mucDau + i
End Function

Public Function ChonMuc(ByVal i As Long) As Boolean
    Dim cu As Long
    If i < 1 Or i > muc.Count Then Exit Function
    cu = MucChon
    MucChon = i
    If i <= mucDau Or i > mucDau + soHang Then
        mucDau = ((i - 1) \ soHang) * soHang
        VeDs
    Else
        VeHang cu - mucDau
        VeHang i - mucDau
    End If
    ChonMuc = True
End Function

Public Sub LatTrang(ByVal huong As Long)
    If mucDau + huong * soHang < 0 Or mucDau + huong * soHang >= muc.Count Then Exit Sub
    mucDau = mucDau + huong * soHang
    VeDs
End Sub

' Bấm X chỉ ẩn đi. Nơi mở hộp sẽ dọn, tránh hủy hộp khi một nút của nó còn đang chạy.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
        If Me.Tag = "goiy" Then SuKien Me, "huy", "bam"      ' đóng bằng dấu X là tắt cho văn bản này
    End If
End Sub
