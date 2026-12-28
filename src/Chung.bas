Option Explicit
' Chữ tiếng Việt trong mã được dong_goi.py đổi thành V("...~1EA1...") khi đóng gói,
' nên không phụ thuộc bảng mã của máy.

Public Function V(ByVal s As String) As String
    Dim i As Long, kq As String, m() As String
    If s = "" Then Exit Function      ' trong Word, Split của chuỗi rỗng không có phần tử nào
    m = Split(s, "~")
    kq = m(0)
    For i = 1 To UBound(m)
        kq = kq & ChrW(CLng("&H" & Left$(m(i), 4))) & Mid$(m(i), 5)
    Next
    V = kq
End Function

Public Function MaHoa(ByVal s As String) As String
    Dim i As Long, c As Long, kq As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Or c > 125 Then   ' 126 là dấu ~ dùng để mã hóa
            kq = kq & "~" & Right$("000" & Hex$(c), 4)
        Else
            kq = kq & Mid$(s, i, 1)
        End If
    Next
    MaHoa = kq
End Function

Public Function KhongDau(ByVal s As String) As String
    Dim i As Long, j As Long, c As String, kq As String, co As String, goc As String
    co = "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
    goc = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd"
    s = LCase$(s)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If AscW(c) < &H300 Or AscW(c) > &H36F Then
            j = InStr(1, co, c, vbBinaryCompare)
            If j > 0 Then kq = kq & Mid$(goc, j, 1) Else kq = kq & c
        End If
    Next
    KhongDau = kq
End Function

' Thông tin đơn vị: he là "ND30" hoặc "DANG". Registry của VBA chỉ giữ được ANSI nên phải mã hóa.
Public Function DocDonVi(ByVal he As String, ByVal ten As String) As String
    DocDonVi = V(GetSetting("ND30-AddIn", he, ten, ""))
End Function

Public Sub GhiDonVi(ByVal he As String, ByVal ten As String, ByVal s As String)
    SaveSetting "ND30-AddIn", he, ten, MaHoa(s)
End Sub

Public Function CoMuc(ds As Collection, ByVal khoa As String) As Boolean
    Dim x As Boolean
    On Error Resume Next
    x = IsObject(ds.Item(khoa))
    CoMuc = (Err.Number = 0)
    Err.Clear
End Function
