Option Explicit
' Trích yếu viết hoa toàn bộ thì đưa về chữ thường. Tên riêng dò từ chính lời văn bên dưới và danh sách tên phải viết hoa.
' Còn tên không chắc thì trả về "" để người dùng tự sửa, không đoán. Chỉ nhận chữ, không đụng Word, nên thử được bằng cscript.
Public thanBai As String       ' lời văn để dò tên riêng, KiemTra đặt trước khi hỏi ChuDung

Private Function LaChuCai(ByVal c As String) As Boolean
    LaChuCai = (LCase$(c) <> UCase$(c))
End Function

Private Function DanhGioi(ByVal s As String, ByVal i As Long) As Boolean
    DanhGioi = True
    If i >= 1 And i <= Len(s) Then DanhGioi = Not (LaChuCai(Mid$(s, i, 1)) Or InStr(1, "0123456789", Mid$(s, i, 1), 0) > 0)
End Function

Private Function Trong(ByVal tu As String, ByVal ds As String) As Boolean
    Trong = InStr(1, "|" & ds & "|", "|" & tu & "|", 0) > 0
End Function

' Tiếng Việt viết được: phụ âm đầu, nguyên âm, phụ âm cuối. Không khớp là chữ viết tắt hay chữ nước ngoài.
Public Function AmTiet(ByVal tu As String) As Boolean
    Dim k As String, a As Long, b As Long
    k = KhongDau(tu)
    a = 1
    Do While a <= Len(k)
        If InStr(1, "aeiouy", Mid$(k, a, 1), 0) > 0 Then Exit Do
        a = a + 1
    Loop
    b = a
    Do While b <= Len(k)
        If InStr(1, "aeiouy", Mid$(k, b, 1), 0) = 0 Then Exit Do
        b = b + 1
    Loop
    If b = a Or b - a > 3 Then Exit Function
    AmTiet = Trong(Left$(k, a - 1), "|b|c|ch|d|g|gh|h|k|kh|l|m|n|ng|ngh|nh|p|ph|q|r|s|t|th|tr|v|x") And Trong(Mid$(k, b), "|c|ch|m|n|ng|nh|p|t")
End Function

' Cụm cum (chữ thường) nằm trong than thì tiếng ở vị trí tu, dài n, viết thế nào. 0: không gặp, 1: thường, 2: hoa chữ đầu, 3: hoa hết
' sauDo: chữ đứng sau cũng phải viết hoa mới tính, vì tên riêng thường từ hai tiếng
Private Function CachGhi(ByVal than As String, ByVal thuong As String, ByVal cum As String, ByVal tu As Long, ByVal n As Long, ByVal sauDo As Long) As Long
    Dim i As Long, j As Long, g As String, c As String, hoa As Boolean
    i = InStr(1, thuong, cum, 0)
    Do While i > 0
        g = Mid$(than, i, Len(cum))
        If DanhGioi(than, i - 1) And DanhGioi(than, i + Len(cum)) And UCase$(g) <> g Then
            g = Mid$(than, i + tu - 1, n)
            hoa = (UCase$(Left$(g, 1)) = Left$(g, 1))
            j = i - 1
            Do While j > 0
                If InStr(1, " " & ChrW(160) & vbTab & """" & ChrW(8220) & "-+", Mid$(than, j, 1), 0) = 0 Then Exit Do
                j = j - 1
            Loop
            c = vbCr
            If j > 0 Then c = Mid$(than, j, 1)
            If n > 1 And UCase$(g) = g Then
                CachGhi = 3
                Exit Function
            ElseIf Not hoa Then
                CachGhi = 1                  ' có chỗ viết thường thì không phải tên riêng
                Exit Function
            ElseIf tu = 1 And InStr(1, ".:;!?)/" & vbCr & Chr$(7) & Chr$(11), c, 0) > 0 Then
                ' đầu câu thì viết hoa không nói lên gì
            ElseIf sauDo = 0 Then
                CachGhi = 2
            ElseIf UCase$(Mid$(than, i + sauDo - 1, 1)) = Mid$(than, i + sauDo - 1, 1) Then
                CachGhi = 2
            End If
        End If
        i = InStr(i + 1, thuong, cum, 0)
    Loop
End Function

Public Function HaTrich(ByVal s As String, ByVal than As String) As String
    Dim t As String, goc As String, thuong As String, x As Variant, ten As String, i As Long, j As Long, m As Long, k As Long, n As Long, truoc As String, hai As String, sau As String, biet As String
    Dim dau() As Long, dai() As Long, kieu() As Long, tu() As String
    HaTrich = ""
    goc = s
    For Each x In Array(9, 11, 160)
        s = Replace(s, ChrW(x), " ")
    Next
    than = Replace(than, ChrW(160), " ")
    thuong = LCase$(than)
    t = LCase$(s)
    ReDim dau(Len(s) + 1)
    ReDim dai(Len(s) + 1)
    ReDim kieu(Len(s) + 1)
    ReDim tu(Len(s) + 1)
    i = 1
    Do While i <= Len(t)                     ' tách tiếng, bỏ dấu câu hai bên
        If Mid$(t, i, 1) = " " Then
            i = i + 1
        Else
            j = i
            Do While j <= Len(t)
                If Mid$(t, j, 1) = " " Then Exit Do
                j = j + 1
            Loop
            k = j
            Do While i < j
                If Not DanhGioi(t, i) Then Exit Do
                i = i + 1
            Loop
            n = j
            Do While n > i
                If Not DanhGioi(t, n - 1) Then Exit Do
                n = n - 1
            Loop
            If n > i Then
                m = m + 1
                dau(m) = i: dai(m) = n - i: tu(m) = Mid$(t, i, n - i)
            End If
            i = k
        End If
    Loop
    If m < 3 Then Exit Function
    ' 1. tên đã biết
    For Each x In Split(TenVietHoa() & "|tết Nguyên đán|Quốc khánh|Trung ương Đảng", "|")
        ten = x
        i = InStr(1, t, LCase$(ten), 0)
        Do While i > 0
            If DanhGioi(t, i - 1) And DanhGioi(t, i + Len(ten)) Then
                For j = 1 To m
                    If dau(j) >= i And dau(j) < i + Len(ten) And kieu(j) = 0 Then kieu(j) = 1 - (Mid$(ten, dau(j) - i + 1, 1) <> Mid$(t, dau(j), 1))
                Next
            End If
            i = InStr(i + Len(ten), t, LCase$(ten), 0)
        Loop
    Next
    ' 2. chữ viết tắt, số La Mã, số hiệu
    For j = 1 To m
        truoc = ""
        If j > 1 Then truoc = tu(j - 1)
        If kieu(j) = 0 Then
            k = 0
            n = 0
            For i = 1 To dai(j)
                If InStr(1, "ivxlc", Mid$(tu(j), i, 1), 0) > 0 Then k = k + 1
                If InStr(1, "0123456789/", Mid$(tu(j), i, 1), 0) > 0 Then n = n + 1
            Next
            If k = dai(j) And (Trong(truoc, "quý|khóa|khoá|kỳ|thứ|lần|phần|mục|loại|hạng|nhóm") Or (k > 1 And Not Trong(tu(j), "vi|xi|li"))) Then
                kieu(j) = 3
            ElseIf n > 0 Then
                kieu(j) = 3
            ElseIf InStr(1, tu(j), "-", 0) = 0 And Not AmTiet(tu(j)) Then
                kieu(j) = 3
            End If
        End If
    Next
    ' 3. so với lời văn
    For j = 1 To m
        If kieu(j) = 0 Then
            k = 0
            If j > 1 Then k = CachGhi(than, thuong, Mid$(t, dau(j - 1), dau(j) + dai(j) - dau(j - 1)), dau(j) - dau(j - 1) + 1, dai(j), 0)
            If k = 0 And j < m Then k = CachGhi(than, thuong, Mid$(t, dau(j), dau(j + 1) + dai(j + 1) - dau(j)), 1, dai(j), dau(j + 1) - dau(j) + 1)
            ' "Công ty Thí Dụ": tiếng thứ hai viết thường, tiếng thứ ba viết hoa
            If k = 0 And j < m - 1 Then k = CachGhi(than, thuong, Mid$(t, dau(j), dau(j + 2) + dai(j + 2) - dau(j)), 1, dai(j), dau(j + 2) - dau(j) + 1)
            kieu(j) = k
        End If
    Next
    ' 4. chỗ hay đứng trước tên riêng mà không dò ra tên thì thôi, để người dùng tự sửa
    biet = "xã|phường|trấn|quận|huyện|tỉnh|phố|thôn|ấp|ông|bà|tại|đường|chí|ty|viện|tâm|đoàn|sở|luật|đền|chùa|cầu|sông|hồ|núi"
    For j = 1 To m
        truoc = ""
        sau = ""
        If j > 1 Then truoc = tu(j - 1)
        If j < m Then sau = Mid$(t, dau(j) + dai(j), dau(j + 1) - dau(j) - dai(j))
        hai = truoc & " " & tu(j)
        If kieu(j) = 0 And Trong(tu(j), "nguyễn|trần|huỳnh|phan|bùi|đặng|lê|ngô|võ|vũ|hoàng") Then Exit Function
        If j < m And sau = " " And Trong(tu(j), biet) Then
            If Trong(tu(j), "chí|ty|viện|tâm|đoàn") And Not Trong(hai, "đồng chí|công ty|bệnh viện|học viện|trung tâm|tập đoàn") Then
                ' "tạp chí", "quan tâm", "thanh tra toàn đoàn": không phải
            ElseIf Trong(hai, "cơ sở|trụ sở|pháp luật|kỷ luật|kỉ luật|nghi lễ|nhu cầu|yêu cầu|toàn cầu|nông thôn|con đường|thị xã|thành phố") And tu(j) <> "xã" And tu(j) <> "phố" Then
                ' chữ thường
            ElseIf kieu(j + 1) = 0 And Not Trong(tu(j + 1), "hội|viên|và|năm|đến|trong|trên|giai|về|với|theo|khi|là|có|quản|không|được|thuộc|tại|ở|nhiệm|lần|đã|tháng|quý|ngày|hoặc|số|thông|học|đầu|cho|để|của|đạt|nông|mới|các|một|những|đơn|địa|cơ|trụ|sư|lệ|nhà|văn|phục|trực|ủy|xã|phường|lối|bộ|bơi|thị|huyện|tỉnh|sau|từ|do|bị|còn|sẽ|phải|này|hành|sơ|kết|khai|tổng|ký|tang|trọng|trương") Then
                Exit Function
            End If
        End If
    Next
    For Each x In Array("nam định", "thái bình", "hòa bình", "cao bằng", "hải dương", "ninh bình", "bình dương", "lai châu", "điện biên", "nghệ an", "gia lai", "lâm đồng", "thanh hóa")
        i = InStr(1, t, x, 0)
        If i > 0 Then
            For j = 1 To m
                If dau(j) = i And kieu(j) = 0 Then Exit Function
            Next
        End If
    Next
    ' ghép lại, mọi dấu câu và khoảng trắng giữ nguyên
    For j = 1 To m
        ten = tu(j)
        If kieu(j) = 3 Then ten = Mid$(s, dau(j), dai(j))
        If kieu(j) = 2 Or j = 1 Then ten = UCase$(Left$(ten, 1)) & Mid$(ten, 2)
        If j < m Then
            If tu(j + 1) = "số" And InStr(1, "0123456789", Left$(tu(IIf(j + 2 > m, j + 1, j + 2)), 1), 0) > 0 And j > 1 Then
                If Trong(tu(j - 1) & " " & tu(j), "nghị định|thông tư|quyết định|nghị quyết|chỉ thị|công văn|công điện|tờ trình|thông báo|pháp lệnh|kế hoạch") Then
                    t = Left$(t, dau(j - 1) - 1) & UCase$(Mid$(t, dau(j - 1), 1)) & Mid$(t, dau(j - 1) + 1)
                End If
            End If
        End If
        t = Left$(t, dau(j) - 1) & ten & Mid$(t, dau(j) + dai(j))
    Next
    For i = 1 To Len(goc)
        If Mid$(t, i, 1) = " " And Mid$(goc, i, 1) <> " " Then t = Left$(t, i - 1) & Mid$(goc, i, 1) & Mid$(t, i + 1)
    Next
    If t <> goc Then HaTrich = t
End Function
