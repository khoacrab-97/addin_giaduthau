Option Explicit

' Cập nhật add-in từ GitHub Releases.
' Phát hành bản mới: tăng GDT_VERSION, build, tạo Release có tag "v" & GDT_VERSION (vd v1.1.0)
' và đính kèm file GiaDuThau.xlam.

Public Const GDT_VERSION As String = "1.2.0"
Private Const REPO As String = "khoacrab-97/addin_giaduthau"

Public Sub CheckUpdate()
    Dim h As Object, json As String, tag As String, url As String
    On Error GoTo EH
    Set h = HttpGet("https://api.github.com/repos/" & REPO & "/releases/latest")
    If h.Status = 404 Then
        Msg "Chưa có bản phát hành nào trên GitHub Releases.\nPhiên bản đang dùng: " & GDT_VERSION
        Exit Sub
    End If
    If h.Status <> 200 Then Err.Raise vbObjectError + 2, , "GitHub trả về mã " & h.Status
    json = h.ResponseText
    tag = JsonStr(json, "tag_name")
    If CompareVer(tag, GDT_VERSION) <= 0 Then
        Msg "Bạn đang dùng bản mới nhất (" & GDT_VERSION & ")."
        Exit Sub
    End If
    url = XlamUrl(json)
    If url = "" Then Msg "Bản " & tag & " chưa có file .xlam đính kèm trên Releases.", vbExclamation: Exit Sub
    If Ask("Đã có bản mới " & tag & " (đang dùng " & GDT_VERSION & ").\nTải và cài đặt?", vbYesNo, "Tải và cài đặt|Để sau") <> vbYes Then Exit Sub
    InstallFrom url
    Msg "Đã tải bản " & tag & ".\n\nHãy ĐÓNG TẤT CẢ cửa sổ Excel rồi mở lại để dùng bản mới."
    Exit Sub
EH:
    Msg "Không cập nhật được: " & Err.Description, vbExclamation
End Sub

Private Function HttpGet(ByVal url As String) As Object
    Dim h As Object
    Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    h.Open "GET", url, False
    h.SetRequestHeader "User-Agent", "GiaDuThau-Addin"
    h.Send
    Set HttpGet = h
End Function

' Tải file mới về <add-in>.new; Excel đang khóa file add-in nên một tiến trình ẩn
' sẽ chờ Excel đóng rồi thay file (chờ tối đa 24 giờ).
Private Sub InstallFrom(ByVal url As String)
    Dim h As Object, st As Object, b As Variant, target As String, tmp As String, cmd As String
    Set h = HttpGet(url)
    If h.Status <> 200 Then Err.Raise vbObjectError + 3, , "Tải file thất bại (mã " & h.Status & ")"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write h.ResponseBody
    st.Position = 0
    b = st.Read(2)
    If st.Size < 10000 Or b(0) <> 80 Or b(1) <> 75 Then Err.Raise vbObjectError + 4, , "File tải về không phải add-in hợp lệ"
    target = ThisWorkbook.FullName
    tmp = target & ".new"
    st.SaveToFile tmp, 2
    st.Close
    cmd = "powershell -NoProfile -WindowStyle Hidden -Command ""$s='" & Replace(tmp, "'", "''") & _
          "';$d='" & Replace(target, "'", "''") & _
          "';for($i=0;$i -lt 43200;$i++){try{Move-Item -LiteralPath $s -Destination $d -Force -ErrorAction Stop;break}" & _
          "catch{Start-Sleep -Seconds 2}}"""
    CreateObject("WScript.Shell").Run cmd, 0, False
End Sub

' Giá trị chuỗi của khóa key trong JSON (đủ cho tag_name)
Private Function JsonStr(ByVal json As String, ByVal key As String, Optional ByVal start As Long = 1) As String
    Dim p As Long, q As Long
    p = InStr(start, json, """" & key & """")
    If p = 0 Then Exit Function
    p = InStr(p + Len(key) + 2, json, """")
    If p = 0 Then Exit Function
    q = InStr(p + 1, json, """")
    If q > p Then JsonStr = Mid$(json, p + 1, q - p - 1)
End Function

' Link tải file .xlam đầu tiên trong danh sách assets
Private Function XlamUrl(ByVal json As String) As String
    Dim p As Long, u As String
    p = InStr(json, """browser_download_url""")
    Do While p > 0
        u = JsonStr(json, "browser_download_url", p)
        If LCase$(Right$(u, 5)) = ".xlam" Then XlamUrl = u: Exit Function
        p = InStr(p + 1, json, """browser_download_url""")
    Loop
End Function

' So sánh "v1.2.3" với "1.2.10": >0 nếu a mới hơn b
Private Function CompareVer(ByVal a As String, ByVal b As String) As Long
    Dim x() As String, y() As String, i As Long, va As Long, vb As Long
    x = Split(Replace(LCase$(a), "v", ""), ".")
    y = Split(Replace(LCase$(b), "v", ""), ".")
    For i = 0 To 2
        va = 0: vb = 0
        If i <= UBound(x) Then va = Val(x(i))
        If i <= UBound(y) Then vb = Val(y(i))
        If va <> vb Then CompareVer = Sgn(va - vb): Exit Function
    Next
End Function
