Option Explicit

' Cập nhật add-in từ GitHub Releases.
' Phát hành bản mới: tăng GDT_VERSION, build, tạo Release có tag "v" & GDT_VERSION (vd v1.1.0)
' và đính kèm file GiaDuThau.xlam.
'
' Cách cập nhật (không chạy chương trình/PowerShell bên ngoài):
'   1. Tải bản mới về cùng thư mục với add-in, tên theo phiên bản: GiaDuThau_<phiên bản>.xlam
'      (Excel đang khóa file cũ nên không ghi đè được, và Excel không mở được 2 file trùng tên).
'   2. Bật bản mới bằng chính Excel: AddIns.Add + Installed = True.
'   3. Bản mới vừa mở (Workbook_Open -> GDT_DonBanCu) tắt và xóa các bản GiaDuThau*.xlam cũ hơn.

Public Const GDT_VERSION As String = "1.2.1"
Private Const REPO As String = "khoacrab-97/addin_giaduthau"

Public Function GDT_PhienBan() As String
    GDT_PhienBan = GDT_VERSION
End Function

Public Sub CheckUpdate()
    Dim h As Object, json As String, tag As String, url As String, path As String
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
    path = DownloadTo(url, tag)
    Msg "Đã tải bản " & tag & ".\n\nBản mới sẽ được bật ngay sau khi đóng thông báo này " & _
        "(tab ""Giá dự thầu"" được nạp lại, không cần khởi động lại Excel)."
    ActivateAddin path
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

' Tải file .xlam về cạnh add-in đang dùng, tên GiaDuThau_<phiên bản>.xlam; trả về đường dẫn file
Private Function DownloadTo(ByVal url As String, ByVal tag As String) As String
    Dim h As Object, st As Object, b As Variant, target As String
    Set h = HttpGet(url)
    If h.Status <> 200 Then Err.Raise vbObjectError + 3, , "Tải file thất bại (mã " & h.Status & ")"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write h.ResponseBody
    st.Position = 0
    b = st.Read(2)
    If st.Size < 10000 Or b(0) <> 80 Or b(1) <> 75 Then Err.Raise vbObjectError + 4, , "File tải về không phải add-in hợp lệ"
    target = ThisWorkbook.Path & Application.PathSeparator & "GiaDuThau_" & Replace(LCase$(tag), "v", "") & ".xlam"
    st.SaveToFile target, 2
    st.Close
    DownloadTo = target
End Function

' Bật add-in như tick trong File > Options > Add-ins (Excel tự ghi nhớ khi đóng)
Private Sub ActivateAddin(ByVal path As String)
    Dim tmp As Workbook, ai As AddIn
    On Error GoTo EH
    If Workbooks.Count = 0 Then Set tmp = Workbooks.Add          ' AddIns.Add cần có workbook đang mở
    Set ai = Application.AddIns.Add(path, False)
    ai.Installed = True
    If Not tmp Is Nothing Then tmp.Close False
    Exit Sub
EH:
    If Not tmp Is Nothing Then tmp.Close False
    Msg "Đã tải bản mới vào:\n" & path & "\n\nnhưng chưa bật được (" & Err.Description & ").\n" & _
        "Hãy bật thủ công: File > Options > Add-ins > Go... > tick bản GiaDuThau mới.", vbExclamation
End Sub

' Gọi (qua OnTime) mỗi khi add-in được mở: nếu đây là add-in đã cài, tắt và xóa các bản
' GiaDuThau*.xlam khác đang mở có phiên bản cũ hơn. Hai bản cùng phiên bản thì giữ một bản.
Public Sub GDT_DonBanCu()
    Dim ai As Object, installed As Boolean
    On Error GoTo Done
    For Each ai In Application.AddIns
        If StrComp(ai.FullName, ThisWorkbook.FullName, vbTextCompare) = 0 Then installed = ai.Installed
    Next
    If Not installed Then Exit Sub
    For Each ai In Application.AddIns
        If IsOlderCopy(ai) Then
            ai.Installed = False
            If StrComp(ai.Path, ThisWorkbook.Path, vbTextCompare) = 0 Then TryKill ai.FullName
        End If
    Next
Done:
End Sub

Private Function IsOlderCopy(ByVal ai As Object) As Boolean
    Dim nm As String, v As String, c As Long, wb As Workbook
    On Error GoTo Done
    nm = ai.Name
    If Not (LCase$(nm) Like "giaduthau*.xlam") Then Exit Function
    If StrComp(ai.FullName, ThisWorkbook.FullName, vbTextCompare) = 0 Then Exit Function
    If Not ai.Installed Then Exit Function
    Set wb = Workbooks(nm)                          ' chỉ xét bản đang mở
    If StrComp(wb.FullName, ai.FullName, vbTextCompare) <> 0 Then Exit Function
    v = "0"                                         ' bản 1.2.0 trở về trước chưa có GDT_PhienBan
    On Error Resume Next
    v = Application.Run("'" & nm & "'!GDT_PhienBan")
    On Error GoTo Done
    c = CompareVer(v, GDT_VERSION)
    IsOlderCopy = c < 0 Or (c = 0 And StrComp(ai.FullName, ThisWorkbook.FullName, vbTextCompare) < 0)
Done:
End Function

Private Sub TryKill(ByVal f As String)
    On Error Resume Next
    Kill f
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
