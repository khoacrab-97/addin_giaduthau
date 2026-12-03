Option Explicit

' Tiện ích chung: chuỗi Unicode, hộp thoại Unicode, tìm sheet/name, dòng cuối...

Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

' Màu theo loại thông báo (BGR)
Public Const CLR_INFO As Long = &H467321     ' xanh lá
Public Const CLR_ASK As Long = &HD47800      ' xanh dương
Public Const CLR_WARN As Long = &H1A8CE8     ' cam
Public Const CLR_ERR As Long = &H1C2BC4      ' đỏ

' Chế độ kiểm thử tự động: không hiện hộp thoại, ghi lại nội dung
Public gSilent As Boolean
Public gAnswer As Long
Public gLog As String

Public gHover As Object     ' nút phẳng đang được rê chuột (clsFlatBtn)

' Giải mã \uXXXX và \n (mã VBA chỉ lưu ký tự ANSI nên tiếng Việt được mã hóa khi build)
Public Function U(ByVal s As String) As String
    Dim i As Long, r As String, c As String, nx As String
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" And i < Len(s) Then
            nx = Mid$(s, i + 1, 1)
            If nx = "u" Then
                r = r & ChrW(CLng("&H" & Mid$(s, i + 2, 4)))
                i = i + 6
            ElseIf nx = "n" Then
                r = r & vbLf
                i = i + 2
            Else
                r = r & c
                i = i + 1
            End If
        Else
            r = r & c
            i = i + 1
        End If
    Loop
    U = r
End Function

Public Function AppTitle() As String
    AppTitle = "Giá dự thầu"
End Function

Public Sub Msg(ByVal text As String, Optional ByVal icon As Long = vbInformation)
    If gSilent Then
        gLog = gLog & text & vbLf
    Else
        ShowDialog text, icon, vbOKOnly, ""
    End If
End Sub

' captions: chữ trên các nút, cách nhau bằng "|" (vd "Sheet mới|Sheet hiện tại|Hủy"); trống = Có/Không/Hủy
Public Function Ask(ByVal text As String, Optional ByVal buttons As Long = vbYesNo, _
                    Optional ByVal captions As String = "") As Long
    If gSilent Then
        gLog = gLog & "[?] " & text & vbLf
        Ask = gAnswer
    Else
        Ask = ShowDialog(text, vbQuestion, buttons, captions)
    End If
End Function

Private Function ShowDialog(ByVal text As String, ByVal icon As Long, ByVal buttons As Long, _
                            ByVal captions As String) As Long
    Dim f As frmMsg
    Set f = New frmMsg
    f.Setup text, icon, buttons, captions
    f.Show
    ShowDialog = f.Result
    Unload f
End Function

' Đặt tiêu đề Unicode cho cửa sổ UserForm (thuộc tính Caption chỉ nhận ANSI)
Public Sub SetFormTitle(ByVal frm As Object, ByVal t As String)
    Dim h As LongPtr
    frm.Caption = "GDT_FRM_" & Format$(Timer * 100, "0")
    h = FindWindowW(StrPtr("ThunderDFrame"), StrPtr(frm.Caption))
    If h <> 0 Then
        DefWindowProcW h, &HC, 0, StrPtr(t)
    Else
        frm.Caption = "Gia du thau"
    End If
End Sub

' ---- nút phẳng (xem clsFlatBtn) ----
Public Function FlatButtons(ByVal frm As Object) As Collection
    Dim c As Object, b As clsFlatBtn, col As New Collection
    For Each c In frm.Controls
        If Right$(c.Name, 3) = "_bg" Then
            Set b = New clsFlatBtn
            b.Init frm, frm.Controls(Left$(c.Name, Len(c.Name) - 3))
            col.Add b
        End If
    Next
    Set FlatButtons = col
End Function

Public Sub SetHover(ByVal b As Object)
    If b Is gHover Then Exit Sub
    ClearHover
    Set gHover = b
    b.Hover True
End Sub

Public Sub ClearHover()
    On Error Resume Next        ' nút có thể thuộc form đã đóng
    If Not gHover Is Nothing Then gHover.Hover False
    Set gHover = Nothing
End Sub

Public Function Darken(ByVal c As Long) As Long
    Darken = RGB((c And &HFF&) * 0.88, ((c \ &H100&) And &HFF&) * 0.88, ((c \ &H10000) And &HFF&) * 0.88)
End Function

' Dùng cho kiểm thử tự động
Public Sub GDT_TestMode(ByVal bOn As Boolean, ByVal answer As Long)
    gSilent = bOn
    gAnswer = answer
    gLog = ""
End Sub

Public Function GDT_GetLog() As String
    GDT_GetLog = gLog
End Function

' Số cột -> chữ cột (1 -> A, 27 -> AA)
Public Function ColL(ByVal n As Long) As String
    Dim s As String, m As Long
    Do While n > 0
        m = (n - 1) Mod 26
        s = Chr$(65 + m) & s
        n = (n - m - 1) \ 26
    Loop
    ColL = s
End Function

' Giá trị ô -> chuỗi đã Trim ("" nếu rỗng hoặc lỗi)
Public Function CellVal(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        CellVal = ""
    Else
        CellVal = Trim$(CStr(v))
    End If
End Function

Public Function SheetByName(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetByName = wb.Worksheets(nm)
End Function

Public Function UniqueSheetName(ByVal wb As Workbook, ByVal base As String) As String
    Dim i As Long
    UniqueSheetName = base
    Do While Not SheetByName(wb, UniqueSheetName) Is Nothing
        i = i + 1
        UniqueSheetName = base & " (" & (i + 1) & ")"
    Loop
End Function

Public Function SheetRef(ByVal ws As Worksheet) As String
    SheetRef = "'" & Replace(ws.Name, "'", "''") & "'"
End Function

Public Function NameRange(ByVal wb As Workbook, ByVal nm As String) As Range
    On Error Resume Next
    Set NameRange = wb.Names(nm).RefersToRange
End Function

Public Sub SetNameRange(ByVal wb As Workbook, ByVal nm As String, ByVal rng As Range)
    On Error Resume Next
    wb.Names(nm).Delete
    On Error GoTo 0
    wb.Names.Add Name:=nm, RefersTo:="=" & SheetRef(rng.Worksheet) & "!" & rng.Address, Visible:=False
End Sub

' Dòng cuối có dữ liệu trong các cột c1..c2, tính từ minRow đến maxRow (0 = hết sheet)
Public Function LastRowIn(ByVal ws As Worksheet, ByVal c1 As Long, ByVal c2 As Long, _
                          ByVal minRow As Long, Optional ByVal maxRow As Long = 0) As Long
    Dim f As Range
    If maxRow = 0 Then maxRow = ws.Rows.Count
    LastRowIn = minRow - 1
    If maxRow < minRow Then Exit Function
    Set f = ws.Range(ws.Cells(minRow, c1), ws.Cells(maxRow, c2)).Find(What:="*", LookIn:=xlFormulas, _
            LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then LastRowIn = f.Row
End Function

Public Function To2D(ByVal v As Variant) As Variant
    Dim a(1 To 1, 1 To 1) As Variant
    If IsArray(v) Then
        To2D = v
    Else
        a(1, 1) = v
        To2D = a
    End If
End Function

' Đọc số chấp nhận cả dấu "," và "." thập phân
Public Function ParseNum(ByVal s As String, ByRef ok As Boolean) As Double
    s = Replace(Trim$(s), ",", ".")
    ok = (s <> "") And (s Like "*[0-9]*") And Not (s Like "*[!0-9.+-]*")
    If ok Then ParseNum = Val(s)
End Function

Public Sub SetBorders(ByVal rng As Range)
    Dim b As Variant
    On Error Resume Next
    For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With rng.Borders(b)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
    Next
End Sub
