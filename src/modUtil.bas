Option Explicit

' Tiện ích chung: chuỗi Unicode, hộp thoại Unicode, tìm sheet/name, dòng cuối...

Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, ByVal uType As Long) As Long

' Chế độ kiểm thử tự động: không hiện hộp thoại, ghi lại nội dung
Public gSilent As Boolean
Public gAnswer As Long
Public gLog As String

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
        MessageBoxW Application.hWnd, StrPtr(text), StrPtr(AppTitle()), icon
    End If
End Sub

Public Function Ask(ByVal text As String, Optional ByVal buttons As Long = vbYesNo) As Long
    If gSilent Then
        gLog = gLog & "[?] " & text & vbLf
        Ask = gAnswer
    Else
        Ask = MessageBoxW(Application.hWnd, StrPtr(text), StrPtr(AppTitle()), buttons Or vbQuestion)
    End If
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
