Option Explicit

' Tạo form Bảng tổng hợp giá dự thầu (giống sheet "Bảng giá" mẫu)
' Cột: A Số TT | B Mô tả | C Yêu cầu KT | D Khối lượng | E ĐVT | F Đơn giá dự thầu | G Thành tiền
' Tiêu đề cột ở dòng 5, dữ liệu bắt đầu từ dòng 6.

Public Const BG_FIRST As Long = 6
Private Const BG_TEMPLATE_ROWS As Long = 50

Public Sub CreateBangGia()
    Dim wb As Workbook, ws As Worksheet, ans As Long
    ans = Ask("Tạo Bảng tổng hợp giá dự thầu ở đâu?\n\n" & _
              "-  Sheet mới: thêm sheet ""Bảng giá"" vào workbook.\n" & _
              "-  Sheet hiện tại: tạo bảng tại ô A1 của sheet đang mở.", vbYesNoCancel, "Sheet mới|Sheet hiện tại|Hủy")
    If ans = vbCancel Then Exit Sub
    If ActiveWorkbook Is Nothing Then Workbooks.Add
    Set wb = ActiveWorkbook
    If ans = vbYes Then
        Set ws = wb.Worksheets.Add(After:=wb.ActiveSheet)
        ws.Name = UniqueSheetName(wb, "Bảng giá")
    Else
        If Not TypeOf wb.ActiveSheet Is Worksheet Then Msg "Sheet hiện tại không phải bảng tính.", vbExclamation: Exit Sub
        Set ws = wb.ActiveSheet
        If Application.WorksheetFunction.CountA(ws.Range("A1:G5")) > 0 Then
            If Ask("Vùng A1:G5 của sheet '" & ws.Name & "' đang có dữ liệu và sẽ bị ghi đè tiêu đề. Tiếp tục?", vbYesNo, "Ghi đè|Hủy") <> vbYes Then Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    FormatBangGia ws
    SetNameRange wb, "GDT_BangGia", ws.Range("A5")
    Application.ScreenUpdating = True
    ws.Activate
    ws.Range("A6").Select

    Msg "Đã tạo Bảng giá trên sheet '" & ws.Name & "'.\n\n" & _
        "Nhập từ dòng 6: Số TT, Mô tả công việc, Đơn vị tính, Khối lượng.\n" & _
        "-  Dòng HẠNG MỤC: Số TT không có dấu chấm (1, 2, A, I...) và để trống khối lượng.\n" & _
        "-  Dòng công tác: Số TT dạng 1.1, 1.2... và có khối lượng.\n" & _
        "-  Dòng diễn giải: để trống khối lượng.\n\n" & _
        "Nhập xong bấm 'Phân tích đơn giá'."
End Sub

Private Sub FormatBangGia(ByVal ws As Worksheet)
    Dim last As Long
    last = BG_FIRST + BG_TEMPLATE_ROWS - 1
    With ws
        .Range("A1:G" & last).Font.Name = "Times New Roman"
        .Range("A1:G" & last).Font.Size = 12

        .Range("A1:G1").Merge
        .Range("A1").Value = "BẢNG TỔNG HỢP GIÁ DỰ THẦU"
        With .Range("A1")
            .Font.Size = 16: .Font.Bold = True
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        .Range("A2").Value = "DỰ ÁN: "
        .Range("A3").Value = "CÔNG TRÌNH: "
        With .Range("A2:G3")
            .HorizontalAlignment = xlCenterAcrossSelection
            .VerticalAlignment = xlCenter
            .Font.Size = 13: .Font.Bold = True
        End With

        .Range("A5:G5").Value = Array("Số TT", "Mô tả công việc mời thầu", "Yêu cầu kỹ thuật/Chỉ dẫn kỹ thuật", _
                                      "Khối lượng mời thầu", "Đơn vị tính", "Đơn giá dự thầu", "Thành tiền")
        With .Range("A5:G5")
            .Font.Bold = True
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        .Rows(5).RowHeight = 47.25

        With .Range("A" & BG_FIRST & ":G" & last)
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        .Range("A" & BG_FIRST & ":A" & last).NumberFormat = "@"
        .Range("A" & BG_FIRST & ":A" & last).HorizontalAlignment = xlCenter
        .Range("E" & BG_FIRST & ":E" & last).HorizontalAlignment = xlCenter
        .Range("D" & BG_FIRST & ":D" & last).NumberFormat = NF_KL
        .Range("F" & BG_FIRST & ":G" & last).NumberFormat = NF_TIEN
        SetBorders .Range("A5:G" & last)

        .Columns("A").ColumnWidth = 6.1
        .Columns("B").ColumnWidth = 39.8
        .Columns("C").ColumnWidth = 15.9
        .Columns("D").ColumnWidth = 11.9
        .Columns("E").ColumnWidth = 13.4
        .Columns("F").ColumnWidth = 16.9
        .Columns("G").ColumnWidth = 21
    End With
    On Error Resume Next
    ws.PageSetup.PrintTitleRows = "$5:$5"
    On Error GoTo 0
    FreezeAt ws, "A6"
End Sub

' Cố định dòng/cột phía trên và bên trái ô addr
Public Sub FreezeAt(ByVal ws As Worksheet, ByVal addr As String)
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    Application.Goto ws.Range("A1"), True
    ws.Range(addr).Select
    ActiveWindow.FreezePanes = True
End Sub

' 0 = dòng diễn giải/trống, 1 = dòng hạng mục (tính SUBTOTAL), 2 = dòng công tác (có khối lượng)
Public Function RowKind(ByVal stt As Variant, ByVal kl As Variant) As Long
    Dim s As String
    If Not IsError(kl) And Not IsEmpty(kl) Then
        If VarType(kl) <> vbString And IsNumeric(kl) Then RowKind = 2: Exit Function
        If CellVal(kl) <> "" And IsNumeric(CellVal(kl)) Then RowKind = 2: Exit Function
    End If
    s = CellVal(stt)
    If s <> "" And InStr(s, ".") = 0 And InStr(s, ",") = 0 Then RowKind = 1
End Function

' Tìm dòng "Giá dự thầu" (dòng tổng) của Bảng giá; 0 nếu chưa có
Public Function FindTotalRow(ByVal wb As Workbook, ByVal bg As Worksheet) As Long
    Dim r As Range, last As Long, i As Long, f As String
    Set r = NameRange(wb, "GDT_TongBG")
    If Not r Is Nothing Then
        If r.Worksheet.Name = bg.Name Then FindTotalRow = r.Row: Exit Function
    End If
    ' File làm tay: dòng có cột A trống và G = SUBTOTAL(9,G6:...)
    last = bg.Cells(bg.Rows.Count, 7).End(xlUp).Row
    For i = last To BG_FIRST Step -1
        f = UCase$(Replace(bg.Cells(i, 7).Formula, " ", ""))
        If Left$(f, 15) = "=SUBTOTAL(9,G6:" And CellVal(bg.Cells(i, 1).Value) = "" Then FindTotalRow = i: Exit Function
    Next
End Function

' Ghi công thức Đơn giá (VLOOKUP sang Phân tích), Thành tiền, SUBTOTAL hạng mục và dòng tổng
Public Sub UpdateBangGia(ByVal wb As Workbook, ByVal bg As Worksheet, ByVal pt As Worksheet, ByVal cfg As Variant, _
                         ByVal src As Variant, ByVal lastBG As Long, ByVal tRow As Long, ByVal ptLast As Long)
    Dim m As Long, i As Long, h As Long, e As Long, r As Long, fg As Variant, kinds() As Long, rngRef As String
    m = lastBG - BG_FIRST + 1
    ReDim fg(1 To m, 1 To 2)
    ReDim kinds(1 To m)
    rngRef = SheetRef(pt) & "!$A$" & PT_FIRST & ":$" & ColL(UBound(cfg, 1)) & "$" & ptLast

    For i = 1 To m
        r = BG_FIRST + i - 1
        kinds(i) = RowKind(src(i, 1), src(i, 4))
        If kinds(i) = 2 Then
            fg(i, 1) = "=VLOOKUP(A" & r & "," & rngRef & "," & DGIndex(cfg) & ",0)"
            fg(i, 2) = "=D" & r & "*F" & r
        End If
    Next
    For i = 1 To m
        If kinds(i) = 1 Then
            e = m
            For h = i + 1 To m
                If kinds(h) = 1 Then e = h - 1: Exit For
            Next
            If e > i Then fg(i, 2) = "=SUBTOTAL(9,G" & (BG_FIRST + i) & ":G" & (BG_FIRST + e - 1) & ")"
        End If
    Next
    bg.Range(bg.Cells(BG_FIRST, 6), bg.Cells(lastBG, 7)).Formula = fg

    ' Định dạng vùng dữ liệu
    With bg.Range(bg.Cells(BG_FIRST, 1), bg.Cells(lastBG, 7))
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    bg.Range(bg.Cells(BG_FIRST, 4), bg.Cells(lastBG, 4)).NumberFormat = NF_KL
    bg.Range(bg.Cells(BG_FIRST, 6), bg.Cells(lastBG, 7)).NumberFormat = NF_TIEN
    SetBorders bg.Range(bg.Cells(BG_FIRST, 1), bg.Cells(lastBG, 7))
    For i = 1 To m
        If kinds(i) = 1 Then bg.Range(bg.Cells(BG_FIRST + i - 1, 1), bg.Cells(BG_FIRST + i - 1, 7)).Font.Bold = True
    Next

    ' Dòng tổng
    If tRow = 0 Then tRow = lastBG + 1
    With bg
        If CellVal(.Cells(tRow, 2).Value) = "" Then
            .Cells(tRow, 2).Value = "Giá dự thầu\n(Kết quả chuyển sang đơn dự thầu)"
        End If
        .Range(.Cells(tRow, 2), .Cells(tRow, 6)).Merge
        .Cells(tRow, 7).Formula = "=SUBTOTAL(9,G" & BG_FIRST & ":G" & (tRow - 1) & ")"
        .Cells(tRow, 7).NumberFormat = NF_TIEN
        With .Range(.Cells(tRow, 1), .Cells(tRow, 7))
            .Font.Name = "Times New Roman"
            .Font.Size = 12
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        .Cells(tRow, 7).HorizontalAlignment = xlRight
        SetBorders .Range(.Cells(tRow, 1), .Cells(tRow, 7))
    End With
    SetNameRange wb, "GDT_TongBG", bg.Cells(tRow, 1)
End Sub
