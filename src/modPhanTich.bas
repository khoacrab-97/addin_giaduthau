Option Explicit

' Tạo / cập nhật (Refresh) sheet Phân tích đơn giá từ sheet Bảng giá.
' Khi cập nhật: giữ lại giá trị nhập (VL, NC, MTC...) và các công thức sửa tay riêng từng dòng,
' khớp theo Số TT (dòng không có Số TT thì khớp theo Mô tả).

Private Const SEP As String = "|"

Public Function FindBangGia(ByVal wb As Workbook) As Worksheet
    Dim r As Range
    Set r = NameRange(wb, "GDT_BangGia")
    If Not r Is Nothing Then Set FindBangGia = r.Worksheet: Exit Function
    Set FindBangGia = SheetByName(wb, "Bảng giá")
    If FindBangGia Is Nothing And TypeOf wb.ActiveSheet Is Worksheet Then
        If CellVal(wb.ActiveSheet.Range("A5").Value) = "Số TT" Then Set FindBangGia = wb.ActiveSheet
    End If
End Function

Public Function FindPhanTich(ByVal wb As Workbook) As Worksheet
    Dim r As Range
    Set r = NameRange(wb, "GDT_PhanTich")
    If Not r Is Nothing Then Set FindPhanTich = r.Worksheet: Exit Function
    Set FindPhanTich = SheetByName(wb, "Phân tích")
End Function

Public Sub RunPhanTich(ByVal isRefresh As Boolean, Optional ByVal fromSettings As Boolean = False)
    Dim wb As Workbook, bg As Worksheet, pt As Worksheet, cfg As Variant, er As String, rep As String
    Dim calc As Long, d As String

    If ActiveWorkbook Is Nothing Then Msg "Chưa có workbook nào đang mở.", vbExclamation: Exit Sub
    Set wb = ActiveWorkbook
    Set bg = FindBangGia(wb)
    If bg Is Nothing Then
        Msg "Không tìm thấy sheet Bảng giá. Hãy bấm 'Tạo Bảng giá' trước.", vbExclamation
        Exit Sub
    End If
    cfg = LoadConfig(wb)
    er = ValidateConfig(cfg)
    If er <> "" Then Msg "Thiết lập chưa hợp lệ, hãy mở 'Thiết lập' để sửa:\n" & er, vbExclamation: Exit Sub

    Set pt = FindPhanTich(wb)
    If Not pt Is Nothing And Not isRefresh And Not fromSettings Then
        If Ask("Sheet '" & pt.Name & "' đã tồn tại.\n" & _
               "Cập nhật lại theo Bảng giá? (giữ nguyên VL, NC, MTC đã nhập)", vbYesNo, "Cập nhật|Hủy") <> vbYes Then Exit Sub
    End If

    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo EH
    rep = BuildAll(wb, bg, pt, cfg, Not fromSettings)
    Application.Calculation = calc
    Application.ScreenUpdating = True
    Msg rep
    Exit Sub
EH:
    d = Err.Description
    Application.Calculation = calc
    Application.ScreenUpdating = True
    Msg "Lỗi: " & d, vbCritical
End Sub

Private Function BuildAll(ByVal wb As Workbook, ByVal bg As Worksheet, ByVal pt As Worksheet, ByVal cfg As Variant, _
                          ByVal doSync As Boolean) As String
    Dim nCol As Long, existed As Boolean, oldCodes As Variant, saved As Object
    Dim tRow As Long, lastBG As Long, src As Variant, m As Long, n As Long, i As Long, k As Long, j As Long
    Dim rIdx() As Long, keys() As String, kinds() As Long, lastR As Long, code As String, key As String
    Dim col As Range, arr As Variant, er As String, v As Variant
    Dim nKept As Long, nOvr As Long, newItems As String, nNew As Long, nItem As Long
    Dim newKeys As Object, gone As Object, cnt As Object, dups As String, rep As String

    nCol = UBound(cfg, 1)
    existed = Not pt Is Nothing
    Set saved = CreateObject("Scripting.Dictionary")

    ' 1. Ghi nhớ dữ liệu cũ của sheet Phân tích
    If existed Then
        oldCodes = GetLayout(wb)
        If IsEmpty(oldCodes) Then oldCodes = CodesOf(cfg)
        If doSync Then SyncCoef pt, oldCodes, cfg
        CollectOld pt, oldCodes, cfg, saved
    End If

    ' 2. Đọc Bảng giá
    tRow = FindTotalRow(wb, bg)
    lastBG = LastRowIn(bg, 1, 5, BG_FIRST)
    If tRow > 0 Then
        If lastBG > tRow Then
            ' có dữ liệu thêm bên dưới dòng tổng cũ -> xóa dòng tổng, tạo lại ở cuối
            bg.Rows(tRow).Delete
            tRow = 0
            lastBG = LastRowIn(bg, 1, 5, BG_FIRST)
        Else
            lastBG = LastRowIn(bg, 1, 5, BG_FIRST, tRow - 1)
        End If
    End If
    If lastBG < BG_FIRST Then Err.Raise vbObjectError + 1, , "Bảng giá chưa có dữ liệu (bắt đầu từ dòng " & BG_FIRST & ")."
    src = bg.Range(bg.Cells(BG_FIRST, 1), bg.Cells(lastBG, 5)).Value
    m = lastBG - BG_FIRST + 1
    ReDim rIdx(1 To m)
    For i = 1 To m
        If CellVal(src(i, 1)) <> "" Or CellVal(src(i, 2)) <> "" Then n = n + 1: rIdx(n) = i
    Next
    If n = 0 Then Err.Raise vbObjectError + 1, , "Bảng giá chưa có dữ liệu (bắt đầu từ dòng " & BG_FIRST & ")."

    ReDim keys(1 To n)
    ReDim kinds(1 To n)
    Set newKeys = CreateObject("Scripting.Dictionary")
    Set cnt = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        keys(i) = RowKey(src(rIdx(i), 1), src(rIdx(i), 2))
        kinds(i) = RowKind(src(rIdx(i), 1), src(rIdx(i), 4))
        newKeys(keys(i)) = 1
        If kinds(i) = 2 Then
            nItem = nItem + 1
            cnt(keys(i)) = cnt(keys(i)) + 1
            If cnt(keys(i)) = 2 Then dups = dups & " " & CellVal(src(rIdx(i), 1))
        End If
    Next

    ' 3. Tạo / làm sạch sheet Phân tích
    If Not existed Then
        Set pt = wb.Worksheets.Add(After:=bg)
        pt.Name = UniqueSheetName(wb, "Phân tích")
    End If
    SetNameRange wb, "GDT_BangGia", bg.Range("A5")
    SetNameRange wb, "GDT_PhanTich", pt.Range("A6")
    pt.Cells.Clear
    lastR = PT_FIRST + n - 1

    pt.Range("A1").Value = "BẢNG PHÂN TÍCH ĐƠN GIÁ"
    pt.Range("A2").Formula = "=" & SheetRef(bg) & "!A2"
    pt.Range("A3").Formula = "=" & SheetRef(bg) & "!A3"

    ' 4. Dữ liệu từng cột
    For k = 1 To nCol
        code = cfg(k, F_MA)
        Set col = pt.Range(pt.Cells(PT_FIRST, k), pt.Cells(lastR, k))
        col.NumberFormat = cfg(k, F_NF)
        ReDim arr(1 To n, 1 To 1)
        Select Case cfg(k, F_LOAI)
        Case "NGUON"
            j = Asc(cfg(k, F_CT)) - 64
            For i = 1 To n
                v = src(rIdx(i), j)
                If VarType(v) = vbString Then v = "'" & v   ' giữ nguyên dạng chữ (vd Số TT "1.10")
                arr(i, 1) = v
            Next
            col.Value = arr
        Case "NHAP"
            For i = 1 To n
                key = keys(i) & SEP & code
                If saved.Exists(key) Then arr(i, 1) = saved(key): nKept = nKept + 1
            Next
            col.Formula = arr
        Case "CT"
            er = ""
            col.Formula = ExpandTpl(cfg, k, cfg(k, F_CT), PT_FIRST, er)
            For i = 1 To n
                key = keys(i) & SEP & code
                If saved.Exists(key) Then col.Cells(i, 1).FormulaR1C1 = saved(key): nOvr = nOvr + 1
            Next
        End Select
        If HasHeSo(cfg, k) Then pt.Cells(5, k).Value = CDbl(cfg(k, F_HESO))
        If cfg(k, F_TONG) Then
            pt.Cells(5, k).Formula = "=SUBTOTAL(9," & ColL(k) & PT_FIRST & ":" & ColL(k) & lastR & ")"
            pt.Cells(5, k).NumberFormat = cfg(k, F_NF)
            pt.Cells(5, k).Font.Bold = True
            SetBorders pt.Cells(5, k)
        End If
        pt.Columns(k).ColumnWidth = cfg(k, F_W)
    Next

    ' 5. Tiêu đề cột (dòng 6-7)
    WriteHeaders pt, cfg

    ' 6. Định dạng
    FormatPhanTich pt, cfg, lastR

    ' 7. Lưu thiết lập + layout, cập nhật Bảng giá
    SaveConfig wb, cfg
    SaveLayout wb, cfg
    UpdateBangGia wb, bg, pt, cfg, src, lastBG, tRow, lastR
    FreezeAt pt, "E8"
    pt.Range("A8").Select

    ' 8. Báo cáo
    If existed Then
        For i = 1 To n
            If kinds(i) = 2 Then
                If Not HasInputs(saved, keys(i), cfg) Then
                    nNew = nNew + 1
                    If nNew <= 15 Then newItems = newItems & " " & CellVal(src(rIdx(i), 1))
                End If
            End If
        Next
        Set gone = CreateObject("Scripting.Dictionary")
        For Each v In saved.keys
            key = Left$(v, InStrRev(v, SEP) - 1)
            If Not newKeys.Exists(key) Then gone(key) = 1
        Next
        rep = "Đã cập nhật sheet '" & pt.Name & "': " & n & " dòng, " & nItem & " công tác.\n" & _
              "-  Giữ lại " & nKept & " ô dữ liệu nhập (VL, NC, MTC...)."
        If nOvr > 0 Then rep = rep & "\n-  Giữ lại " & nOvr & " công thức sửa riêng từng dòng."
        If nNew > 0 Then rep = rep & "\n-  " & nNew & " công tác mới / đổi Số TT cần nhập chi phí:" & newItems & IIf(nNew > 15, " ...", "")
        If gone.Count > 0 Then rep = rep & "\n-  " & gone.Count & " dòng cũ không còn trong Bảng giá (dữ liệu đã nhập của chúng bị bỏ)."
    Else
        rep = "Đã tạo sheet '" & pt.Name & "': " & n & " dòng, " & nItem & " công tác.\n\n" & _
              "Nhập chi phí Vật liệu, Nhân công, Máy thi công (các cột loại 'Nhập') cho từng công tác. " & _
              "Đơn giá dự thầu sẽ tự chuyển sang Bảng giá.\n" & _
              "Hệ số nằm ở dòng 5 (có thể sửa trực tiếp hoặc trong 'Thiết lập')."
    End If
    If dups <> "" Then rep = rep & "\n\nCẢNH BÁO: Số TT bị trùng (VLOOKUP chỉ lấy dòng đầu):" & dups
    BuildAll = rep
End Function

Private Function RowKey(ByVal stt As Variant, ByVal moTa As Variant) As String
    If CellVal(stt) <> "" Then
        RowKey = "S:" & CellVal(stt)
    ElseIf CellVal(moTa) <> "" Then
        RowKey = "M:" & CellVal(moTa)
    End If
End Function

Private Function HasInputs(ByVal saved As Object, ByVal key As String, ByVal cfg As Variant) As Boolean
    Dim k As Long
    For k = 1 To UBound(cfg, 1)
        If cfg(k, F_LOAI) = "NHAP" Then
            If saved.Exists(key & SEP & cfg(k, F_MA)) Then HasInputs = True: Exit Function
        End If
    Next
End Function

' Lưu giá trị cột NHAP và công thức sửa tay (khác công thức chung của cột) theo khóa dòng
Private Sub CollectOld(ByVal pt As Worksheet, ByVal oldCodes As Variant, ByVal cfg As Variant, ByVal saved As Object)
    Dim lastR As Long, nR As Long, i As Long, j As Long, k As Long, ab As Variant, keys() As String
    Dim rng As Range, f As Variant, v As Variant, key As String, code As String
    Dim cnt As Object, best As String, bestN As Long, s As Variant

    lastR = LastRowIn(pt, 1, 2, PT_FIRST)
    If lastR < PT_FIRST Then Exit Sub
    nR = lastR - PT_FIRST + 1
    ab = To2D(pt.Range(pt.Cells(PT_FIRST, 1), pt.Cells(lastR, 2)).Value)
    ReDim keys(1 To nR)
    For i = 1 To nR
        keys(i) = RowKey(ab(i, 1), ab(i, 2))
    Next

    For j = 0 To UBound(oldCodes)
        k = CfgIndex(cfg, CStr(oldCodes(j)))
        If k > 0 Then
            code = cfg(k, F_MA)
            Set rng = pt.Range(pt.Cells(PT_FIRST, j + 1), pt.Cells(lastR, j + 1))
            If cfg(k, F_LOAI) = "NHAP" Then
                f = To2D(rng.Formula)
                v = To2D(rng.Value2)
                For i = 1 To nR
                    key = keys(i) & SEP & code
                    If keys(i) <> "" And Not saved.Exists(key) Then
                        If Left$(f(i, 1), 1) = "=" Then
                            saved(key) = f(i, 1)
                        ElseIf Not IsEmpty(v(i, 1)) And Not IsError(v(i, 1)) Then
                            saved(key) = v(i, 1)
                        End If
                    End If
                Next
            ElseIf cfg(k, F_LOAI) = "CT" Then
                f = To2D(rng.FormulaR1C1)
                Set cnt = CreateObject("Scripting.Dictionary")
                For i = 1 To nR
                    If f(i, 1) <> "" Then cnt(f(i, 1)) = cnt(f(i, 1)) + 1
                Next
                best = "": bestN = 0
                For Each s In cnt.keys
                    If cnt(s) > bestN Then bestN = cnt(s): best = s
                Next
                For i = 1 To nR
                    key = keys(i) & SEP & code
                    If keys(i) <> "" And f(i, 1) <> "" And f(i, 1) <> best And Not saved.Exists(key) Then saved(key) = f(i, 1)
                Next
            End If
        End If
    Next
End Sub

Private Sub WriteHeaders(ByVal pt As Worksheet, ByVal cfg As Variant)
    Dim nCol As Long, k As Long, k2 As Long, j As Long, g As String
    nCol = UBound(cfg, 1)
    k = 1
    Do While k <= nCol
        g = cfg(k, F_NHOM)
        k2 = k
        If g = "" Then
            WriteHeaderCell pt.Cells(6, k), cfg, k
            pt.Range(pt.Cells(6, k), pt.Cells(7, k)).Merge
        Else
            Do While k2 < nCol
                If cfg(k2 + 1, F_NHOM) <> g Then Exit Do
                k2 = k2 + 1
            Loop
            pt.Cells(6, k).Value = GroupText(g)
            If k2 > k Then pt.Range(pt.Cells(6, k), pt.Cells(6, k2)).Merge
            For j = k To k2
                WriteHeaderCell pt.Cells(7, j), cfg, j
            Next
        End If
        k = k2 + 1
    Loop
End Sub

' Tiêu đề có {HS} -> công thức hiển thị hệ số hiện tại, vd ="Chi phí chung...C=T*"&L5&"%"
Private Sub WriteHeaderCell(ByVal c As Range, ByVal cfg As Variant, ByVal k As Long)
    Dim t As String, parts() As String, f As String, p As Long
    t = cfg(k, F_TIEUDE)
    If InStr(1, t, "{HS}", vbTextCompare) > 0 And HasHeSo(cfg, k) Then
        parts = Split(Replace(t, "{HS}", "{HS}", , , vbTextCompare), "{HS}")
        f = "="
        For p = 0 To UBound(parts)
            If p > 0 Then f = f & "&" & ColL(k) & "5&"
            f = f & """" & Replace(parts(p), """", """""") & """"
        Next
        c.Formula = f
    Else
        c.Value = "'" & t
    End If
End Sub

Private Sub FormatPhanTich(ByVal pt As Worksheet, ByVal cfg As Variant, ByVal lastR As Long)
    Dim nCol As Long, k As Long
    nCol = UBound(cfg, 1)
    With pt.Range(pt.Cells(1, 1), pt.Cells(lastR, nCol))
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .VerticalAlignment = xlCenter
    End With
    With pt.Range("A1")
        .Font.Size = 16
        .Font.Bold = True
    End With
    pt.Range(pt.Cells(1, 1), pt.Cells(3, nCol)).HorizontalAlignment = xlCenterAcrossSelection
    With pt.Range("A2:A3")
        .Font.Size = 13
        .Font.Bold = True
    End With
    pt.Range(pt.Cells(5, 1), pt.Cells(5, nCol)).HorizontalAlignment = xlCenter
    With pt.Range(pt.Cells(6, 1), pt.Cells(7, nCol))
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    pt.Rows(6).RowHeight = 30
    pt.Rows(7).RowHeight = 80
    With pt.Range(pt.Cells(PT_FIRST, 1), pt.Cells(lastR, nCol))
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    k = CfgIndex(cfg, "MOTA")
    If k > 0 Then pt.Range(pt.Cells(PT_FIRST, k), pt.Cells(lastR, k)).HorizontalAlignment = xlLeft
    SetBorders pt.Range(pt.Cells(6, 1), pt.Cells(lastR, nCol))
    pt.Range(pt.Cells(PT_FIRST, 1), pt.Cells(lastR, nCol)).Rows.AutoFit
End Sub
