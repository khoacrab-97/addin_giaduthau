Option Explicit

' Cấu hình cột của sheet Phân tích. Lưu trong sheet ẩn GDT_ThietLap của từng workbook.
' Mỗi dòng cấu hình = 1 cột của sheet Phân tích (theo thứ tự A, B, C...).
'
' Loại cột:
'   NGUON : lấy từ Bảng giá (Công thức/Nguồn = chữ cột của Bảng giá: A, B, C, D, E)
'   NHAP  : người dùng nhập (VL, NC, MTC...) - được giữ lại khi Refresh
'   CT    : công thức mẫu. {MA} = ô cùng dòng của cột có mã MA,
'           {HS} = hệ số của chính cột này (dòng 5), {HS:MA} = hệ số của cột MA

Public Const CFG_SHEET As String = "GDT_ThietLap"
Public Const NF_COUNT As Long = 10
Public Const F_MA As Long = 1, F_NHOM As Long = 2, F_TIEUDE As Long = 3, F_LOAI As Long = 4, F_CT As Long = 5
Public Const F_HESO As Long = 6, F_TONG As Long = 7, F_NF As Long = 8, F_W As Long = 9, F_DG As Long = 10
Public Const COL_LAYOUT As Long = 12
Public Const PT_FIRST As Long = 8
Public Const NF_KL As String = "_(* #,##0.000_);_(* \(#,##0.000\);_(* ""-""??_);_(@_)"
Public Const NF_TIEN As String = "_(* #,##0_);_(* \(#,##0\);_(* ""-""??_);_(@_)"

Public Function DefaultConfig() As Variant
    Dim c As Variant, i As Long
    ReDim c(1 To 25, 1 To NF_COUNT)
    AddCol c, i, "STT", "", "Số TT", "NGUON", "A", Empty, False, "General", 7.3, False
    AddCol c, i, "MOTA", "", "Mô tả công việc mời thầu\n(1)", "NGUON", "B", Empty, False, "General", 42.9, False
    AddCol c, i, "DVT", "", "Đơn vị tính (3)", "NGUON", "E", Empty, False, "General", 9, False
    AddCol c, i, "KL", "", "Khối lượng mời thầu (4)", "NGUON", "D", Empty, False, NF_KL, 11.9, False
    AddCol c, i, "VL", "Chi phí#1", "Vật liệu\n(VL)", "NHAP", "", Empty, False, NF_TIEN, 11.9, False
    AddCol c, i, "NC", "Chi phí#1", "Nhân công\n(NC)", "NHAP", "", Empty, False, NF_TIEN, 11.9, False
    AddCol c, i, "MTC", "Chi phí#1", "Máy thi công\n(MTC)", "NHAP", "", Empty, False, NF_TIEN, 11.9, False
    AddCol c, i, "VL1", "Chi phí#2", "Vật liệu\n(VL)", "CT", _
        "=IF({VL}>1000,ROUNDDOWN({VL},-3),ROUNDDOWN({VL},-2))", Empty, False, NF_TIEN, 12.4, False
    AddCol c, i, "NC1", "Chi phí#2", "Nhân công\n(NC)", "CT", _
        "=IF({NC}*{HS}>1000,ROUNDDOWN({NC}*{HS},-3),ROUNDDOWN({NC}*{HS},-2))", 1, False, NF_TIEN, 12.6, False
    AddCol c, i, "MTC1", "Chi phí#2", "Máy thi công\n(MTC)", "CT", _
        "=IF({MTC}*{HS}>1000,ROUNDDOWN({MTC}*{HS},-3),ROUNDDOWN({MTC}*{HS},-2))", 1, False, NF_TIEN, 12.7, False
    AddCol c, i, "T", "", "CP trực tiếp\n(T)\nT=VL+NC+MTC", "CT", "={VL1}+{NC1}+{MTC1}", Empty, False, NF_TIEN, 12.4, False
    AddCol c, i, "C", "", "Chi phí chung\n(C)\nC=T*{HS}%", "CT", "=ROUND({T}*{HS}%,0)", 5.5, False, NF_TIEN, 11.9, False
    AddCol c, i, "TT", "", "Chi phí không xác định được KL từ TK\n(TT)\nTT=T*{HS}%", "CT", _
        "=ROUND({T}*{HS}%,0)", 2, False, NF_TIEN, 13.7, False
    AddCol c, i, "GT", "", "CP gián tiếp\n(GT)\nGT=C+TT", "CT", "={C}+{TT}", Empty, False, NF_TIEN, 13, False
    AddCol c, i, "TL", "", "Thu nhập chịu thuế tính trước\n(TL)\nTL=(T+GT)*{HS}%", "CT", _
        "=ROUND(({T}+{GT})*{HS}%,0)", 5.5, False, NF_TIEN, 16.8, False
    AddCol c, i, "G", "", "Đơn giá xây dựng trước thuế\n(G)\nG=T+GT+TL", "CT", "={T}+{GT}+{TL}", Empty, False, NF_TIEN, 15.1, False
    AddCol c, i, "GTGT", "", "THUẾ GIÁ TRỊ GIA TĂNG\n(GTGT)\nGTGT=G*{HS}%", "CT", "=ROUND({G}*{HS}%,0)", 8, False, NF_TIEN, 14.9, False
    AddCol c, i, "GXD", "", "Đơn giá xây dựng sau thuế\n(Gxd)\nGxd=G+GTGT", "CT", "={GTGT}+{G}", Empty, False, NF_TIEN, 13.6, False
    AddCol c, i, "LT", "", "Chi phí nhà tạm để ở và điều hành TC\n(LT)\nLT=GXDST*{HS}%", "CT", _
        "=ROUND({GXD}*{HS}%,0)", 1.1, False, NF_TIEN, 13.3, False
    AddCol c, i, "TTIEN", "", "Thành tiền", "CT", "=ROUND({KL}*({GXD}+{LT}),0)", Empty, True, NF_TIEN, 16.7, False
    AddCol c, i, "GLT", "", "Đơn giá xây dựng trước thuế\n(G)\n(Làm tròn)", "CT", "=ROUNDDOWN({G},-3)", Empty, False, NF_TIEN, 13.6, False
    AddCol c, i, "LT2", "", "Chi phí nhà tạm để ở và điều hành TC\n(LT)\nLT=GXDST*{HS}%", "CT", _
        "=ROUND({GLT}*{HS}%,-3)", 1.1, False, NF_TIEN, 15.6, False
    AddCol c, i, "GTGT2", "", "THUẾ GIÁ TRỊ GIA TĂNG\n(GTGT)\nGTGT=G*{HS}%", "CT", "=({GLT}+{LT2})*{HS}%", 8, False, NF_TIEN, 14.9, False
    AddCol c, i, "GXD2", "", "Đơn giá xây dựng sau thuế\n(Gxd)\nGxd=G+GTGT", "CT", "={GTGT2}+{GLT}+{LT2}", Empty, False, NF_TIEN, 13.6, True
    AddCol c, i, "TTIEN2", "", "Thành tiền", "CT", "={KL}*{GXD2}", Empty, True, NF_TIEN, 19.3, False
    DefaultConfig = c
End Function

Private Sub AddCol(ByRef c As Variant, ByRef i As Long, ByVal ma As String, ByVal nhom As String, ByVal tieuDe As String, _
                   ByVal loai As String, ByVal ct As String, ByVal hs As Variant, ByVal tong As Boolean, _
                   ByVal nf As String, ByVal w As Double, ByVal dg As Boolean)
    i = i + 1
    c(i, F_MA) = ma: c(i, F_NHOM) = nhom: c(i, F_TIEUDE) = tieuDe: c(i, F_LOAI) = loai: c(i, F_CT) = ct
    c(i, F_HESO) = hs: c(i, F_TONG) = tong: c(i, F_NF) = nf: c(i, F_W) = w: c(i, F_DG) = dg
End Sub

Public Function ConfigSheet(ByVal wb As Workbook, ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet, cur As Object
    Set ws = SheetByName(wb, CFG_SHEET)
    If ws Is Nothing And create Then
        Set cur = wb.ActiveSheet
        Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = CFG_SHEET
        ws.Visible = xlSheetHidden
        If Not cur Is Nothing Then cur.Activate
    End If
    Set ConfigSheet = ws
End Function

Public Function LoadConfig(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, last As Long, v As Variant, i As Long, j As Variant
    Set ws = ConfigSheet(wb, False)
    If ws Is Nothing Then LoadConfig = DefaultConfig(): Exit Function
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < 2 Then LoadConfig = DefaultConfig(): Exit Function
    v = ws.Range(ws.Cells(2, 1), ws.Cells(last, NF_COUNT)).Value
    For i = 1 To UBound(v, 1)
        For Each j In Array(F_MA, F_NHOM, F_TIEUDE, F_LOAI, F_CT, F_NF)
            v(i, CLng(j)) = CellVal(v(i, CLng(j)))
        Next
        v(i, F_MA) = UCase$(v(i, F_MA))
        v(i, F_LOAI) = UCase$(v(i, F_LOAI))
        If v(i, F_LOAI) = "NGUON" Then v(i, F_CT) = UCase$(v(i, F_CT))
        If v(i, F_NF) = "" Then v(i, F_NF) = "General"
        If IsError(v(i, F_HESO)) Then v(i, F_HESO) = Empty
        If CellVal(v(i, F_HESO)) = "" Or Not IsNumeric(v(i, F_HESO)) Then v(i, F_HESO) = Empty Else v(i, F_HESO) = CDbl(v(i, F_HESO))
        v(i, F_TONG) = (v(i, F_TONG) = True)
        v(i, F_DG) = (v(i, F_DG) = True)
        If Not IsNumeric(v(i, F_W)) Or IsEmpty(v(i, F_W)) Then v(i, F_W) = 12
    Next
    LoadConfig = v
End Function

Public Sub SaveConfig(ByVal wb As Workbook, ByVal cfg As Variant)
    Dim ws As Worksheet, out As Variant, i As Long, j As Long, v As Variant
    Set ws = ConfigSheet(wb, True)
    ws.Range(ws.Columns(1), ws.Columns(NF_COUNT)).ClearContents
    ws.Range("A1").Resize(1, NF_COUNT).Value = Array("Mã", "Nhóm", "Tiêu đề", "Loại", "Công thức / Nguồn", _
        "Hệ số", "Tổng", "Định dạng số", "Độ rộng", "Đơn giá DT")
    ReDim out(1 To UBound(cfg, 1), 1 To NF_COUNT)
    For i = 1 To UBound(cfg, 1)
        For j = 1 To NF_COUNT
            v = cfg(i, j)
            If VarType(v) = vbString Then
                If v <> "" Then v = "'" & v
            End If
            out(i, j) = v
        Next
    Next
    ws.Range("A2").Resize(UBound(cfg, 1), NF_COUNT).Value = out
End Sub

' Danh sách mã cột của lần dựng sheet Phân tích gần nhất (để Refresh biết cột cũ nằm ở đâu)
Public Function GetLayout(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, last As Long, i As Long, a() As String
    Set ws = ConfigSheet(wb, False)
    If ws Is Nothing Then Exit Function
    last = ws.Cells(ws.Rows.Count, COL_LAYOUT).End(xlUp).Row
    If last < 2 Then Exit Function
    ReDim a(0 To last - 2)
    For i = 2 To last
        a(i - 2) = UCase$(CellVal(ws.Cells(i, COL_LAYOUT).Value))
    Next
    GetLayout = a
End Function

Public Sub SaveLayout(ByVal wb As Workbook, ByVal cfg As Variant)
    Dim ws As Worksheet, i As Long
    Set ws = ConfigSheet(wb, True)
    ws.Columns(COL_LAYOUT).ClearContents
    ws.Cells(1, COL_LAYOUT).Value = "Layout"
    For i = 1 To UBound(cfg, 1)
        ws.Cells(i + 1, COL_LAYOUT).Value = "'" & cfg(i, F_MA)
    Next
End Sub

Public Sub RenameLayoutCode(ByVal wb As Workbook, ByVal oldCode As String, ByVal newCode As String)
    Dim ws As Worksheet, last As Long, i As Long
    Set ws = ConfigSheet(wb, False)
    If ws Is Nothing Then Exit Sub
    last = ws.Cells(ws.Rows.Count, COL_LAYOUT).End(xlUp).Row
    For i = 2 To last
        If UCase$(CellVal(ws.Cells(i, COL_LAYOUT).Value)) = oldCode Then ws.Cells(i, COL_LAYOUT).Value = "'" & newCode
    Next
End Sub

Public Function CodesOf(ByVal cfg As Variant) As Variant
    Dim a() As String, i As Long
    ReDim a(0 To UBound(cfg, 1) - 1)
    For i = 1 To UBound(cfg, 1)
        a(i - 1) = cfg(i, F_MA)
    Next
    CodesOf = a
End Function

Public Function CfgIndex(ByVal cfg As Variant, ByVal code As String) As Long
    Dim i As Long
    code = UCase$(Trim$(code))
    For i = 1 To UBound(cfg, 1)
        If cfg(i, F_MA) = code Then CfgIndex = i: Exit Function
    Next
End Function

Public Function HasHeSo(ByVal cfg As Variant, ByVal k As Long) As Boolean
    HasHeSo = (CellVal(cfg(k, F_HESO)) <> "")
End Function

Public Function DGIndex(ByVal cfg As Variant) As Long
    Dim i As Long
    For i = 1 To UBound(cfg, 1)
        If cfg(i, F_DG) Then DGIndex = i: Exit Function
    Next
End Function

Public Function GroupText(ByVal g As String) As String
    If InStr(g, "#") > 0 Then GroupText = Left$(g, InStr(g, "#") - 1) Else GroupText = g
End Function

Public Function LoaiText(ByVal loai As String) As String
    Select Case loai
    Case "NGUON": LoaiText = "Nguồn Bảng giá"
    Case "NHAP": LoaiText = "Nhập"
    Case "CT": LoaiText = "Công thức"
    Case Else: LoaiText = loai
    End Select
End Function

Public Function ValidCode(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or s = "HS" Then Exit Function
    If Not (Left$(s, 1) Like "[A-Z]") Then Exit Function
    For i = 2 To Len(s)
        If Not (Mid$(s, i, 1) Like "[A-Z0-9_]") Then Exit Function
    Next
    ValidCode = True
End Function

' Dịch công thức mẫu sang công thức Excel cho dòng r. Lỗi trả về qua er.
Public Function ExpandTpl(ByVal cfg As Variant, ByVal k As Long, ByVal tpl As String, ByVal r As Long, _
                          ByRef er As String) As String
    Dim out As String, p As Long, q As Long, e As Long, tok As String, idx As Long
    p = 1
    Do
        q = InStr(p, tpl, "{")
        If q = 0 Then out = out & Mid$(tpl, p): Exit Do
        out = out & Mid$(tpl, p, q - p)
        e = InStr(q, tpl, "}")
        If e = 0 Then er = "thiếu dấu '}' trong công thức": Exit Function
        tok = UCase$(Trim$(Mid$(tpl, q + 1, e - q - 1)))
        If tok = "HS" Then
            If Not HasHeSo(cfg, k) Then er = "dùng {HS} nhưng cột này chưa có hệ số": Exit Function
            out = out & "$" & ColL(k) & "$5"
        ElseIf Left$(tok, 3) = "HS:" Then
            idx = CfgIndex(cfg, Mid$(tok, 4))
            If idx = 0 Then er = "không có cột mã '" & Mid$(tok, 4) & "'": Exit Function
            If Not HasHeSo(cfg, idx) Then er = "cột '" & Mid$(tok, 4) & "' chưa có hệ số": Exit Function
            out = out & "$" & ColL(idx) & "$5"
        Else
            idx = CfgIndex(cfg, tok)
            If idx = 0 Then er = "không có cột mã '" & tok & "'": Exit Function
            out = out & ColL(idx) & r
        End If
        p = e + 1
    Loop
    ExpandTpl = out
End Function

Public Function ValidateConfig(ByVal cfg As Variant) As String
    Dim n As Long, i As Long, er As String, e1 As String, ma As String, nDG As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    n = UBound(cfg, 1)
    For i = 1 To n
        ma = cfg(i, F_MA)
        If Not ValidCode(ma) Then er = er & "- Cột " & ColL(i) & ": mã '" & ma & _
            "' không hợp lệ (chỉ dùng A-Z, 0-9, _ ; bắt đầu bằng chữ; không dùng HS)\n"
        If d.Exists(ma) Then er = er & "- Mã '" & ma & "' bị trùng\n" Else d(ma) = i
        Select Case cfg(i, F_LOAI)
        Case "NGUON"
            If InStr("|A|B|C|D|E|", "|" & cfg(i, F_CT) & "|") = 0 Or cfg(i, F_CT) = "" Then _
                er = er & "- Cột " & ColL(i) & ": nguồn phải là cột A, B, C, D hoặc E của Bảng giá\n"
        Case "NHAP", "CT"
        Case Else
            er = er & "- Cột " & ColL(i) & ": loại cột không hợp lệ\n"
        End Select
        If HasHeSo(cfg, i) And cfg(i, F_TONG) Then er = er & "- Cột " & ColL(i) & _
            ": không thể vừa có hệ số vừa có dòng tổng (cùng nằm ở dòng 5)\n"
        If cfg(i, F_DG) Then
            nDG = nDG + 1
            If cfg(i, F_LOAI) = "NGUON" Then er = er & "- Cột Đơn giá dự thầu không được là cột nguồn\n"
        End If
    Next
    If er = "" Then
        For i = 1 To n
            If cfg(i, F_LOAI) = "CT" Then
                e1 = ""
                If Left$(cfg(i, F_CT), 1) <> "=" Then
                    e1 = "công thức phải bắt đầu bằng dấu ="
                Else
                    ExpandTpl cfg, i, cfg(i, F_CT), PT_FIRST, e1
                End If
                If e1 <> "" Then er = er & "- Cột " & ColL(i) & " (" & cfg(i, F_MA) & "): " & e1 & "\n"
            End If
        Next
    End If
    If cfg(1, F_MA) <> "STT" Or cfg(1, F_LOAI) <> "NGUON" Or cfg(1, F_CT) <> "A" Then _
        er = er & "- Cột đầu tiên phải là STT (nguồn cột A Bảng giá) để dùng làm khóa VLOOKUP\n"
    If nDG <> 1 Then er = er & "- Phải có đúng 1 cột được đánh dấu 'Đơn giá dự thầu' (hiện có " & nDG & ")\n"
    ValidateConfig = er
End Function

' Đọc lại hệ số ở dòng 5 sheet Phân tích (người dùng có thể sửa trực tiếp trên sheet)
Public Sub SyncCoef(ByVal pt As Worksheet, ByVal codes As Variant, ByRef cfg As Variant)
    Dim j As Long, k As Long, v As Variant
    For j = 0 To UBound(codes)
        k = CfgIndex(cfg, CStr(codes(j)))
        If k > 0 Then
            If HasHeSo(cfg, k) Then
                v = pt.Cells(5, j + 1).Value
                If Not IsError(v) Then
                    If Not IsEmpty(v) And VarType(v) <> vbString And IsNumeric(v) Then cfg(k, F_HESO) = CDbl(v)
                End If
            End If
        End If
    Next
End Sub
