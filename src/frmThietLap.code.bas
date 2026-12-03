Option Explicit

' Form Thiết lập: danh sách cột của sheet Phân tích, hệ số, công thức mẫu.

Private mCfg As Variant
Private mWb As Workbook
Private mRen As Object      ' mã cũ -> mã mới (đổi tên cột)
Private mBtns As Collection ' nút phẳng

Private Sub UserForm_Initialize()
    Dim pt As Worksheet, codes As Variant
    SetFormTitle Me, "Thiết lập Phân tích đơn giá"
    lblTitle.Caption = "Thiết lập Phân tích đơn giá"
    lblSub.Caption = "Cột, hệ số và công thức của sheet Phân tích — lưu riêng trong workbook '" & ActiveWorkbook.Name & "'"
    lblSec1.Caption = "DANH SÁCH CỘT"
    lblSec2.Caption = "CHI TIẾT CỘT"
    lblH1.Caption = "Cột"
    lblH2.Caption = "Mã"
    lblH3.Caption = "Tiêu đề"
    lblH4.Caption = "Loại"
    lblH5.Caption = "Hệ số"
    lblH6.Caption = "Công thức"
    lblMa.Caption = "Mã cột"
    lblNhom.Caption = "Nhóm"
    lblLoai.Caption = "Loại"
    lblHeSo.Caption = "Hệ số"
    chkTong.Caption = "Có dòng tổng (dòng 5)"
    chkDonGia.Caption = "Là cột Đơn giá dự thầu (trả về Bảng giá)"
    lblDoRong.Caption = "Độ rộng"
    lblTieuDe.Caption = "Tiêu đề"
    lblDinhDang.Caption = "Định dạng số"
    lblCT.Caption = "CÔNG THỨC"
    lblChen.Caption = "Chèn tham chiếu"
    btnChen.Caption = "Chèn"
    lblHint.Caption = "{MÃ} = ô cùng dòng của cột có mã đó;  {HS} = hệ số của cột này (dòng 5);  " & _
        "{HS:MÃ} = hệ số của cột khác. Dùng được mọi hàm Excel (ROUND, ROUNDDOWN, IF, MAX...). " & _
        "Trong Tiêu đề, {HS} sẽ hiển thị giá trị hệ số. Nhóm: các cột liền kề cùng nhóm được gộp ô; thêm #1, #2 để tách nhóm trùng tên."
    btnLen.Caption = "▲  Lên"
    btnXuong.Caption = "▼  Xuống"
    btnXoa.Caption = "Xóa cột"
    btnMacDinh.Caption = "Khôi phục mặc định"
    btnThem.Caption = "Thêm cột mới"
    btnCapNhat.Caption = "Cập nhật cột"
    btnApDung.Caption = "Lưu và áp dụng"
    btnDong.Caption = "Đóng"
    cboLoai.AddItem "Nhập"
    cboLoai.AddItem "Công thức"
    cboLoai.AddItem "Nguồn Bảng giá"
    Set mBtns = FlatButtons(Me)

    Set mRen = CreateObject("Scripting.Dictionary")
    Set mWb = ActiveWorkbook
    mCfg = LoadConfig(mWb)
    ' lấy hệ số người dùng đã sửa trực tiếp trên sheet Phân tích
    Set pt = FindPhanTich(mWb)
    If Not pt Is Nothing Then
        codes = GetLayout(mWb)
        If IsEmpty(codes) Then codes = CodesOf(mCfg)
        SyncCoef pt, codes, mCfg
    End If
    FillList 1
End Sub

Private Sub FillList(ByVal sel As Long)
    Dim n As Long, i As Long, a() As Variant, hs As String
    n = UBound(mCfg, 1)
    ReDim a(0 To n - 1, 0 To 5)
    For i = 1 To n
        a(i - 1, 0) = ColL(i)
        a(i - 1, 1) = mCfg(i, F_MA)
        a(i - 1, 2) = Replace(mCfg(i, F_TIEUDE), vbLf, " ")
        a(i - 1, 3) = LoaiText(mCfg(i, F_LOAI)) & IIf(mCfg(i, F_DG), " (ĐG)", "")
        hs = CellVal(mCfg(i, F_HESO))
        If mCfg(i, F_TONG) Then hs = "Tổng"
        a(i - 1, 4) = hs
        a(i - 1, 5) = mCfg(i, F_CT)
    Next
    lstCols.List = a
    FillTokens
    If sel > n Then sel = n
    If sel >= 1 Then lstCols.ListIndex = sel - 1
End Sub

Private Sub FillTokens()
    Dim i As Long
    cboChen.Clear
    cboChen.AddItem "{HS}"
    For i = 1 To UBound(mCfg, 1)
        cboChen.AddItem "{" & mCfg(i, F_MA) & "}"
    Next
    For i = 1 To UBound(mCfg, 1)
        If HasHeSo(mCfg, i) Then cboChen.AddItem "{HS:" & mCfg(i, F_MA) & "}"
    Next
End Sub

Private Sub lstCols_Click()
    Dim k As Long
    k = lstCols.ListIndex + 1
    If k < 1 Then Exit Sub
    txtMa.Text = mCfg(k, F_MA)
    txtNhom.Text = mCfg(k, F_NHOM)
    txtTieuDe.Text = Replace(mCfg(k, F_TIEUDE), vbLf, vbCrLf)
    Select Case mCfg(k, F_LOAI)
    Case "NHAP": cboLoai.ListIndex = 0
    Case "CT": cboLoai.ListIndex = 1
    Case Else: cboLoai.ListIndex = 2
    End Select
    txtCT.Text = mCfg(k, F_CT)
    txtHeSo.Text = CellVal(mCfg(k, F_HESO))
    chkTong.Value = mCfg(k, F_TONG)
    chkDonGia.Value = mCfg(k, F_DG)
    txtDinhDang.Text = mCfg(k, F_NF)
    txtDoRong.Text = CStr(mCfg(k, F_W))
End Sub

Private Sub cboLoai_Change()
    txtCT.Enabled = (cboLoai.ListIndex <> 0)
    lblCT.Caption = IIf(cboLoai.ListIndex = 2, "CỘT BẢNG GIÁ (STT, MOTA, DVT, KL)", "CÔNG THỨC")
End Sub

Private Function LoaiCode() As String
    Select Case cboLoai.ListIndex
    Case 0: LoaiCode = "NHAP"
    Case 1: LoaiCode = "CT"
    Case Else: LoaiCode = "NGUON"
    End Select
End Function

' Ghi các ô nhập vào dòng k của mCfg. skipK = dòng được phép trùng mã (chính nó)
Private Function ReadEditor(ByVal k As Long, ByVal skipK As Long) As Boolean
    Dim ma As String, i As Long, hs As Double, w As Double, ok As Boolean, oldMa As String
    ma = UCase$(Trim$(txtMa.Text))
    If Not ValidCode(ma) Then
        Msg "Mã cột không hợp lệ: chỉ dùng A-Z, 0-9, _ ; bắt đầu bằng chữ; không dùng HS.", vbExclamation
        Exit Function
    End If
    For i = 1 To UBound(mCfg, 1)
        If i <> skipK And mCfg(i, F_MA) = ma Then Msg "Mã '" & ma & "' đã tồn tại.", vbExclamation: Exit Function
    Next
    If Trim$(txtHeSo.Text) <> "" Then
        hs = ParseNum(txtHeSo.Text, ok)
        If Not ok Then Msg "Hệ số phải là số.", vbExclamation: Exit Function
    End If
    w = ParseNum(txtDoRong.Text, ok)
    If Not ok Or w <= 0 Then w = 12
    If LoaiCode() <> "NHAP" And Trim$(txtCT.Text) = "" Then Msg "Hãy nhập công thức / cột nguồn.", vbExclamation: Exit Function

    oldMa = CellVal(mCfg(k, F_MA))
    mCfg(k, F_MA) = ma
    mCfg(k, F_NHOM) = Trim$(txtNhom.Text)
    mCfg(k, F_TIEUDE) = Replace(txtTieuDe.Text, vbCrLf, vbLf)
    mCfg(k, F_LOAI) = LoaiCode()
    If LoaiCode() = "NHAP" Then
        mCfg(k, F_CT) = ""
    ElseIf LoaiCode() = "NGUON" Then
        mCfg(k, F_CT) = UCase$(Trim$(txtCT.Text))
    Else
        mCfg(k, F_CT) = Trim$(txtCT.Text)
    End If
    If Trim$(txtHeSo.Text) = "" Then mCfg(k, F_HESO) = Empty Else mCfg(k, F_HESO) = hs
    mCfg(k, F_TONG) = CBool(chkTong.Value)
    mCfg(k, F_DG) = CBool(chkDonGia.Value)
    If Trim$(txtDinhDang.Text) = "" Then mCfg(k, F_NF) = "General" Else mCfg(k, F_NF) = Trim$(txtDinhDang.Text)
    mCfg(k, F_W) = w
    ' chỉ một cột Đơn giá dự thầu
    If mCfg(k, F_DG) Then
        For i = 1 To UBound(mCfg, 1)
            If i <> k Then mCfg(i, F_DG) = False
        Next
    End If
    ' đổi mã -> cập nhật các công thức đang tham chiếu mã cũ
    If oldMa <> "" And oldMa <> ma Then
        For i = 1 To UBound(mCfg, 1)
            mCfg(i, F_CT) = Replace(mCfg(i, F_CT), "{" & oldMa & "}", "{" & ma & "}", , , vbTextCompare)
            mCfg(i, F_CT) = Replace(mCfg(i, F_CT), "{HS:" & oldMa & "}", "{HS:" & ma & "}", , , vbTextCompare)
        Next
        mRen(oldMa) = ma
    End If
    ReadEditor = True
End Function

Public Sub btnCapNhat_Click()
    Dim k As Long
    k = lstCols.ListIndex + 1
    If k < 1 Then Msg "Hãy chọn một cột trong danh sách.", vbExclamation: Exit Sub
    If k = 1 And UCase$(Trim$(txtMa.Text)) <> "STT" Then Msg "Cột đầu tiên phải giữ mã STT.", vbExclamation: Exit Sub
    If ReadEditor(k, k) Then FillList k
End Sub

Public Sub btnThem_Click()
    Dim pos As Long, n As Long
    n = UBound(mCfg, 1)
    pos = lstCols.ListIndex + 2            ' chèn sau cột đang chọn
    If pos < 2 Then pos = n + 1
    InsertRow pos
    If ReadEditor(pos, pos) Then
        FillList pos
    Else
        DeleteRow pos
        FillList pos - 1
    End If
End Sub

Public Sub btnXoa_Click()
    Dim k As Long, i As Long, ma As String
    k = lstCols.ListIndex + 1
    If k < 1 Then Exit Sub
    ma = mCfg(k, F_MA)
    If mCfg(k, F_LOAI) = "NGUON" Or k = 1 Then Msg "Không xóa được cột lấy từ Bảng giá.", vbExclamation: Exit Sub
    For i = 1 To UBound(mCfg, 1)
        If InStr(1, mCfg(i, F_CT), "{" & ma & "}", vbTextCompare) > 0 Or _
           InStr(1, mCfg(i, F_CT), "{HS:" & ma & "}", vbTextCompare) > 0 Then
            Msg "Cột " & ma & " đang được dùng trong công thức của cột " & mCfg(i, F_MA) & ". Hãy sửa công thức đó trước.", vbExclamation
            Exit Sub
        End If
    Next
    If Ask("Xóa cột " & ColL(k) & " (" & ma & ")?" & _
           IIf(mCfg(k, F_LOAI) = "NHAP", "\nDữ liệu đã nhập ở cột này sẽ bị mất khi áp dụng.", ""), vbYesNo, "Xóa cột|Hủy") <> vbYes Then Exit Sub
    DeleteRow k
    FillList k
End Sub

Public Sub btnLen_Click()
    Dim k As Long
    k = lstCols.ListIndex + 1
    If k <= 2 Then Exit Sub                 ' cột STT luôn ở đầu
    SwapRows k, k - 1
    FillList k - 1
End Sub

Public Sub btnXuong_Click()
    Dim k As Long
    k = lstCols.ListIndex + 1
    If k < 2 Or k >= UBound(mCfg, 1) Then Exit Sub
    SwapRows k, k + 1
    FillList k + 1
End Sub

Public Sub btnMacDinh_Click()
    If Ask("Khôi phục toàn bộ cột, hệ số và công thức về mặc định?", vbYesNo, "Khôi phục|Hủy") <> vbYes Then Exit Sub
    mCfg = DefaultConfig()
    FillList 1
End Sub

Public Sub btnChen_Click()
    If cboChen.Text = "" Then Exit Sub
    txtCT.SetFocus
    txtCT.SelText = cboChen.Text
End Sub

Public Sub btnApDung_Click()
    Dim er As String, v As Variant, pt As Worksheet, wb As Workbook
    er = ValidateConfig(mCfg)
    If er <> "" Then Msg "Thiết lập chưa hợp lệ:\n" & er, vbExclamation: Exit Sub
    Set wb = mWb
    SaveConfig wb, mCfg
    For Each v In mRen.keys
        RenameLayoutCode wb, CStr(v), CStr(mRen(v))
    Next
    Set pt = FindPhanTich(wb)
    Unload Me
    If pt Is Nothing Then
        Msg "Đã lưu thiết lập. Thiết lập sẽ được dùng khi bấm 'Phân tích đơn giá'."
    Else
        wb.Activate
        RunPhanTich True, True
    End If
End Sub

Public Sub btnDong_Click()
    Unload Me
End Sub

Private Sub UserForm_Terminate()
    ClearHover
End Sub

' rê chuột ra khỏi nút -> trả màu nút
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHover
End Sub

Private Sub lblFoot_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHover
End Sub

' ---- thao tác trên mảng cấu hình ----
Private Sub InsertRow(ByVal pos As Long)
    Dim n As Long, i As Long, j As Long, b As Variant, src As Long
    n = UBound(mCfg, 1)
    ReDim b(1 To n + 1, 1 To NF_COUNT)
    For i = 1 To n + 1
        If i <> pos Then
            src = IIf(i < pos, i, i - 1)
            For j = 1 To NF_COUNT
                b(i, j) = mCfg(src, j)
            Next
        Else
            b(i, F_MA) = "": b(i, F_NHOM) = "": b(i, F_TIEUDE) = "": b(i, F_LOAI) = "CT": b(i, F_CT) = ""
            b(i, F_HESO) = Empty: b(i, F_TONG) = False: b(i, F_NF) = "General": b(i, F_W) = 12: b(i, F_DG) = False
        End If
    Next
    mCfg = b
End Sub

Private Sub DeleteRow(ByVal pos As Long)
    Dim n As Long, i As Long, j As Long, b As Variant, r As Long
    n = UBound(mCfg, 1)
    ReDim b(1 To n - 1, 1 To NF_COUNT)
    For i = 1 To n
        If i <> pos Then
            r = r + 1
            For j = 1 To NF_COUNT
                b(r, j) = mCfg(i, j)
            Next
        End If
    Next
    mCfg = b
End Sub

Private Sub SwapRows(ByVal a As Long, ByVal b As Long)
    Dim j As Long, t As Variant
    For j = 1 To NF_COUNT
        t = mCfg(a, j): mCfg(a, j) = mCfg(b, j): mCfg(b, j) = t
    Next
End Sub
