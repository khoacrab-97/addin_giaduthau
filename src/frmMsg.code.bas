Option Explicit

' Hộp thoại thông báo / câu hỏi thay cho MessageBox: dải màu và biểu tượng theo loại, nút theo ngữ cảnh.
' Dùng qua Msg / Ask (modUtil). Enter = nút đầu tiên, Esc / nút đóng = Hủy (hoặc Không / OK).

Public Result As Long

Private mRet(1 To 3) As Long
Private mEsc As Long
Private mBtns As Collection

Private Const MAX_TEXT_H As Single = 340

Public Sub Setup(ByVal text As String, ByVal icon As Long, ByVal buttons As Long, ByVal captions As String)
    Dim clr As Long, glyph As String, caps As Variant, n As Long, i As Long
    Dim h As Single, wText As Single, footY As Single, x As Single, w As Single

    SetFormTitle Me, AppTitle()
    Select Case icon
    Case vbCritical: clr = CLR_ERR: glyph = "×"
    Case vbExclamation: clr = CLR_WARN: glyph = "!"
    Case vbQuestion: clr = CLR_ASK: glyph = "?"
    Case Else: clr = CLR_INFO: glyph = "i"
    End Select
    lblBar.BackColor = clr
    icoBox.BackColor = clr
    icoBox.BorderColor = clr
    icoTxt.Caption = glyph

    Select Case buttons
    Case vbYesNoCancel
        caps = "Có|Không|Hủy": mRet(1) = vbYes: mRet(2) = vbNo: mRet(3) = vbCancel: mEsc = vbCancel
    Case vbYesNo
        caps = "Có|Không": mRet(1) = vbYes: mRet(2) = vbNo: mEsc = vbNo
    Case Else
        caps = "OK": mRet(1) = vbOK: mEsc = vbOK
    End Select
    If captions <> "" Then caps = captions
    caps = Split(caps, "|")
    n = UBound(caps) + 1
    Result = mEsc

    ' nội dung: đo chiều cao bằng nhãn tự co giãn; quá dài thì dùng ô có thanh cuộn
    wText = Me.InsideWidth - lblText.Left - 20
    lblText.Width = wText
    lblText.Caption = text
    lblText.AutoSize = True
    h = lblText.Height
    lblText.AutoSize = False
    lblText.Width = wText
    If h > MAX_TEXT_H Then
        lblText.Visible = False
        h = MAX_TEXT_H
        With txtText
            .Visible = True
            .Width = wText
            .Height = h
            .Text = Replace(text, vbLf, vbCrLf)
            .SelStart = 0
        End With
    Else
        lblText.Height = h
        If h < icoBox.Height Then lblText.Top = icoBox.Top + (icoBox.Height - h) / 2 - 1
    End If
    footY = lblText.Top + h
    If footY < icoBox.Top + icoBox.Height Then footY = icoBox.Top + icoBox.Height
    footY = footY + 22

    lblFootLine.Top = footY
    lblFoot.Top = footY + 1
    ' nút canh phải, nút đầu tiên (màu chủ đạo) bên trái
    x = Me.InsideWidth - 14
    For i = 3 To 1 Step -1
        If i > n Then
            Me.Controls("b" & i).Visible = False
            Me.Controls("b" & i & "_bg").Visible = False
        Else
            Me.Controls("b" & i).Caption = caps(i - 1)
            w = 6 * Len(caps(i - 1)) + 32
            If w < 84 Then w = 84
            x = x - w
            PlaceButton "b" & i, x, footY + 12, w
            x = x - 8
        End If
    Next
    Me.Height = footY + 52 + (Me.Height - Me.InsideHeight)
    Set mBtns = FlatButtons(Me)
End Sub

Private Sub PlaceButton(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim bg As Object, fg As Object, pad As Single
    Set bg = Me.Controls(nm & "_bg")
    Set fg = Me.Controls(nm)
    pad = fg.Top - bg.Top
    bg.Left = x: bg.Top = y: bg.Width = w
    fg.Left = x: fg.Top = y + pad: fg.Width = w
End Sub

Public Sub b1_Click()
    Done mRet(1)
End Sub

Public Sub b2_Click()
    Done mRet(2)
End Sub

Public Sub b3_Click()
    Done mRet(3)
End Sub

Private Sub Done(ByVal r As Long)
    Result = r
    ClearHover
    Me.Hide
End Sub

Private Sub OnKey(ByVal k As Integer)
    If k = vbKeyReturn Then
        Done mRet(1)
    ElseIf k = vbKeyEscape Then
        Done mEsc
    End If
End Sub

Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    OnKey KeyCode
End Sub

Private Sub txtText_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    OnKey KeyCode
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Done mEsc
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHover
End Sub

Private Sub lblFoot_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHover
End Sub
