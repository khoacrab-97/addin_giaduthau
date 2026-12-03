Option Explicit

' Nút phẳng trên UserForm, tạo lúc build bằng 2 nhãn: nền "<tên>_bg" và chữ "<tên>" (trong suốt, canh giữa).
' Rê chuột -> nền sẫm lại. Bấm vào nhãn chữ thì form tự gọi <tên>_Click; bấm vào phần nền (viền trên)
' hoặc bấm đúp thì lớp này gọi <tên>_Click (vì vậy thủ tục đó phải Public).

Private WithEvents mBg As MSForms.Label
Private WithEvents mFg As MSForms.Label
Private mForm As Object
Private mColor As Long
Private mBorder As Long

Public Sub Init(ByVal frm As Object, ByVal fg As MSForms.Label)
    Set mForm = frm
    Set mFg = fg
    Set mBg = frm.Controls(fg.Name & "_bg")
    mColor = mBg.BackColor
    mBorder = mBg.BorderColor
End Sub

Public Sub Hover(ByVal bOn As Boolean)
    Dim c As Long
    c = mColor
    If bOn Then c = Darken(mColor)
    mBg.BackColor = c
    If mBorder = mColor Then mBg.BorderColor = c
End Sub

Private Sub Fire()
    CallByName mForm, mFg.Name & "_Click", VbMethod
End Sub

Private Sub mBg_Click()
    Fire
End Sub

Private Sub mBg_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Fire
End Sub

Private Sub mFg_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Fire
End Sub

Private Sub mBg_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHover Me
End Sub

Private Sub mFg_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHover Me
End Sub
