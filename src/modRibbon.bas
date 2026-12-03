Option Explicit

' Nút trên Ribbon (tab "Giá dự thầu") và macro tương ứng (chạy được bằng Alt+F8)

Public Sub GDT_RB_TaoBangGia(control As IRibbonControl)
    GDT_TaoBangGia
End Sub

Public Sub GDT_RB_PhanTich(control As IRibbonControl)
    GDT_PhanTich
End Sub

Public Sub GDT_RB_Refresh(control As IRibbonControl)
    GDT_Refresh
End Sub

Public Sub GDT_RB_ThietLap(control As IRibbonControl)
    GDT_ThietLap
End Sub

Public Sub GDT_RB_CapNhat(control As IRibbonControl)
    GDT_CapNhat
End Sub

Public Sub GDT_CapNhat()
    CheckUpdate
End Sub

Public Sub GDT_TaoBangGia()
    CreateBangGia
End Sub

Public Sub GDT_PhanTich()
    RunPhanTich False
End Sub

Public Sub GDT_Refresh()
    RunPhanTich True
End Sub

Public Sub GDT_ThietLap()
    If ActiveWorkbook Is Nothing Then Msg "Hãy mở workbook cần thiết lập trước.", vbExclamation: Exit Sub
    frmThietLap.Show
End Sub

' Dùng cho kiểm thử tự động: nạp form (chạy Initialize), có thể hiện không chặn
Public Sub GDT_TestForm(ByVal modeless As Boolean)
    Load frmThietLap
    If modeless Then frmThietLap.Show vbModeless Else Unload frmThietLap
End Sub

' Dùng cho kiểm thử tự động: hiện hộp thoại thông báo không chặn để chụp màn hình
Public Sub GDT_TestMsg(ByVal text As String, ByVal icon As Long, ByVal buttons As Long, ByVal captions As String)
    Dim f As frmMsg
    Set f = New frmMsg
    f.Setup text, icon, buttons, captions
    f.Show vbModeless
End Sub
