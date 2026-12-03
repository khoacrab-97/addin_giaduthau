Option Explicit

' Khi add-in được mở: dọn các bản GiaDuThau*.xlam cũ hơn (sau khi cập nhật). Chạy qua OnTime
' để không tắt bản cũ khi mã của nó còn đang chạy.
Private Sub Workbook_Open()
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!GDT_DonBanCu"
End Sub
