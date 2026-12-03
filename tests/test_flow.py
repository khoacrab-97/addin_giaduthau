"""Kiểm thử 2: quy trình đầy đủ trên workbook mới.

Tạo Bảng giá -> nhập công tác -> Phân tích -> nhập VL/NC/MTC + 1 công thức sửa tay
-> sửa Bảng giá (đổi KL, xóa, chèn, thêm dưới dòng tổng) -> Refresh
-> đổi thiết lập (hệ số, thêm cột ở giữa và cuối) -> áp dụng.

    python tests/test_flow.py
"""
import os

import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLAM = os.path.join(ROOT, "build", "GiaDuThau.xlam")
A = "GiaDuThau.xlam!"
fails = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        fails.append(msg)


def find_row(ws, col, val, first=1, last=200):
    for r in range(first, last + 1):
        if ws.Cells(r, col).Text == val:
            return r
    return 0


def main():
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.Workbooks.Open(XLAM)
        wb = xl.Workbooks.Add()
        xl.Run(A + "GDT_TestMode", True, 6)        # mọi câu hỏi trả lời Yes
        xl.Run(A + "GDT_TaoBangGia")
        bg = wb.ActiveSheet
        check(bg.Name == "Bảng giá", f"tạo sheet Bảng giá ({bg.Name})")
        check(bg.Range("A5").Value == "Số TT" and bg.Range("G5").Value == "Thành tiền", "tiêu đề cột Bảng giá")

        rows = [("1", "HẠNG MỤC: SAN NỀN", None, None),
                ("1.1", "Đào đất cấp I", 10, "m3"),
                ("1.2", "Đắp cát K90", 5, "m3"),
                ("1.10", "Lu lèn nền", 2, "100m2"),
                ("2", "HẠNG MỤC: THOÁT NƯỚC", None, None),
                ("2.1", "Phần ống:", None, None),
                ("2.1.1", "Ống HDPE D400", 20, "m")]
        for i, (stt, mt, kl, dvt) in enumerate(rows):
            r = 6 + i
            bg.Cells(r, 1).Value = stt
            bg.Cells(r, 2).Value = mt
            if kl is not None:
                bg.Cells(r, 4).Value = kl
                bg.Cells(r, 5).Value = dvt

        xl.Run(A + "GDT_PhanTich")
        log = xl.Run(A + "GDT_GetLog")
        print(log)
        pt = wb.Worksheets("Phân tích")
        check(pt.Range("A13").Text == "2.1" and pt.Range("A11").Text == "1.10", "Số TT giữ dạng chữ (1.10)")
        check(pt.Range("L5").Value == 5.5 and pt.Range("W5").Value == 8, "hệ số mặc định L5=5.5, W5=8")
        check(pt.Range("I9").Formula == "=IF(F9*$I$5>1000,ROUNDDOWN(F9*$I$5,-3),ROUNDDOWN(F9*$I$5,-2))", "công thức I9")
        check(pt.Range("X9").Formula == "=W9+U9+V9" and pt.Range("Y9").Formula == "=D9*X9", "công thức X9, Y9")
        check(pt.Range("L6").Formula == '="Chi phí chung\n(C)\nC=T*"&L5&"%"', "tiêu đề L6 hiển thị hệ số")
        check(pt.Range("Y5").Formula == "=SUBTOTAL(9,Y8:Y14)", "tổng Y5")
        check(bg.Range("F7").Formula == "=VLOOKUP(A7,'Phân tích'!$A$8:$Y$14,24,0)", f"VLOOKUP F7 ({bg.Range('F7').Formula})")
        check(bg.Range("G6").Formula == "=SUBTOTAL(9,G7:G9)", f"SUBTOTAL hạng mục 1 ({bg.Range('G6').Formula})")
        check(bg.Range("G10").Formula == "=SUBTOTAL(9,G11:G12)", f"SUBTOTAL hạng mục 2 ({bg.Range('G10').Formula})")
        check(bg.Range("F11").Formula == "" and bg.Range("G11").Formula == "", "dòng diễn giải không có công thức")
        check(bg.Range("G13").Formula == "=SUBTOTAL(9,G6:G12)", f"dòng tổng ({bg.Range('G13').Formula})")

        # nhập chi phí: E=VL F=NC G=MTC; I14 sửa tay hệ số riêng
        data = {"1.1": (0, 107518.71, 857740.65), "1.2": (41809522, 366666.37, 682757.87),
                "1.10": (1000, 2000, 3000), "2.1.1": (2343592.83, 55974.58, 47403.18)}
        for stt, (vl, nc, mtc) in data.items():
            r = find_row(pt, 1, stt, 8, 14)
            pt.Cells(r, 5).Value, pt.Cells(r, 6).Value, pt.Cells(r, 7).Value = vl, nc, mtc
        pt.Range("I14").Formula = "=IF(F14*1.45612>1000,ROUNDDOWN(F14*1.45612,-3),ROUNDDOWN(F14*1.45612,-2))"
        pt.Range("L5").Value = 6           # sửa hệ số trực tiếp trên sheet
        xl.Calculate()
        dg11 = bg.Range("F7").Value
        check(dg11 and dg11 > 0, f"đơn giá 1.1 chuyển sang Bảng giá ({dg11})")

        # sửa Bảng giá
        bg.Range("D7").Value = 12                          # đổi KL 1.1
        bg.Rows(8).Delete()                                # xóa 1.2
        bg.Rows(8).Insert()                                # chèn 1.3
        bg.Range("A8").Value, bg.Range("B8").Value, bg.Range("D8").Value, bg.Range("E8").Value = "1.3", "Lu nền K95", 7, "m2"
        bg.Range("A14").Value, bg.Range("B14").Value, bg.Range("D14").Value, bg.Range("E14").Value = "2.2", "Hố ga", 3, "cái"

        xl.Run(A + "GDT_TestMode", True, 6)
        xl.Run(A + "GDT_Refresh")
        log = xl.Run(A + "GDT_GetLog")
        print(log)
        check("1.3" in log and "1 dòng cũ" in log, "báo công tác mới 1.3 và 1 dòng bị xóa")
        r11, r110, r211 = find_row(pt, 1, "1.1", 8, 20), find_row(pt, 1, "1.10", 8, 20), find_row(pt, 1, "2.1.1", 8, 20)
        check(pt.Cells(r11, 6).Value == 107518.71 and pt.Cells(r11, 4).Value == 12, "1.1: giữ NC, cập nhật KL=12")
        check(pt.Cells(r110, 5).Value == 1000, "1.10: giữ VL")
        check("1.45612" in pt.Cells(r211, 9).Formula, f"2.1.1: giữ công thức sửa tay ({pt.Cells(r211, 9).Formula})")
        check(pt.Range("L5").Value == 6, "giữ hệ số sửa trực tiếp L5=6")
        check(find_row(pt, 1, "1.2", 8, 20) == 0, "1.2 đã bị xóa khỏi Phân tích")
        t = find_row(bg, 2, "Giá dự thầu\n(Kết quả chuyển sang đơn dự thầu)", 6, 30)
        check(t == 14 and bg.Cells(t, 7).Formula == "=SUBTOTAL(9,G6:G13)", f"dòng tổng dời xuống cuối (dòng {t})")
        check(bg.Range("G10").Formula == "=SUBTOTAL(9,G11:G13)", f"SUBTOTAL hạng mục 2 mở rộng ({bg.Range('G10').Formula})")
        xl.Calculate()
        check(abs(bg.Range("F7").Value - dg11) < 1e-6 and abs(bg.Range("G7").Value - 12 * dg11) < 1e-3,
              "đơn giá 1.1 không đổi, thành tiền = 12 x đơn giá")
        check(abs(bg.Range(f"G{t}").Value - pt.Range("Y5").Value) < 1e-3, "tổng Bảng giá = tổng Y5 Phân tích")

        # Đổi thiết lập như form làm: chèn cột NHAP ở vị trí 5, thêm cột cuối, đổi hệ số C
        cfgws = wb.Worksheets("GDT_ThietLap")
        cfgws.Range("A6:J6").Insert(-4121)   # chỉ chèn vùng cấu hình như form làm
        cfgws.Range("A6:J6").Value = ("'XX", "", "'Chi phí khác", "'NHAP", "", None, False, "'General", 10, False)
        last = cfgws.Cells(cfgws.Rows.Count, 1).End(-4162).Row
        cfgws.Range(f"A{last+1}:J{last+1}").Value = ("'KT", "", "'Kiểm tra\n{HS}%", "'CT", "'=ROUND({TTIEN2}*{HS}%,0)",
                                                    1, False, "'General", 12, False)
        cfgws.Range("F14").Value = 6.5     # hệ số chi phí chung (dòng cấu hình cột C sau khi chèn)
        pt.Range(f"E{r11}").Value = 777    # nhập vào cột XX mới? (chưa có) -> E vẫn là VL cũ
        xl.Run(A + "GDT_TestMode", True, 6)
        xl.Run(A + "RunPhanTich", True, True)
        print(xl.Run(A + "GDT_GetLog"))
        check(pt.Range("E6").Text == "Chi phí khác" and pt.Range("F7").Text == "Vật liệu\n(VL)", "cột mới XX ở E, VL dời sang F")
        check(pt.Cells(r11, 6).Value == 777 and pt.Cells(r11, 7).Value == 107518.71, "giá trị VL/NC dời theo cột")
        check("1.45612" in pt.Cells(r211, 10).Formula and "G" in pt.Cells(r211, 10).Formula,
              f"công thức sửa tay dời sang cột J ({pt.Cells(r211, 10).Formula})")
        check(pt.Range("M5").Value == 6.5, f"hệ số chi phí chung mới ({pt.Range('M5').Value})")
        check(pt.Range("AA6").Formula == '="Kiểm tra\n"&AA5&"%"', f"tiêu đề cột mới ({pt.Range('AA6').Formula})")
        check(pt.Range("AA8").Formula == "=ROUND(Z8*$AA$5%,0)", f"công thức cột mới ({pt.Range('AA8').Formula})")
        check(",25,0)" in bg.Range("F7").Formula and "$AA$" in bg.Range("F7").Formula, f"VLOOKUP đổi cột ({bg.Range('F7').Formula})")

        xl.Run(A + "GDT_TestForm", False)
        check(True, "form Thiết lập nạp được (Initialize không lỗi)")
        out = os.path.join(ROOT, "tests", "ket_qua_test_flow.xlsx")
        if os.path.exists(out):
            os.remove(out)
        wb.SaveAs(out, FileFormat=51)
        wb.Close(False)
    finally:
        xl.Quit()
    print("\nFAILED:" if fails else "\nALL PASSED", fails)


if __name__ == "__main__":
    main()
