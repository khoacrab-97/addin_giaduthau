"""Kiểm thử 1: Refresh trên bản sao file mẫu phải giữ nguyên toàn bộ công thức và tổng giá.

    python tests/test_sample.py <đường dẫn file mẫu .xlsx>
"""
import os
import shutil
import sys
import tempfile

import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLAM = os.path.join(ROOT, "build", "GiaDuThau.xlam")
BG, PT = "Bảng giá", "Phân tích"


def snapshot(wb):
    bg, pt = wb.Worksheets(BG), wb.Worksheets(PT)
    return {
        "bg": bg.Range("A5:G438").Formula,
        "pt": pt.Range("A5:Y440").Formula,
        "total": bg.Range("G439").Value,
        "Y5": pt.Range("Y5").Value,
        "T5": pt.Range("T5").Value,
        "G441": bg.Range("G441").Formula,
    }


def main(sample):
    tmp = os.path.join(tempfile.mkdtemp(), "sample_copy.xlsx")
    shutil.copy(sample, tmp)
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.Workbooks.Open(XLAM)
        wb = xl.Workbooks.Open(tmp)
        wb.Activate()
        before = snapshot(wb)
        xl.Run("GiaDuThau.xlam!GDT_TestMode", True, 6)
        xl.Run("GiaDuThau.xlam!GDT_Refresh")
        print("LOG:", xl.Run("GiaDuThau.xlam!GDT_GetLog"))
        xl.Calculate()
        after = snapshot(wb)
        diffs = 0
        for key in ("bg", "pt"):
            b, a = before[key], after[key]
            for r, (rb, ra) in enumerate(zip(b, a)):
                for c, (vb, va) in enumerate(zip(rb, ra)):
                    if vb != va and not (isinstance(vb, float) and isinstance(va, float) and abs(vb - va) < 1e-9):
                        diffs += 1
                        if diffs <= 15:
                            print(f"DIFF {key} r{r} c{c}: {vb!r} -> {va!r}")
        print("cell diffs:", diffs)
        for k in ("total", "Y5", "T5", "G441"):
            print(k, before[k], "->", after[k])
        wb.Close(False)
    finally:
        xl.Quit()


if __name__ == "__main__":
    main(sys.argv[1])
