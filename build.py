"""Build GiaDuThau.xlam from src/ (cần Excel + pywin32; Excel phải bật 'Trust access to the VBA project object model')
và bộ cài GiaDuThau_Setup.exe (nhúng file .xlam, biên dịch bằng csc.exe của .NET Framework 4 có sẵn trong Windows).

    python build.py

Mã VBA chỉ lưu ký tự ANSI, nên chuỗi tiếng Việt trong src/*.bas được đổi thành U("\\uXXXX...") khi build
và chú thích tiếng Việt được bỏ dấu.
"""
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import zipfile

import win32com.client

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "src")
OUT_DIR = os.path.join(ROOT, "build")
OUT = os.path.join(OUT_DIR, "GiaDuThau.xlam")
SETUP = os.path.join(OUT_DIR, "GiaDuThau_Setup.exe")
MANIFEST = os.path.join(ROOT, "installer", "app.manifest")
CSC = os.path.join(os.environ["WINDIR"], "Microsoft.NET", "Framework64", "v4.0.30319", "csc.exe")

MODULES = ["modUtil", "modConfig", "modBangGia", "modPhanTich", "modUpdate", "modRibbon"]
CLASSES = ["clsFlatBtn"]


# ---- bảng màu & các mẫu control (màu MSForms là BGR) ----
def rgb(r, g, b):
    return r + g * 256 + b * 65536


WHITE = rgb(255, 255, 255)
ACCENT = rgb(33, 115, 70)          # xanh lá Excel
TEXT = rgb(51, 51, 51)
MUTED = rgb(110, 110, 110)
LINE = rgb(225, 225, 225)
BORDER = rgb(200, 200, 200)
BAND = rgb(243, 243, 243)
TINT = rgb(239, 247, 242)
DANGER = rgb(196, 43, 28)
TEXT_H = 12                         # chiều cao một dòng chữ Segoe UI 9

LBL, TXT, CBO, LST, CHK = "Forms.Label.1", "Forms.TextBox.1", "Forms.ComboBox.1", "Forms.ListBox.1", "Forms.CheckBox.1"
FLAT = {"SpecialEffect": 0, "BorderStyle": 1, "BorderColor": BORDER}


def label(name, l, t, w, h=TEXT_H, **p):
    return [(LBL, name, l, t, w, h, {"BackStyle": 0, "ForeColor": TEXT, **p})]


def small(name, l, t, w):          # nhãn nhỏ phía trên ô nhập
    return label(name, l, t, w, 12, **{"ForeColor": MUTED, "Font.Size": 8})


def box(name, l, t, w, h, color, border=None):
    p = {"BackStyle": 1, "BackColor": color}
    if border is not None:
        p.update({"BorderStyle": 1, "BorderColor": border})
    return [(LBL, name, l, t, w, h, p)]


def section(name, line, l, t, w):  # tiêu đề nhóm + đường kẻ
    return (label(name, l, t, w, 13, **{"ForeColor": ACCENT, "Font.Bold": True, "Font.Size": 8.5})
            + box(line, l, t + 14, 660, 1, LINE))


def edit(prog, name, l, t, w, h=19, **p):
    return [(prog, name, l, t, w, h, {**FLAT, **p})]


def button(name, l, t, w, h=26, kind="sec"):
    """Nút phẳng = nhãn nền <tên>_bg + nhãn chữ <tên> trong suốt (canh giữa); clsFlatBtn đổi màu khi rê chuột."""
    bg, fg, border = {"pri": (ACCENT, WHITE, ACCENT), "sec": (WHITE, TEXT, BORDER),
                      "danger": (WHITE, DANGER, BORDER)}[kind]
    pad = (h - TEXT_H) // 2
    return (box(name + "_bg", l, t, w, h, bg, border)
            + label(name, l, t + pad, w, h - pad, **{"TextAlign": 2, "ForeColor": fg, "Font.Bold": kind == "pri"}))


# ---- form Thiết lập ----
COLW = [28, 46, 170, 90, 40, 150]            # độ rộng các cột của danh sách
THIETLAP = (690, 536, [
    *box("lblHeader", 0, 0, 690, 40, ACCENT),
    *label("lblTitle", 14, 5, 500, 20, **{"ForeColor": WHITE, "Font.Bold": True, "Font.Size": 12}),
    *label("lblSub", 14, 24, 600, 12, **{"ForeColor": rgb(214, 234, 222), "Font.Size": 8}),

    *section("lblSec1", "lblLine1", 12, 48, 540),
    *box("lblColHead", 12, 67, 540, 15, BAND, BORDER),
    *[c for i in range(6) for c in label(f"lblH{i + 1}", 15 + sum(COLW[:i]), 69, COLW[i], 12,
                                         **{"ForeColor": MUTED, "Font.Size": 8, "Font.Bold": True})],
    *edit(LST, "lstCols", 12, 81, 540, 150,
          ColumnCount=6, ColumnWidths=";".join(map(str, COLW)), IntegralHeight=False),
    *button("btnLen", 562, 67, 110),
    *button("btnXuong", 562, 97, 110),
    *button("btnXoa", 562, 131, 110, kind="danger"),
    *button("btnMacDinh", 562, 205, 110),

    *section("lblSec2", "lblLine2", 12, 242, 400),
    *small("lblMa", 12, 262, 70), *edit(TXT, "txtMa", 12, 275, 70),
    *small("lblNhom", 92, 262, 120), *edit(TXT, "txtNhom", 92, 275, 120),
    *small("lblLoai", 222, 262, 120), *edit(CBO, "cboLoai", 222, 275, 120, Style=2),
    *small("lblHeSo", 352, 262, 70), *edit(TXT, "txtHeSo", 352, 275, 70),
    *small("lblDoRong", 432, 262, 60), *edit(TXT, "txtDoRong", 432, 275, 60),
    *small("lblDinhDang", 502, 262, 170), *edit(TXT, "txtDinhDang", 502, 275, 170),
    *small("lblTieuDe", 12, 300, 200),
    *edit(TXT, "txtTieuDe", 12, 313, 410, 38, MultiLine=True, EnterKeyBehavior=True, WordWrap=True, ScrollBars=2),
    (CHK, "chkTong", 432, 314, 240, 16, {"BackStyle": 0, "ForeColor": TEXT}),
    (CHK, "chkDonGia", 432, 333, 240, 16, {"BackStyle": 0, "ForeColor": TEXT}),

    *section("lblCT", "lblLine3", 12, 360, 300),
    *small("lblChen", 490, 362, 182),
    *edit(TXT, "txtCT", 12, 380, 470, 21, **{"Font.Name": "Consolas", "Font.Size": 10}),
    *edit(CBO, "cboChen", 490, 380, 120, 21, Style=2),
    *button("btnChen", 616, 380, 56, 21),
    *box("lblHintBox", 12, 408, 660, 42, TINT, rgb(200, 225, 210)),
    *label("lblHint", 20, 412, 644, 36, **{"WordWrap": True, "ForeColor": MUTED, "Font.Size": 8}),

    *box("lblFootLine", 0, 460, 690, 1, LINE),
    *box("lblFoot", 0, 461, 690, 60, BAND),
    *button("btnThem", 12, 472, 110),
    *button("btnCapNhat", 128, 472, 110),
    *button("btnApDung", 446, 472, 120, kind="pri"),
    *button("btnDong", 576, 472, 96),
])

# ---- hộp thoại thông báo (vị trí/kích thước thật được tính lúc chạy theo nội dung) ----
MSGBOX = (410, 200, [
    *box("lblBar", 0, 0, 410, 4, ACCENT),
    *box("icoBox", 20, 24, 30, 30, ACCENT, ACCENT),
    *label("icoTxt", 20, 28, 30, 26, **{"TextAlign": 2, "ForeColor": WHITE, "Font.Bold": True, "Font.Size": 14}),
    *label("lblText", 64, 24, 320, 20, **{"WordWrap": True, "Font.Size": 10}),
    (TXT, "txtText", 64, 24, 320, 100, {"MultiLine": True, "WordWrap": True, "ScrollBars": 2, "Locked": True,
                                         "SpecialEffect": 0, "BorderStyle": 0, "BackColor": WHITE,
                                         "ForeColor": TEXT, "Font.Size": 10, "Visible": False}),
    *box("lblFootLine", 0, 80, 410, 1, LINE),
    *box("lblFoot", 0, 81, 410, 60, BAND),
    *button("b1", 100, 92, 84, kind="pri"),
    *button("b2", 190, 92, 84),
    *button("b3", 280, 92, 84),
])

FORMS = {"frmThietLap": THIETLAP, "frmMsg": MSGBOX}


def strip_accents(s):
    s = s.replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def escape_literal(content):
    return "".join(c if ord(c) < 128 else "\\u%04x" % ord(c) for c in content)


def preprocess(text, name):
    out_lines = []
    for ln, line in enumerate(text.splitlines(), 1):
        res, i, n = [], 0, len(line)
        while i < n:
            c = line[i]
            if c == '"':
                j = i + 1
                while j < n:
                    if line[j] == '"':
                        if j + 1 < n and line[j + 1] == '"':
                            j += 2
                            continue
                        break
                    j += 1
                content = line[i + 1:j]
                if any(ord(ch) > 127 for ch in content) or "\\n" in content:
                    if re.match(r"\s*(Public |Private )?Const ", line):
                        sys.exit(f"{name}:{ln}: chuỗi Unicode không dùng được trong Const")
                    res.append('U("' + escape_literal(content) + '")')
                else:
                    res.append(line[i:j + 1])
                i = j + 1
            elif c == "'":
                res.append(strip_accents(line[i:]))
                break
            else:
                res.append(c)
                i += 1
        new = "".join(res)
        if any(ord(ch) > 127 for ch in new):
            sys.exit(f"{name}:{ln}: còn ký tự Unicode ngoài chuỗi: {new}")
        if len(new) > 1000:
            sys.exit(f"{name}:{ln}: dòng quá dài ({len(new)} ký tự) sau khi mã hóa, hãy tách dòng")
        out_lines.append(new)
    return "\r\n".join(out_lines) + "\r\n"


def read_src(fname):
    with open(os.path.join(SRC, fname), encoding="utf-8") as f:
        return f.read()


def set_code(comp, code):
    cm = comp.CodeModule
    if cm.CountOfLines:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(code)


def build_workbook():
    os.makedirs(OUT_DIR, exist_ok=True)
    if os.path.exists(OUT):
        os.remove(OUT)
    xl = win32com.client.DispatchEx("Excel.Application")  # phiên Excel riêng, không đụng file đang mở
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Add()
        while wb.Worksheets.Count > 1:
            wb.Worksheets(wb.Worksheets.Count).Delete()
        vbp = wb.VBProject
        vbp.Name = "GiaDuThau"
        refs = [vbp.References.Item(i + 1).Name for i in range(vbp.References.Count)]
        if "Office" not in refs:
            vbp.References.AddFromGuid("{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}", 2, 0)

        for m in MODULES:
            comp = vbp.VBComponents.Add(1)
            comp.Name = m
            set_code(comp, preprocess(read_src(m + ".bas"), m))

        set_code(vbp.VBComponents(wb.CodeName), preprocess(read_src("ThisWorkbook.code.bas"), "ThisWorkbook"))

        for m in CLASSES:
            comp = vbp.VBComponents.Add(2)
            comp.Name = m
            set_code(comp, preprocess(read_src(m + ".cls"), m))

        for name, (fw, fh, controls) in FORMS.items():
            comp = vbp.VBComponents.Add(3)
            comp.Name = name
            comp.Properties("Width").Value = fw
            comp.Properties("Height").Value = fh
            d = comp.Designer
            d.BackColor = WHITE
            d.Font.Name = "Segoe UI"
            d.Font.Size = 9
            for prog, nm, l, t, w, h, extra in controls:
                c = d.Controls.Add(prog)
                c.Name = nm
                c.Left, c.Top, c.Width, c.Height = l, t, w, h
                c.Font.Name, c.Font.Size = "Segoe UI", 9
                for k, v in extra.items():
                    if k.startswith("Font."):
                        setattr(c.Font, k[5:], v)
                    else:
                        setattr(c, k, v)
                c.Height = h          # gán lại sau IntegralHeight / AutoSize
            set_code(comp, preprocess(read_src(name + ".code.bas"), name))

        wb.SaveAs(OUT, FileFormat=55)  # xlOpenXMLAddIn
        wb.Close(False)
    finally:
        xl.Quit()


def inject_ribbon():
    tmp = OUT + ".tmp"
    with zipfile.ZipFile(OUT) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                rel = ('<Relationship Id="rIdGDTui" '
                       'Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" '
                       'Target="customUI/customUI.xml"/>')
                data = data.decode("utf-8").replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
            zout.writestr(item, data)
        with open(os.path.join(SRC, "customUI.xml"), "rb") as f:
            zout.writestr("customUI/customUI.xml", f.read())
    shutil.move(tmp, OUT)


def build_installer():
    version = re.search(r'GDT_VERSION As String = "([^"]+)"', read_src("modUpdate.bas")).group(1)
    with open(os.path.join(ROOT, "installer", "Setup.cs"), encoding="utf-8") as f:
        code = f.read().replace("{VERSION}", version)
    cs = os.path.join(OUT_DIR, "Setup.tmp.cs")
    with open(cs, "w", encoding="utf-8") as f:
        f.write(code)
    try:
        subprocess.run([CSC, "/nologo", "/target:winexe", "/codepage:65001", "/optimize+",
                        "/out:" + SETUP, "/resource:" + OUT + ",GiaDuThau.xlam",
                        "/r:System.Windows.Forms.dll", "/win32manifest:" + MANIFEST, cs], check=True)
    finally:
        os.remove(cs)


if __name__ == "__main__":
    build_workbook()
    inject_ribbon()
    build_installer()
    print("OK:", OUT)
    print("OK:", SETUP)
