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
CSC = os.path.join(os.environ["WINDIR"], "Microsoft.NET", "Framework64", "v4.0.30319", "csc.exe")

MODULES = ["modUtil", "modConfig", "modBangGia", "modPhanTich", "modUpdate", "modRibbon"]
FORM = "frmThietLap"

# (ProgID, name, left, top, width, height, extra properties)
FORM_W, FORM_H = 646, 518
CONTROLS = [
    ("Forms.ListBox.1", "lstCols", 6, 6, 520, 250, {}),
    ("Forms.CommandButton.1", "btnLen", 534, 6, 100, 24, {}),
    ("Forms.CommandButton.1", "btnXuong", 534, 34, 100, 24, {}),
    ("Forms.CommandButton.1", "btnXoa", 534, 68, 100, 24, {}),
    ("Forms.CommandButton.1", "btnMacDinh", 534, 102, 100, 36, {"WordWrap": True}),
    ("Forms.Label.1", "lblMa", 6, 266, 42, 16, {}),
    ("Forms.TextBox.1", "txtMa", 50, 264, 70, 18, {}),
    ("Forms.Label.1", "lblNhom", 130, 266, 34, 16, {}),
    ("Forms.TextBox.1", "txtNhom", 166, 264, 110, 18, {}),
    ("Forms.Label.1", "lblLoai", 286, 266, 28, 16, {}),
    ("Forms.ComboBox.1", "cboLoai", 316, 264, 100, 18, {"Style": 2}),
    ("Forms.Label.1", "lblHeSo", 426, 266, 34, 16, {}),
    ("Forms.TextBox.1", "txtHeSo", 462, 264, 60, 18, {}),
    ("Forms.Label.1", "lblDoRong", 534, 266, 44, 16, {}),
    ("Forms.TextBox.1", "txtDoRong", 580, 264, 54, 18, {}),
    ("Forms.CheckBox.1", "chkTong", 50, 288, 150, 18, {}),
    ("Forms.CheckBox.1", "chkDonGia", 206, 288, 260, 18, {}),
    ("Forms.Label.1", "lblTieuDe", 6, 314, 42, 16, {}),
    ("Forms.TextBox.1", "txtTieuDe", 50, 312, 290, 46,
     {"MultiLine": True, "EnterKeyBehavior": True, "WordWrap": True, "ScrollBars": 2}),
    ("Forms.Label.1", "lblDinhDang", 348, 314, 70, 16, {}),
    ("Forms.TextBox.1", "txtDinhDang", 420, 312, 214, 18, {}),
    ("Forms.Label.1", "lblCT", 6, 366, 44, 28, {"WordWrap": True}),
    ("Forms.TextBox.1", "txtCT", 50, 364, 584, 20, {}),
    ("Forms.Label.1", "lblChen", 50, 392, 80, 16, {}),
    ("Forms.ComboBox.1", "cboChen", 132, 390, 120, 18, {"Style": 2}),
    ("Forms.CommandButton.1", "btnChen", 256, 389, 56, 20, {}),
    ("Forms.Label.1", "lblHint", 50, 414, 584, 40, {"WordWrap": True, "ForeColor": 0x555555}),
    ("Forms.CommandButton.1", "btnThem", 6, 460, 100, 26, {}),
    ("Forms.CommandButton.1", "btnCapNhat", 112, 460, 100, 26, {}),
    ("Forms.CommandButton.1", "btnApDung", 420, 460, 110, 26, {}),
    ("Forms.CommandButton.1", "btnDong", 536, 460, 98, 26, {}),
]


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

        comp = vbp.VBComponents.Add(3)
        comp.Name = FORM
        comp.Properties("Width").Value = FORM_W
        comp.Properties("Height").Value = FORM_H
        d = comp.Designer
        d.Font.Name = "Tahoma"
        d.Font.Size = 9
        for prog, nm, l, t, w, h, extra in CONTROLS:
            c = d.Controls.Add(prog)
            c.Name = nm
            c.Left, c.Top, c.Width, c.Height = l, t, w, h
            for k, v in extra.items():
                setattr(c, k, v)
        set_code(comp, preprocess(read_src(FORM + ".code.bas"), FORM))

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
                        "/r:System.Windows.Forms.dll", cs], check=True)
    finally:
        os.remove(cs)


if __name__ == "__main__":
    build_workbook()
    inject_ribbon()
    build_installer()
    print("OK:", OUT)
    print("OK:", SETUP)
