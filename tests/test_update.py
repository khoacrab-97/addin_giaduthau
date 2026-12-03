"""Kiểm thử 3: tính năng cập nhật.

- So sánh phiên bản, đọc JSON của GitHub Releases
- Gọi API thật của GitHub
- Cập nhật thật trong một phiên Excel riêng (không chạy PowerShell/chương trình ngoài):
  add-in đang cài tải bản mới (phục vụ từ máy chủ http cục bộ, phiên bản giả 9.9.9) về cạnh nó
  tên GiaDuThau_9.9.9.xlam, bật bản mới; bản mới tự tắt và xóa bản cũ.
- Bản mới dọn được cả bản v1.2.0 (chưa có hàm GDT_PhienBan), tải từ GitHub Releases.

Bật add-in làm Excel ghi khóa OPEN khi đóng, nên test chụp danh sách add-in trong registry trước và
khôi phục nguyên trạng sau đó.

    python tests/test_update.py
"""
import functools
import http.server
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request

import win32com.client
import pywintypes
import win32process

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import regsnap  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLAM = os.path.join(ROOT, "build", "GiaDuThau.xlam")
V120 = "https://github.com/khoacrab-97/addin_giaduthau/releases/download/v1.2.0/GiaDuThau.xlam"
fails = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        fails.append(msg)


def new_excel():
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    return xl, win32process.GetWindowThreadProcessId(xl.Hwnd)[1]


def run(xl, *args):
    """xl.Run, chờ khi Excel báo bận (vd đang chạy macro OnTime của add-in)"""
    for i in range(40):
        try:
            return xl.Run(*args)
        except pywintypes.com_error as e:
            busy = e.args[2] and e.args[2][5] == -2146777998
            if not busy or i == 39:
                raise
            time.sleep(0.25)


def quit_excel(xl, pid):
    try:
        xl.Quit()
    except Exception:
        pass
    del xl
    for _ in range(60):                      # chờ Excel thoát hẳn (lúc này Excel ghi danh sách add-in)
        out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"], capture_output=True, text=True).stdout
        if str(pid) not in out:
            return
        time.sleep(0.5)


def make_version(src, dst, ver):
    """bản sao add-in với GDT_VERSION = ver"""
    shutil.copy(src, dst)
    xl, pid = new_excel()
    try:
        wb = xl.Workbooks.Open(dst)
        cm = wb.VBProject.VBComponents("modUpdate").CodeModule
        for i in range(1, cm.CountOfLines + 1):
            if cm.Lines(i, 1).startswith("Public Const GDT_VERSION"):
                cm.ReplaceLine(i, f'Public Const GDT_VERSION As String = "{ver}"')
        wb.Save()
        wb.Close(False)
    finally:
        quit_excel(xl, pid)


def find_addin(xl, path):
    for i in range(1, xl.AddIns.Count + 1):
        a = xl.AddIns(i)
        if a.FullName.lower() == path.lower():
            return a
    return None


def wait(cond, secs=15):
    for _ in range(secs * 4):
        if cond():
            return True
        time.sleep(0.25)
    return False


def unit_tests(d):
    target = os.path.join(d, "GiaDuThau_unit.xlam")
    shutil.copy(XLAM, target)
    A = "'GiaDuThau_unit.xlam'!"
    xl, pid = new_excel()
    try:
        xl.Workbooks.Open(target)
        check(run(xl, A + "CompareVer", "v1.1.1", "1.1.0") > 0, "v1.1.1 > 1.1.0")
        check(run(xl, A + "CompareVer", "v1.1.0", "1.1.0") == 0, "v1.1.0 = 1.1.0")
        check(run(xl, A + "CompareVer", "v1.2.0", "1.10.0") < 0, "v1.2.0 < 1.10.0")
        js = ('{"tag_name":"v1.2.0","assets":[{"name":"a.zip","browser_download_url":"https://x/a.zip"},'
              '{"name":"GiaDuThau.xlam","browser_download_url":"https://x/v1.2.0/GiaDuThau.xlam"}]}')
        check(run(xl, A + "JsonStr", js, "tag_name") == "v1.2.0", "đọc tag_name")
        check(run(xl, A + "XlamUrl", js) == "https://x/v1.2.0/GiaDuThau.xlam", "lấy link file .xlam")
        run(xl, A + "GDT_TestMode", True, 6)
        run(xl, A + "GDT_CapNhat")
        log = run(xl, A + "GDT_GetLog")
        print("  log:", log.strip())
        check("mới nhất" in log or "Tải và cài đặt" in log, "gọi GitHub API thành công")
    finally:
        quit_excel(xl, pid)


def update_test(d, srv_dir, port):
    # bản đang cài: bản build hiện tại, tên khác "GiaDuThau.xlam" để không trùng add-in thật trong %AppData%
    old = os.path.join(d, "GiaDuThau_dangdung.xlam")
    shutil.copy(XLAM, old)
    make_version(XLAM, os.path.join(srv_dir, "GiaDuThau.xlam"), "9.9.9")
    url = f"http://127.0.0.1:{port}/GiaDuThau.xlam"
    new = os.path.join(d, "GiaDuThau_9.9.9.xlam")

    xl, pid = new_excel()
    try:
        xl.Workbooks.Add()
        xl.AddIns.Add(old, False).Installed = True
        A = "'GiaDuThau_dangdung.xlam'!"
        run(xl, A + "GDT_TestMode", True, 6)
        time.sleep(1)
        check(os.path.exists(old), "bản đang dùng không tự xóa chính nó")
        path = run(xl, A + "DownloadTo", url, "v9.9.9")
        check(path.lower() == new.lower() and os.path.exists(new), f"tải về cạnh add-in: {os.path.basename(path)}")
        run(xl, A + "ActivateAddin", path)
        check(wait(lambda: not os.path.exists(old)), "bản mới đã tắt và xóa bản cũ")
        a_new, a_old = find_addin(xl, new), find_addin(xl, old)
        check(a_new is not None and a_new.Installed, "bản mới đã được bật")
        check(a_old is None or not a_old.Installed, "bản cũ đã được tắt")
        check(run(xl, "'GiaDuThau_9.9.9.xlam'!GDT_PhienBan") == "9.9.9", "bản đang chạy là 9.9.9")

        # bản mới (build hiện tại) dọn bản v1.2.0 chưa có hàm GDT_PhienBan
        v120 = os.path.join(d, "GiaDuThau_v120.xlam")
        with open(v120, "wb") as f:
            f.write(urllib.request.urlopen(V120).read())
        xl.AddIns.Add(v120, False).Installed = True
        cur = os.path.join(d, "GiaDuThau_1.2.x.xlam")
        shutil.copy(XLAM, cur)
        xl.AddIns.Add(cur, False).Installed = True
        check(wait(lambda: not os.path.exists(v120)), "bản mới tắt và xóa bản v1.2.0")
        check(os.path.exists(cur), "bản mới vẫn còn")
    finally:
        quit_excel(xl, pid)


def main():
    snap = regsnap.snapshot()
    d = tempfile.mkdtemp()
    srv_dir = tempfile.mkdtemp()
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=srv_dir)
    handler.log_message = lambda *a: None
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    try:
        unit_tests(d)
        update_test(d, srv_dir, srv.server_address[1])
    finally:
        srv.shutdown()
        regsnap.restore(snap)
    check(regsnap.snapshot() == snap, "đã khôi phục danh sách add-in của Excel như trước khi test")
    print("\nFAILED:" if fails else "\nALL PASSED", fails)


if __name__ == "__main__":
    main()
