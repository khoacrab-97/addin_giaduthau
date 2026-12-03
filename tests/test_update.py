"""Kiểm thử 3: tính năng cập nhật.

- So sánh phiên bản, đọc JSON của GitHub Releases
- Gọi API thật (repo chưa có Release thì phải báo "Chưa có bản phát hành")
- Cài từ một URL: tải về <add-in>.new, đóng Excel, file add-in được thay bằng file mới

    python tests/test_update.py <url file .xlam để thử cài>
"""
import hashlib
import os
import shutil
import sys
import tempfile
import time
import urllib.request

import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLAM = os.path.join(ROOT, "build", "GiaDuThau.xlam")
A = "GiaDuThau.xlam!"
fails = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        fails.append(msg)


def md5(path):
    with open(path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def main(url):
    d = tempfile.mkdtemp()
    target = os.path.join(d, "GiaDuThau.xlam")
    shutil.copy(XLAM, target)
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.Workbooks.Open(target)
        check(xl.Run(A + "CompareVer", "v1.1.1", "1.1.0") > 0, "v1.1.1 > 1.1.0")
        check(xl.Run(A + "CompareVer", "v1.1.0", "1.1.0") == 0, "v1.1.0 = 1.1.0")
        check(xl.Run(A + "CompareVer", "v1.2.0", "1.10.0") < 0, "v1.2.0 < 1.10.0")
        js = ('{"tag_name":"v1.2.0","assets":[{"name":"a.zip","browser_download_url":"https://x/a.zip"},'
              '{"name":"GiaDuThau.xlam","browser_download_url":"https://x/v1.2.0/GiaDuThau.xlam"}]}')
        check(xl.Run(A + "JsonStr", js, "tag_name") == "v1.2.0", "đọc tag_name")
        check(xl.Run(A + "XlamUrl", js) == "https://x/v1.2.0/GiaDuThau.xlam", "lấy link file .xlam")

        xl.Run(A + "GDT_TestMode", True, 6)
        xl.Run(A + "GDT_CapNhat")
        log = xl.Run(A + "GDT_GetLog")
        print("  log:", log.strip())
        check("Chưa có bản phát hành" in log or "mới nhất" in log or "Tải và cài đặt" in log, "gọi GitHub API thành công")

        xl.Run(A + "InstallFrom", url)
        check(os.path.exists(target + ".new"), "đã tải về GiaDuThau.xlam.new")
    finally:
        xl.Quit()
    xl = None
    expected = hashlib.md5(urllib.request.urlopen(url).read()).hexdigest()
    for _ in range(30):                      # tiến trình ẩn chờ Excel nhả file rồi thay
        if not os.path.exists(target + ".new"):
            break
        time.sleep(1)
    check(not os.path.exists(target + ".new") and md5(target) == expected, "đóng Excel -> file add-in đã được thay")
    print("\nFAILED:" if fails else "\nALL PASSED", fails)


if __name__ == "__main__":
    main(sys.argv[1])
