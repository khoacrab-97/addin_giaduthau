"""Kiểm thử 4: bộ cài GiaDuThau_Setup.exe chạy /silent vào thư mục và khóa registry thử
(không đụng tới %AppData%\\Microsoft\\AddIns và cài đặt Excel thật).

    python tests/test_installer.py
"""
import hashlib
import os
import subprocess
import tempfile
import winreg

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SETUP = os.path.join(ROOT, "build", "GiaDuThau_Setup.exe")
XLAM = os.path.join(ROOT, "build", "GiaDuThau.xlam")
TEST_ROOT = r"Software\GDT_InstallerTest"
REG = TEST_ROOT + r"\Office"
fails = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        fails.append(msg)


def md5(p):
    with open(p, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def values(key_path):
    out = {}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as k:
            i = 0
            while True:
                try:
                    n, v, _ = winreg.EnumValue(k, i)
                except OSError:
                    break
                out[n] = v
                i += 1
    except FileNotFoundError:
        pass
    return out


def delete_tree(path):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            while True:
                try:
                    sub = winreg.EnumKey(k, 0)
                except OSError:
                    break
                delete_tree(path + "\\" + sub)
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
    except FileNotFoundError:
        pass


def run(d):
    p = subprocess.run([SETUP, "/silent", "/dir:" + d, "/reg:" + REG], capture_output=True, text=True)
    return p.returncode, p.stdout


def main():
    delete_tree(TEST_ROOT)
    try:
        # Office 16.0 có Excel và đã có 1 add-in khác ở OPEN; 15.0 không có Excel; "Common" không phải phiên bản
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG + r"\16.0\Excel\Options") as k:
            winreg.SetValueEx(k, "OPEN", 0, winreg.REG_SZ, '"C:\\Khac\\NNG_TienDo.xlam"')
        winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG + r"\15.0\Word").Close()
        winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG + r"\Common").Close()

        d = os.path.join(tempfile.mkdtemp(), "Thư mục AddIns")      # có dấu cách và tiếng Việt
        target = os.path.join(d, "GiaDuThau.xlam")
        code, out = run(d)
        check(code == 0, f"chạy cài đặt (mã {code}) {out.strip()!r}")
        check(os.path.exists(target) and md5(target) == md5(XLAM), "đã chép đúng file GiaDuThau.xlam")
        v16 = values(REG + r"\16.0\Excel\Options")
        check(v16.get("OPEN") == '"C:\\Khac\\NNG_TienDo.xlam"', "giữ nguyên add-in khác ở OPEN")
        check(v16.get("OPEN1") == '"' + target + '"', f"đăng ký OPEN1 = {v16.get('OPEN1')!r}")
        check(not values(REG + r"\15.0\Excel\Options"), "không ghi vào phiên bản không có Excel")

        open(target + ".new", "wb").close()                           # bản cập nhật dở dang
        code, _ = run(d)
        v16 = values(REG + r"\16.0\Excel\Options")
        check(code == 0 and sorted(v16) == ["OPEN", "OPEN1"], f"cài lại không tạo khóa trùng ({sorted(v16)})")
        check(not os.path.exists(target + ".new"), "xóa file .new còn sót")

        delete_tree(REG)
        code, _ = run(d)
        check(values(REG + r"\16.0\Excel\Options").get("OPEN") == '"' + target + '"',
              "máy chưa có khóa Office -> tạo 16.0 với OPEN")
    finally:
        delete_tree(TEST_ROOT)
    print("\nFAILED:" if fails else "\nALL PASSED", fails)


if __name__ == "__main__":
    main()
