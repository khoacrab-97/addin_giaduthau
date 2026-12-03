"""Chụp và khôi phục danh sách add-in của Excel trong registry (HKCU\\Software\\Microsoft\\Office\\<phiên bản>\\Excel):
các giá trị OPEN/OPENn trong Options và toàn bộ Add-in Manager.

Test bộ cài / cập nhật phải bật add-in thật qua Excel, nên chụp trước khi chạy và khôi phục sau khi
phiên Excel thử đã thoát hẳn, để cài đặt Excel của máy không bị đổi.
"""
import re
import winreg

OFFICE = r"Software\Microsoft\Office"
HK = winreg.HKEY_CURRENT_USER


def _versions():
    out = []
    with winreg.OpenKey(HK, OFFICE) as k:
        i = 0
        while True:
            try:
                v = winreg.EnumKey(k, i)
            except OSError:
                break
            i += 1
            if re.fullmatch(r"\d+\.\d+", v):
                try:
                    winreg.OpenKey(HK, OFFICE + "\\" + v + r"\Excel").Close()
                    out.append(v)
                except FileNotFoundError:
                    pass
    return out


def _keys():
    for v in _versions():
        base = OFFICE + "\\" + v + r"\Excel"
        yield base + r"\Options", lambda n: re.fullmatch(r"OPEN\d*", n, re.I)
        yield base + r"\Add-in Manager", lambda n: True


def _read(path, keep):
    out = {}
    try:
        with winreg.OpenKey(HK, path) as k:
            i = 0
            while True:
                try:
                    n, val, typ = winreg.EnumValue(k, i)
                except OSError:
                    break
                i += 1
                if keep(n):
                    out[n] = (val, typ)
    except FileNotFoundError:
        return None
    return out


def snapshot():
    return {path: _read(path, keep) for path, keep in _keys()}


def values(path):
    """{tên: giá trị} các giá trị add-in hiện có ở khóa path"""
    for p, keep in _keys():
        if p == path:
            return {n: v for n, (v, _) in (_read(p, keep) or {}).items()}
    return {}


def restore(snap):
    for path, keep in _keys():
        old = snap.get(path)
        cur = _read(path, keep)
        if cur is None:
            continue
        with winreg.OpenKey(HK, path, 0, winreg.KEY_SET_VALUE) as k:
            for n in cur:
                if old is None or n not in old:
                    winreg.DeleteValue(k, n)
            for n, (val, typ) in (old or {}).items():
                winreg.SetValueEx(k, n, 0, typ, val)


def options_path():
    return OFFICE + "\\" + _versions()[-1] + r"\Excel\Options"


def manager_path():
    return OFFICE + "\\" + _versions()[-1] + r"\Excel\Add-in Manager"
