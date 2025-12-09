import os
import sys

class OfficeError(Exception):
    pass

def _import_win32():
    try:
        import win32com.client as win32
        return win32
    except Exception as e:
        raise OfficeError("未安裝或載入 pywin32，請在 Anaconda 環境安裝 pywin32") from e

def abs_path(path: str) -> str:
    if not path:
        raise OfficeError("路徑不可為空")
    p = os.path.abspath(path)
    return p

def _ensure_dispatch(win32, prog_id: str):
    try:
        return win32.gencache.EnsureDispatch(prog_id)
    except Exception:
        try:
            return win32.Dispatch(prog_id)
        except Exception:
            return win32.DispatchEx(prog_id)

def _try_progids(prog_ids):
    win32 = _import_win32()
    last_err = None
    for vendor, pid in prog_ids:
        try:
            app = _ensure_dispatch(win32, pid)
            return vendor, app
        except Exception as e:
            last_err = e
            continue
    raise OfficeError("無法啟動任何可用的 Office/WPS COM 介面") from last_err

def start_word(visible: bool = False):
    vendor, app = _try_progids([
        ("office", "Word.Application"),
        ("wps", "kwps.Application"),
    ])
    try:
        app.DisplayAlerts = False
    except Exception:
        pass
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return vendor, app

def start_excel(visible: bool = False):
    vendor, app = _try_progids([
        ("office", "Excel.Application"),
        ("wps", "et.Application"),
        ("wps", "ket.Application"),
    ])
    try:
        app.DisplayAlerts = False
    except Exception:
        pass
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return vendor, app

def start_powerpoint(visible: bool = False):
    vendor, app = _try_progids([
        ("office", "PowerPoint.Application"),
        ("wps", "kwpp.Application"),
    ])
    try:
        app.DisplayAlerts = False
    except Exception:
        pass
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return vendor, app

def close_app(app):
    try:
        app.Quit()
    except Exception:
        try:
            app.Application.Quit()
        except Exception:
            pass

