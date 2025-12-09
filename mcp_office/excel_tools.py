from typing import Dict, Tuple, List
from .com_bootstrap import start_excel, abs_path, OfficeError

_registry: Dict[int, Tuple[str, object]] = {}
_counter = 0

def _next_id() -> int:
    global _counter
    _counter += 1
    return _counter

def open(path: str, visible: bool = False):
    vendor, app = start_excel(visible)
    p = abs_path(path)
    try:
        wb = app.Workbooks.Open(p)
    except Exception as e:
        raise OfficeError("無法開啟 Excel/Spreadsheets 檔案") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, wb)
    return {"wb_id": obj_id, "vendor": vendor}

def new(visible: bool = False):
    vendor, app = start_excel(visible)
    try:
        wb = app.Workbooks.Add()
    except Exception as e:
        raise OfficeError("無法建立新活頁簿") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, wb)
    return {"wb_id": obj_id, "vendor": vendor}

def _sheet(wb, sheet):
    try:
        if isinstance(sheet, int):
            return wb.Worksheets(sheet)
        return wb.Worksheets(sheet)
    except Exception as e:
        raise OfficeError("找不到工作表") from e

def get_values(wb_id: int, sheet, range_spec: str):
    vendor, wb = _registry.get(wb_id, (None, None))
    if not wb:
        raise OfficeError("活頁簿識別碼不存在")
    try:
        ws = _sheet(wb, sheet)
        rng = ws.Range(range_spec)
        vals = rng.Value
        if not isinstance(vals, tuple):
            return {"values": [[vals]]}
        out: List[List] = []
        for row in vals:
            out.append(list(row))
        return {"values": out}
    except Exception as e:
        raise OfficeError("讀取資料失敗") from e

def get_used_range(wb_id: int, sheet):
    vendor, wb = _registry.get(wb_id, (None, None))
    if not wb:
        raise OfficeError("活頁簿識別碼不存在")
    try:
        ws = _sheet(wb, sheet)
        vals = ws.UsedRange.Value
        if not isinstance(vals, tuple):
            return {"values": [[vals]]}
        out: List[List] = []
        for row in vals:
            out.append(list(row))
        return {"values": out}
    except Exception as e:
        raise OfficeError("讀取使用範圍失敗") from e

def set_values(wb_id: int, sheet, range_spec: str, values: List[List]):
    vendor, wb = _registry.get(wb_id, (None, None))
    if not wb:
        raise OfficeError("活頁簿識別碼不存在")
    try:
        ws = _sheet(wb, sheet)
        rng = ws.Range(range_spec)
        rng.Value = tuple(tuple(row) for row in values)
    except Exception as e:
        raise OfficeError("寫入資料失敗") from e
    return {"ok": True}

def save_as(wb_id: int, path: str):
    vendor, wb = _registry.get(wb_id, (None, None))
    if not wb:
        raise OfficeError("活頁簿識別碼不存在")
    p = abs_path(path)
    try:
        wb.SaveAs(p)
    except Exception as e:
        raise OfficeError("另存失敗") from e
    return {"ok": True}

def export_pdf(wb_id: int, sheet, pdf_path: str):
    vendor, wb = _registry.get(wb_id, (None, None))
    if not wb:
        raise OfficeError("活頁簿識別碼不存在")
    p = abs_path(pdf_path)
    try:
        try:
            wb.ExportAsFixedFormat(0, p)
        except Exception:
            ws = _sheet(wb, sheet)
            ws.ExportAsFixedFormat(0, p)
    except Exception as e:
        raise OfficeError("PDF 匯出失敗") from e
    return {"ok": True}

def close(wb_id: int, save_changes: bool = False):
    vendor, wb = _registry.pop(wb_id, (None, None))
    if not wb:
        return {"ok": True}
    try:
        wb.Close(SaveChanges=bool(save_changes))
    except Exception:
        pass
    return {"ok": True}

