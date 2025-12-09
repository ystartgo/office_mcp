from typing import Dict, Tuple
from .com_bootstrap import start_word, abs_path, OfficeError

_registry: Dict[int, Tuple[str, object]] = {}
_counter = 0

def _next_id() -> int:
    global _counter
    _counter += 1
    return _counter

def open(path: str, visible: bool = False):
    vendor, app = start_word(visible)
    p = abs_path(path)
    try:
        doc = app.Documents.Open(p)
    except Exception as e:
        raise OfficeError("無法開啟 Word/Writer 檔案") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, doc)
    return {"doc_id": obj_id, "vendor": vendor}

def new(visible: bool = False):
    vendor, app = start_word(visible)
    try:
        doc = app.Documents.Add()
    except Exception as e:
        raise OfficeError("無法建立新文件") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, doc)
    return {"doc_id": obj_id, "vendor": vendor}

def insert_text(doc_id: int, text: str, range_spec: str = "end"):
    vendor, doc = _registry.get(doc_id, (None, None))
    if not doc:
        raise OfficeError("文件識別碼不存在")
    try:
        if range_spec == "end":
            rng = doc.Content
            rng.Collapse(0)
            rng.InsertAfter(text)
        elif range_spec == "start":
            rng = doc.Content
            rng.Collapse(1)
            rng.InsertBefore(text)
        else:
            sel = doc.Application.Selection
            sel.TypeText(text)
    except Exception as e:
        raise OfficeError("插入文字失敗") from e
    return {"ok": True}

def find_replace(doc_id: int, find: str, replace: str, case_sensitive: bool = False):
    vendor, doc = _registry.get(doc_id, (None, None))
    if not doc:
        raise OfficeError("文件識別碼不存在")
    try:
        rng = doc.Content
        find_obj = rng.Find
        find_obj.ClearFormatting()
        find_obj.Text = find
        find_obj.Replacement.ClearFormatting()
        find_obj.Replacement.Text = replace
        find_obj.Forward = True
        find_obj.MatchCase = bool(case_sensitive)
        find_obj.Execute(Replace=2)
    except Exception as e:
        raise OfficeError("尋找取代失敗") from e
    return {"ok": True}

def save_as(doc_id: int, path: str):
    vendor, doc = _registry.get(doc_id, (None, None))
    if not doc:
        raise OfficeError("文件識別碼不存在")
    p = abs_path(path)
    try:
        doc.SaveAs(p)
    except Exception as e:
        raise OfficeError("另存失敗") from e
    return {"ok": True}

def get_text(doc_id: int, source: str = "document"):
    vendor, doc = _registry.get(doc_id, (None, None))
    if not doc:
        raise OfficeError("文件識別碼不存在")
    try:
        if source == "selection":
            txt = doc.Application.Selection.Text
        else:
            txt = doc.Content.Text
        return {"text": str(txt) if txt is not None else ""}
    except Exception as e:
        raise OfficeError("讀取文字失敗") from e

def export_pdf(doc_id: int, pdf_path: str):
    vendor, doc = _registry.get(doc_id, (None, None))
    if not doc:
        raise OfficeError("文件識別碼不存在")
    p = abs_path(pdf_path)
    try:
        try:
            doc.ExportAsFixedFormat(p, 17)
        except Exception:
            doc.SaveAs(p, FileFormat=17)
    except Exception as e:
        raise OfficeError("PDF 匯出失敗") from e
    return {"ok": True}

def close(doc_id: int, save_changes: bool = False):
    vendor, doc = _registry.pop(doc_id, (None, None))
    if not doc:
        return {"ok": True}
    try:
        doc.Close(SaveChanges=bool(save_changes))
    except Exception:
        pass
    return {"ok": True}

