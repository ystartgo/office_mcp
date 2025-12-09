from typing import Dict, Tuple
from .com_bootstrap import start_powerpoint, abs_path, OfficeError

_registry: Dict[int, Tuple[str, object]] = {}
_counter = 0

def _next_id() -> int:
    global _counter
    _counter += 1
    return _counter

def open(path: str, visible: bool = False):
    vendor, app = start_powerpoint(visible)
    p = abs_path(path)
    try:
        pres = app.Presentations.Open(p)
    except Exception as e:
        raise OfficeError("無法開啟 PowerPoint/Presentation 檔案") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, pres)
    return {"ppt_id": obj_id, "vendor": vendor}

def new(visible: bool = False):
    vendor, app = start_powerpoint(visible)
    try:
        pres = app.Presentations.Add()
    except Exception as e:
        raise OfficeError("無法建立新簡報") from e
    obj_id = _next_id()
    _registry[obj_id] = (vendor, pres)
    return {"ppt_id": obj_id, "vendor": vendor}

def add_slide(ppt_id: int, layout: int = 12):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        idx = pres.Slides.Count + 1
        slide = pres.Slides.Add(idx, layout)
        return {"slide_index": idx}
    except Exception as e:
        raise OfficeError("新增投影片失敗") from e

def add_textbox(ppt_id: int, slide_index: int, text: str, x: float, y: float, w: float, h: float):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        slide = pres.Slides(slide_index)
        shape = slide.Shapes.AddTextbox(1, x, y, w, h)
        shape.TextFrame.TextRange.Text = text
    except Exception as e:
        raise OfficeError("新增文字方塊失敗") from e
    return {"ok": True}

def save_as(ppt_id: int, path: str):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    p = abs_path(path)
    try:
        pres.SaveAs(p)
    except Exception as e:
        raise OfficeError("另存失敗") from e
    return {"ok": True}

def export_pdf(ppt_id: int, pdf_path: str):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    p = abs_path(pdf_path)
    try:
        pres.ExportAsFixedFormat(p, 2)
    except Exception as e:
        raise OfficeError("PDF 匯出失敗") from e
    return {"ok": True}

def close(ppt_id: int, save_changes: bool = False):
    vendor, pres = _registry.pop(ppt_id, (None, None))
    if not pres:
        return {"ok": True}
    try:
        pres.Close()
    except Exception:
        pass
    return {"ok": True}

def _rect(shape):
    try:
        return float(shape.Left), float(shape.Top), float(shape.Width), float(shape.Height)
    except Exception:
        return None

def _intersect(r1, r2):
    x1, y1, w1, h1 = r1
    x2, y2, w2, h2 = r2
    if x1 >= x2 + w2 or x2 >= x1 + w1:
        return False
    if y1 >= y2 + h2 or y2 >= y1 + h1:
        return False
    return True

def analyze_layout(ppt_id: int):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        sw = pres.PageSetup.SlideWidth if hasattr(pres, "PageSetup") else 960.0
        sh = pres.PageSetup.SlideHeight if hasattr(pres, "PageSetup") else 540.0
        report = []
        for idx in range(1, pres.Slides.Count + 1):
            slide = pres.Slides(idx)
            issues = []
            rects = []
            for i in range(1, slide.Shapes.Count + 1):
                s = slide.Shapes(i)
                r = _rect(s)
                if not r:
                    continue
                rects.append((i, r))
                x, y, w, h = r
                if x < 0 or y < 0 or x + w > sw or y + h > sh:
                    issues.append({"type": "outside", "shape": i, "rect": [x, y, w, h], "suggest": "移回版面內"})
            for a in range(len(rects)):
                for b in range(a + 1, len(rects)):
                    i1, r1 = rects[a]
                    i2, r2 = rects[b]
                    if _intersect(r1, r2):
                        issues.append({"type": "overlap", "shapes": [i1, i2]})
            report.append({"slide_index": idx, "issues": issues})
        return {"slides": report, "slide_size": [sw, sh]}
    except Exception as e:
        raise OfficeError("版面分析失敗") from e

def fix_layout(ppt_id: int, slide_index: int = None, margin: float = 10.0):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        sw = pres.PageSetup.SlideWidth if hasattr(pres, "PageSetup") else 960.0
        sh = pres.PageSetup.SlideHeight if hasattr(pres, "PageSetup") else 540.0
        targets = range(1, pres.Slides.Count + 1) if slide_index is None else [slide_index]
        moved = []
        for idx in targets:
            slide = pres.Slides(idx)
            rects = []
            for i in range(1, slide.Shapes.Count + 1):
                s = slide.Shapes(i)
                r = _rect(s)
                if not r:
                    continue
                x, y, w, h = r
                nx = max(margin, min(sw - w - margin, x))
                ny = max(margin, min(sh - h - margin, y))
                if nx != x:
                    s.Left = nx
                if ny != y:
                    s.Top = ny
                rects.append((i, (nx, ny, w, h), s))
            for a in range(len(rects)):
                for b in range(a + 1, len(rects)):
                    i1, r1, s1 = rects[a]
                    i2, r2, s2 = rects[b]
                    if _intersect(r1, r2):
                        s2.Left = float(s2.Left) + 20.0
                        s2.Top = float(s2.Top) + 20.0
                        moved.append({"slide_index": idx, "shapes": [i1, i2]})
        return {"ok": True, "moved": moved}
    except Exception as e:
        raise OfficeError("版面自動修正失敗") from e

def get_slide_text(ppt_id: int, slide_index: int):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        slide = pres.Slides(slide_index)
        texts = []
        for i in range(1, slide.Shapes.Count + 1):
            shp = slide.Shapes(i)
            try:
                txt = shp.TextFrame.TextRange.Text
                if txt:
                    texts.append(str(txt))
            except Exception:
                continue
        return {"texts": texts}
    except Exception as e:
        raise OfficeError("讀取投影片文字失敗") from e

def get_all_text(ppt_id: int):
    vendor, pres = _registry.get(ppt_id, (None, None))
    if not pres:
        raise OfficeError("簡報識別碼不存在")
    try:
        res = []
        for idx in range(1, pres.Slides.Count + 1):
            t = get_slide_text(ppt_id, idx)
            res.append({"slide_index": idx, "texts": t["texts"]})
        return {"slides": res}
    except Exception as e:
        raise OfficeError("讀取簡報所有文字失敗") from e

