import types

from mcp_office import com_bootstrap, ppt_tools

class _FakeTextRange:
    def __init__(self, t=""):
        self.Text = t

class _FakeTextFrame:
    def __init__(self, t=""):
        self.TextRange = _FakeTextRange(t)

class _FakeShape:
    def __init__(self, text=""):
        self.TextFrame = _FakeTextFrame(text)

class _FakeSlide:
    def __init__(self):
        self._shapes = [
            _FakeShape("Hello"),
            _FakeShape("World"),
        ]
        class _ShapesWrapper:
            def __init__(self, shapes):
                self._shapes = shapes
                self.Count = len(shapes)
            def __call__(self, i):
                return self._shapes[i-1]
        self.Shapes = _ShapesWrapper(self._shapes)

class _FakePres:
    def __init__(self):
        self._slides = [_FakeSlide()]
        class _SlidesWrapper:
            def __init__(self, outer):
                self._outer = outer
                self.Count = 1
            def __call__(self, idx):
                return self._outer._slides[idx-1]
            def Add(self, idx, layout):
                self.Count = idx
                slide = _FakeSlide()
                self._outer._slides.append(slide)
                return slide
        self.Slides = _SlidesWrapper(self)
    def SaveAs(self, p):
        pass
    def ExportAsFixedFormat(self, p, t):
        pass
    def Close(self):
        pass

class _FakePPTApp:
    def __init__(self):
        self.Visible = False
        self.DisplayAlerts = False
        self.Presentations = types.SimpleNamespace(Open=lambda p: _FakePres(), Add=lambda: _FakePres())

class _FakeWin32:
    def __init__(self):
        self.gencache = types.SimpleNamespace(EnsureDispatch=self._ensure)
    def _ensure(self, pid):
        if pid in ("PowerPoint.Application", "kwpp.Application"):
            return _FakePPTApp()
        raise RuntimeError("no pid")
    def Dispatch(self, pid):
        return self._ensure(pid)
    def DispatchEx(self, pid):
        return self._ensure(pid)

def _inject_fake():
    com_bootstrap._import_win32 = lambda: _FakeWin32()

def test_ppt_get_text():
    _inject_fake()
    r = ppt_tools.new(visible=False)
    ppt_id = r["ppt_id"]
    got = ppt_tools.get_slide_text(ppt_id, 1)
    assert "Hello" in got["texts"] and "World" in got["texts"]

