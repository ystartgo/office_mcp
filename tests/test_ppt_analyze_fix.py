import types

from mcp_office import com_bootstrap, ppt_tools

class _Shape:
    def __init__(self, left, top, width, height, text=""):
        self.Left = left
        self.Top = top
        self.Width = width
        self.Height = height
        self.TextFrame = types.SimpleNamespace(TextRange=types.SimpleNamespace(Text=text))

class _Shapes:
    def __init__(self, arr):
        self._arr = arr
        self.Count = len(arr)
    def __call__(self, i):
        return self._arr[i-1]

class _Slide:
    def __init__(self, shapes):
        self.Shapes = _Shapes(shapes)

class _Pres:
    def __init__(self):
        self.PageSetup = types.SimpleNamespace(SlideWidth=400.0, SlideHeight=300.0)
        self._slides = [
            _Slide([_Shape(10, 10, 150, 80, "A"), _Shape(20, 20, 150, 80, "B")]),
            _Slide([_Shape(-5, 10, 50, 50, "C")])
        ]
        class _SlidesWrapper:
            def __init__(self, outer):
                self._outer = outer
                self.Count = len(outer._slides)
            def __call__(self, idx):
                return self._outer._slides[idx-1]
        self.Slides = _SlidesWrapper(self)

class _App:
    def __init__(self):
        self.Visible = False
        self.DisplayAlerts = False
        self.Presentations = types.SimpleNamespace(Open=lambda p: _Pres(), Add=lambda: _Pres())

class _Win32:
    def __init__(self):
        self.gencache = types.SimpleNamespace(EnsureDispatch=self._ensure)
    def _ensure(self, pid):
        if pid in ("PowerPoint.Application", "kwpp.Application"):
            return _App()
        raise RuntimeError("no pid")
    def Dispatch(self, pid):
        return self._ensure(pid)
    def DispatchEx(self, pid):
        return self._ensure(pid)

def _inject():
    com_bootstrap._import_win32 = lambda: _Win32()

def test_analyze_and_fix():
    _inject()
    r = ppt_tools.new(False)
    ppt_id = r["ppt_id"]
    rep = ppt_tools.analyze_layout(ppt_id)
    assert rep["slides"][0]["issues"]
    fx = ppt_tools.fix_layout(ppt_id)
    assert fx["ok"]

