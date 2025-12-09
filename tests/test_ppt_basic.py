import types

from mcp_office import com_bootstrap, ppt_tools

class _FakeShape:
    def __init__(self):
        self.TextFrame = types.SimpleNamespace(TextRange=types.SimpleNamespace(Text=""))

class _FakeSlide:
    def __init__(self):
        self.Shapes = types.SimpleNamespace(AddTextbox=lambda t,x,y,w,h: _FakeShape())

class _FakePres:
    def __init__(self):
        self._slides = []
        class _SlidesWrapper:
            def __init__(self, outer):
                self._outer = outer
                self.Count = 0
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

def test_ppt_flow():
    _inject_fake()
    r = ppt_tools.new(visible=False)
    ppt_id = r["ppt_id"]
    s = ppt_tools.add_slide(ppt_id)
    ppt_tools.add_textbox(ppt_id, s["slide_index"], "hello", 10, 10, 100, 20)
    ppt_tools.save_as(ppt_id, "./tmp.pptx")
    ppt_tools.export_pdf(ppt_id, "./tmp.pdf")
    ppt_tools.close(ppt_id, True)

