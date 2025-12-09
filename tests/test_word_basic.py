import types

from mcp_office import com_bootstrap, word_tools

class _FakeSelection:
    def __init__(self):
        self._text = ""
    def TypeText(self, t):
        self._text += t

class _FakeRange:
    def __init__(self):
        self._text = ""
    def Collapse(self, d):
        pass
    def InsertAfter(self, t):
        self._text += t
    def InsertBefore(self, t):
        self._text = t + self._text
    @property
    def Find(self):
        return self
    def ClearFormatting(self):
        pass
    @property
    def Replacement(self):
        return self
    @property
    def Text(self):
        return self._text
    @Text.setter
    def Text(self, v):
        self._text = v
    def Execute(self, Replace=0):
        self._text = self._text.replace(self.Text, self.Replacement.Text)

class _FakeDoc:
    def __init__(self, app):
        self.Application = app
        self._content = _FakeRange()
    @property
    def Content(self):
        return self._content
    def SaveAs(self, p):
        pass
    def ExportAsFixedFormat(self, p, fmt):
        pass
    def Close(self, SaveChanges=False):
        pass

class _FakeWordApp:
    def __init__(self):
        self.Visible = False
        self.DisplayAlerts = False
        self.Selection = _FakeSelection()
        self.Documents = types.SimpleNamespace(Open=lambda p: _FakeDoc(self), Add=lambda: _FakeDoc(self))

class _FakeWin32:
    def __init__(self):
        self.gencache = types.SimpleNamespace(EnsureDispatch=self._ensure)
    def _ensure(self, pid):
        if pid in ("Word.Application", "kwps.Application"):
            return _FakeWordApp()
        raise RuntimeError("no pid")
    def Dispatch(self, pid):
        return self._ensure(pid)
    def DispatchEx(self, pid):
        return self._ensure(pid)

def _inject_fake():
    com_bootstrap._import_win32 = lambda: _FakeWin32()

def test_word_flow():
    _inject_fake()
    r = word_tools.new(visible=False)
    doc_id = r["doc_id"]
    word_tools.insert_text(doc_id, "abc", "end")
    word_tools.find_replace(doc_id, "a", "A", False)
    word_tools.save_as(doc_id, "./tmp.docx")
    word_tools.export_pdf(doc_id, "./tmp.pdf")
    word_tools.close(doc_id, True)

