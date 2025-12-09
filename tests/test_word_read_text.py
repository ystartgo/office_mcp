import types

from mcp_office import com_bootstrap, word_tools

class _FakeSelection:
    def __init__(self):
        self.Text = ""

class _FakeRange:
    def __init__(self):
        self.Text = ""
    def Collapse(self, d):
        pass
    def InsertAfter(self, t):
        self.Text += t

class _FakeDoc:
    def __init__(self, app):
        self.Application = app
        self.Content = _FakeRange()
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

def test_word_get_text_document():
    _inject_fake()
    r = word_tools.new(visible=False)
    doc_id = r["doc_id"]
    word_tools.insert_text(doc_id, "hello", "end")
    got = word_tools.get_text(doc_id, "document")
    assert got["text"].endswith("hello")

