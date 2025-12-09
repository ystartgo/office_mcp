import types

from mcp_office import com_bootstrap, excel_tools

class _FakeRange:
    def __init__(self, v=None):
        self.Value = v

class _FakeSheet:
    def __init__(self):
        self._used = _FakeRange(((1,2),(3,4)))
    @property
    def UsedRange(self):
        return self._used
    def Range(self, spec):
        return _FakeRange(((5,6),(7,8)))

class _FakeWB:
    def __init__(self):
        self._sheets = {"Sheet1": _FakeSheet()}
    def SaveAs(self, p):
        pass
    def Close(self, SaveChanges=False):
        pass
    def Worksheets(self, s):
        return self._sheets[s] if not isinstance(s, int) else list(self._sheets.values())[s-1]

class _FakeExcelApp:
    def __init__(self):
        self.Visible = False
        self.DisplayAlerts = False
        self.Workbooks = types.SimpleNamespace(Open=lambda p: _FakeWB(), Add=lambda: _FakeWB())

class _FakeWin32:
    def __init__(self):
        self.gencache = types.SimpleNamespace(EnsureDispatch=self._ensure)
    def _ensure(self, pid):
        if pid in ("Excel.Application", "et.Application", "ket.Application"):
            return _FakeExcelApp()
        raise RuntimeError("no pid")
    def Dispatch(self, pid):
        return self._ensure(pid)
    def DispatchEx(self, pid):
        return self._ensure(pid)

def _inject_fake():
    com_bootstrap._import_win32 = lambda: _FakeWin32()

def test_excel_used_range():
    _inject_fake()
    r = excel_tools.new(visible=False)
    wb_id = r["wb_id"]
    got = excel_tools.get_used_range(wb_id, "Sheet1")
    assert got["values"][1][1] == 4

