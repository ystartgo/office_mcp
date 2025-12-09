import types

from mcp_office import com_bootstrap, excel_tools

class _FakeExcelApp:
    def __init__(self):
        self.Visible = False
        self.DisplayAlerts = False
        self.Workbooks = types.SimpleNamespace(Open=lambda p: object(), Add=lambda: object())

class _FakeWin32:
    def __init__(self):
        self.gencache = types.SimpleNamespace(EnsureDispatch=self._ensure)
    def _ensure(self, pid):
        if pid == "ket.Application":
            return _FakeExcelApp()
        raise RuntimeError("no pid")
    def Dispatch(self, pid):
        return self._ensure(pid)
    def DispatchEx(self, pid):
        return self._ensure(pid)

def _inject_fake():
    com_bootstrap._import_win32 = lambda: _FakeWin32()

def test_ket_probe():
    _inject_fake()
    r = excel_tools.new(visible=False)
    assert r["vendor"] == "wps"

