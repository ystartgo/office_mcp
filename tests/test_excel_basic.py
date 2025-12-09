import types

from mcp_office import com_bootstrap, excel_tools

class _FakeRange:
    def __init__(self):
        self.Value = ((None,),)

class _FakeSheet:
    def __init__(self):
        self._ranges = {}
    def Range(self, spec):
        if spec not in self._ranges:
            self._ranges[spec] = _FakeRange()
        return self._ranges[spec]

class _FakeWB:
    def __init__(self):
        self._sheets = {"Sheet1": _FakeSheet()}
    def SaveAs(self, p):
        pass
    def ExportAsFixedFormat(self, t, p):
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

def test_excel_flow():
    _inject_fake()
    r = excel_tools.new(visible=False)
    wb_id = r["wb_id"]
    excel_tools.set_values(wb_id, "Sheet1", "A1:B2", [[1,2],[3,4]])
    got = excel_tools.get_values(wb_id, "Sheet1", "A1:B2")
    assert got["values"][0][0] == 1
    excel_tools.save_as(wb_id, "./tmp.xlsx")
    excel_tools.export_pdf(wb_id, "Sheet1", "./tmp.pdf")
    excel_tools.close(wb_id, True)

