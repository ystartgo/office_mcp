from typing import List
from mcp.server.fastmcp import FastMCP
from .server import OfficeMCP

mcp = FastMCP("Office", json_response=True)
svc = OfficeMCP()

@mcp.tool()
def word_open(path: str, visible: bool = False) -> dict:
    return svc.office_word_open(path, visible)

@mcp.tool()
def word_new(visible: bool = False) -> dict:
    return svc.office_word_new(visible)

@mcp.tool()
def word_get_text(doc_id: int, source: str = "document") -> dict:
    return svc.office_word_get_text(doc_id, source)

@mcp.tool()
def word_insert_text(doc_id: int, text: str, range_spec: str = "end") -> dict:
    return svc.office_word_insert_text(doc_id, text, range_spec)

@mcp.tool()
def word_save_as(doc_id: int, path: str) -> dict:
    return svc.office_word_save_as(doc_id, path)

@mcp.tool()
def word_export_pdf(doc_id: int, pdf_path: str) -> dict:
    return svc.office_word_export_pdf(doc_id, pdf_path)

@mcp.tool()
def word_close(doc_id: int, save_changes: bool = False) -> dict:
    return svc.office_word_close(doc_id, save_changes)

@mcp.tool()
def excel_open(path: str, visible: bool = False) -> dict:
    return svc.office_excel_open(path, visible)

@mcp.tool()
def excel_new(visible: bool = False) -> dict:
    return svc.office_excel_new(visible)

@mcp.tool()
def excel_get_values(wb_id: int, sheet: str, range_spec: str) -> dict:
    return svc.office_excel_get_values(wb_id, sheet, range_spec)

@mcp.tool()
def excel_get_used_range(wb_id: int, sheet: str) -> dict:
    return svc.office_excel_get_used_range(wb_id, sheet)

@mcp.tool()
def excel_set_values(wb_id: int, sheet: str, range_spec: str, values: List[List]) -> dict:
    return svc.office_excel_set_values(wb_id, sheet, range_spec, values)

@mcp.tool()
def excel_save_as(wb_id: int, path: str) -> dict:
    return svc.office_excel_save_as(wb_id, path)

@mcp.tool()
def excel_export_pdf(wb_id: int, sheet: str, pdf_path: str) -> dict:
    return svc.office_excel_export_pdf(wb_id, sheet, pdf_path)

@mcp.tool()
def excel_close(wb_id: int, save_changes: bool = False) -> dict:
    return svc.office_excel_close(wb_id, save_changes)

@mcp.tool()
def ppt_open(path: str, visible: bool = False) -> dict:
    return svc.office_powerpoint_open(path, visible)

@mcp.tool()
def ppt_new(visible: bool = False) -> dict:
    return svc.office_powerpoint_new(visible)

@mcp.tool()
def ppt_add_slide(ppt_id: int, layout: int = 12) -> dict:
    return svc.office_powerpoint_add_slide(ppt_id, layout)

@mcp.tool()
def ppt_add_textbox(ppt_id: int, slide_index: int, text: str, x: float, y: float, w: float, h: float) -> dict:
    return svc.office_powerpoint_add_textbox(ppt_id, slide_index, text, x, y, w, h)

@mcp.tool()
def ppt_get_slide_text(ppt_id: int, slide_index: int) -> dict:
    return svc.office_powerpoint_get_slide_text(ppt_id, slide_index)

@mcp.tool()
def ppt_get_all_text(ppt_id: int) -> dict:
    return svc.office_powerpoint_get_all_text(ppt_id)

@mcp.tool()
def ppt_analyze_layout(ppt_id: int) -> dict:
    return svc.office_powerpoint_analyze_layout(ppt_id)

@mcp.tool()
def ppt_fix_layout(ppt_id: int, slide_index: int | None = None, margin: float = 10.0) -> dict:
    return svc.office_powerpoint_fix_layout(ppt_id, slide_index, margin)

@mcp.tool()
def ppt_save_as(ppt_id: int, path: str) -> dict:
    return svc.office_powerpoint_save_as(ppt_id, path)

@mcp.tool()
def ppt_export_pdf(ppt_id: int, pdf_path: str) -> dict:
    return svc.office_powerpoint_export_pdf(ppt_id, pdf_path)

@mcp.tool()
def ppt_close(ppt_id: int, save_changes: bool = False) -> dict:
    return svc.office_powerpoint_close(ppt_id, save_changes)

if __name__ == "__main__":
    mcp.run(transport="stdio")

