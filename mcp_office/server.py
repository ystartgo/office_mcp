from . import word_tools, excel_tools, ppt_tools

class OfficeMCP:
    def office_word_open(self, path: str, visible: bool = False):
        return word_tools.open(path, visible)

    def office_word_new(self, visible: bool = False):
        return word_tools.new(visible)

    def office_word_insert_text(self, doc_id: int, text: str, range_spec: str = "end"):
        return word_tools.insert_text(doc_id, text, range_spec)

    def office_word_find_replace(self, doc_id: int, find: str, replace: str, case_sensitive: bool = False):
        return word_tools.find_replace(doc_id, find, replace, case_sensitive)

    def office_word_save_as(self, doc_id: int, path: str):
        return word_tools.save_as(doc_id, path)

    def office_word_export_pdf(self, doc_id: int, pdf_path: str):
        return word_tools.export_pdf(doc_id, pdf_path)

    def office_word_close(self, doc_id: int, save_changes: bool = False):
        return word_tools.close(doc_id, save_changes)

    def office_word_get_text(self, doc_id: int, source: str = "document"):
        return word_tools.get_text(doc_id, source)

    def office_excel_open(self, path: str, visible: bool = False):
        return excel_tools.open(path, visible)

    def office_excel_new(self, visible: bool = False):
        return excel_tools.new(visible)

    def office_excel_get_values(self, wb_id: int, sheet, range_spec: str):
        return excel_tools.get_values(wb_id, sheet, range_spec)

    def office_excel_get_used_range(self, wb_id: int, sheet):
        return excel_tools.get_used_range(wb_id, sheet)

    def office_excel_set_values(self, wb_id: int, sheet, range_spec: str, values):
        return excel_tools.set_values(wb_id, sheet, range_spec, values)

    def office_excel_save_as(self, wb_id: int, path: str):
        return excel_tools.save_as(wb_id, path)

    def office_excel_export_pdf(self, wb_id: int, sheet, pdf_path: str):
        return excel_tools.export_pdf(wb_id, sheet, pdf_path)

    def office_excel_close(self, wb_id: int, save_changes: bool = False):
        return excel_tools.close(wb_id, save_changes)

    def office_powerpoint_open(self, path: str, visible: bool = False):
        return ppt_tools.open(path, visible)

    def office_powerpoint_new(self, visible: bool = False):
        return ppt_tools.new(visible)

    def office_powerpoint_add_slide(self, ppt_id: int, layout: int = 12):
        return ppt_tools.add_slide(ppt_id, layout)

    def office_powerpoint_add_textbox(self, ppt_id: int, slide_index: int, text: str, x: float, y: float, w: float, h: float):
        return ppt_tools.add_textbox(ppt_id, slide_index, text, x, y, w, h)

    def office_powerpoint_save_as(self, ppt_id: int, path: str):
        return ppt_tools.save_as(ppt_id, path)

    def office_powerpoint_export_pdf(self, ppt_id: int, pdf_path: str):
        return ppt_tools.export_pdf(ppt_id, pdf_path)

    def office_powerpoint_close(self, ppt_id: int, save_changes: bool = False):
        return ppt_tools.close(ppt_id, save_changes)

    def office_powerpoint_get_slide_text(self, ppt_id: int, slide_index: int):
        return ppt_tools.get_slide_text(ppt_id, slide_index)

    def office_powerpoint_get_all_text(self, ppt_id: int):
        return ppt_tools.get_all_text(ppt_id)
    def office_powerpoint_analyze_layout(self, ppt_id: int):
        return ppt_tools.analyze_layout(ppt_id)
    def office_powerpoint_fix_layout(self, ppt_id: int, slide_index: int = None, margin: float = 10.0):
        return ppt_tools.fix_layout(ppt_id, slide_index, margin)

