## 目標與範圍
- 以 Python 實作一組 MCP 工具，能在 Windows 上呼叫桌面版 Microsoft Office（Word/Excel/PowerPoint）與金山 WPS Office（Writer/Spreadsheets/Presentation）。
- 支援：開啟/建立檔案、讀/寫內容、另存/匯出 PDF、基本格式操作與安全關閉。
- 平台限制：僅 Windows，且需已安裝對應 Office/WPS 並註冊 COM 介面。

## 架構設計
- **語言/封裝**：Python（Anaconda 環境），以 `pywin32` 控制 COM，自行封裝為 MCP 方法。
- **應用層分組**：`word_tools`、`excel_tools`、`ppt_tools`；共用層 `com_bootstrap`（ProgID 探測/啟動、錯誤轉譯、資源管理）。
- **ProgID 探測器**：依序嘗試 Office → WPS 正式版 → WPS 搶先版，動態選擇可用 COM 程式。
- **執行緒/穩定性**：使用 STA 執行緒執行 COM 呼叫；為避免 ROT 未註冊造成 GetActiveObject 失敗，必要時以最小化/重新啟用視窗方式刷新焦點再操作（僅在需連線既有視窗時）。
- **錯誤與回應**：統一例外轉為 MCP 錯誤碼/訊息；所有檔案路徑轉為絕對路徑；預設關閉互動提示（`DisplayAlerts=False`）。

## MCP 工具介面（方法）
- **Word/Writer**
  - `office_word_open(path, visible)` → `doc_id`
  - `office_word_new(visible)` → `doc_id`
  - `office_word_insert_text(doc_id, text, range_spec)`
  - `office_word_find_replace(doc_id, find, replace, case_sensitive)`
  - `office_word_save_as(doc_id, path)`；`office_word_export_pdf(doc_id, pdf_path)`
  - `office_word_close(doc_id, save_changes)`
- **Excel/Spreadsheets**
  - `office_excel_open(path, visible)` → `wb_id`
  - `office_excel_new(visible)` → `wb_id`
  - `office_excel_get_values(wb_id, sheet, range_spec)` → `values`
  - `office_excel_set_values(wb_id, sheet, range_spec, values)`
  - `office_excel_save_as(wb_id, path)`；`office_excel_export_pdf(wb_id, sheet, pdf_path)`
  - `office_excel_close(wb_id, save_changes)`
- **PowerPoint/Presentation**
  - `office_powerpoint_open(path, visible)` → `ppt_id`
  - `office_powerpoint_new(visible)` → `ppt_id`
  - `office_powerpoint_add_slide(ppt_id, layout)`
  - `office_powerpoint_add_textbox(ppt_id, slide_index, text, x, y, w, h)`
  - `office_powerpoint_save_as(ppt_id, path)`；`office_powerpoint_export_pdf(ppt_id, pdf_path)`
  - `office_powerpoint_close(ppt_id, save_changes)`
- **通用**：`office_quit(app)`（整體關閉）、物件生命週期管理與清理。

## 兼容性與 ProgID 探測
- **Microsoft Office**：`Word.Application`、`Excel.Application`、`PowerPoint.Application`。
- **WPS Office**：Writer：`kwps.Application`；Spreadsheets：`et.Application`（正式版）/`ket.Application`（搶先版）；Presentation：`kwpp.Application`。
- **探測策略**：每類應用依序嘗試上述 ProgID，第一個成功者即綁定；在回應中回報實際供應商（Office/WPS）以利除錯。
- 參考：WPS ProgID 啟動方式與版本差異（ket/et/kwps/kwpp）[1][2]。

## 安裝與環境（Anaconda）
- 建立環境：
  - `conda create -n office-mcp python=3.11`
  - `conda activate office-mcp`
  - `conda install -c conda-forge pywin32`
  - （選用）`pip install comtypes`
- 更新/卸載：
  - 更新：`conda update pywin32`
  - 卸載：`conda remove pywin32` 或移除整個環境 `conda remove -n office-mcp --all`

## 安全與權限
- 預設以絕對路徑操作，避免不明相對路徑。
- 關閉互動提示與巨集自動執行；不讀取外部機敏設定；不回傳檔案內容以外的敏感資訊。
- 檔案操作前檢查存在性與覆蓋風險；PDF 匯出採固定格式 API（Word：`SaveAs`/`ExportAsFixedFormat`；Excel/PPT：`ExportAsFixedFormat`）。

## 驗證與測試
- 建立範例檔：`.docx/.xlsx/.pptx` 與空白新建流程；測試開啟、插入文字/資料、儲存、匯出 PDF、關閉。
- 回報供應商（Office/WPS）與 ProgID；在 WPS 正式/搶先版皆做探測測試。
- 針對 ROT 註冊問題，僅在需接管既有視窗時進行最小化/重新啟用驗證（參考文獻示例）。

## 交付物
- 原始碼目錄：`mcp_office/`（`com_bootstrap.py`、`word_tools.py`、`excel_tools.py`、`ppt_tools.py`）。
- 啟動入口：`server.py`（載入 MCP 工具並提供方法）。
- 使用說明與安裝文件：`README.md`（Anaconda 指令、範例呼叫）。
- 範例腳本與簡易測試。

## 風險與限制
- WPS 不同版本的 COM 功能覆蓋度可能不一致；部分 VBA/格式 API 與 Office 不完全相同。
- 需本機已安裝對應應用且 COM 註冊完整；企業環境可能因安全設定限制巨集/自動化能力。
- 只能在 Windows 上運作。

## 參考資料
- [1] WPS/Office COM 啟動方式與 ProgID（ket/et/kwps/kwpp）示例：https://blog.csdn.net/qq_39147299/article/details/134350168
- [2] WPS Excel/Word COM 啟動差異與注意事項：https://blog.csdn.net/qq_41703291/article/details/88411587
- [3] Python 控制 MS Office via COM 概述：https://pbpython.com/windows-com.html
- [4] ROT/焦點與已開啟應用連接技巧示例：https://kbarik.wordpress.com/2020/01/17/automate-ms-office-applications-using-python-win32com-module/

—
請確認此計畫；確認後我將開始實作 MCP 工具、撰寫測試並提供範例程式。