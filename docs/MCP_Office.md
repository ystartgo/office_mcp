# 在 IDE 新增「Office MCP」與開關說明

## 新增 MCP（Office）
- 在 IDE 的 MCP 管理介面按「新增」→「自訂」，填入：
  - 名稱：`Office`
  - 指令：`powershell`
  - 參數：`-ExecutionPolicy Bypass -File scripts/office_mcp_launcher.ps1 run-stdio`
  - 工作目錄：專案根目錄
- 儲存後即可看到「Office」的 MCP 項目，使用右側開關啟用/停用。

## 開關與健康檢查
- 啟用後可執行健康檢查：
  - `powershell -ExecutionPolicy Bypass -File scripts/office_mcp_launcher.ps1 probe`（自動補足環境並列出偵測到的供應商）
  - 單項檢查：把 `probe` 改為 `probe-word`、`probe-excel`、`probe-ppt`
- 停用時 IDE 不會呼叫此 MCP；若需要完全移除，於 MCP 管理介面刪除該項目。

## 與工具方法搭配
- 啟用後，即可在程式中呼叫：
  - `OfficeMCP` 類別的方法（`office_word_*`、`office_excel_*`、`office_powerpoint_*`）
- 常見查閱：
  - Word：`office_word_get_text(doc_id, source)`
  - Excel：`office_excel_get_used_range(wb_id, sheet)`
  - PowerPoint：`office_powerpoint_get_all_text(ppt_id)`

## 疑難排解
- 若顯示無法啟動 COM，請確認：
  - 已安裝 Microsoft Office 或 WPS Office
  - WPS 版本對應 ProgID：Excel（`et`/`ket`）、Word（`kwps`）、PPT（`kwpp`）
  - 於 Anaconda 的 `office-mcp` 環境已安裝 `pywin32`

