# Office MCP（Windows Microsoft Office 與 WPS 自動化）

- 透過 Python COM 在 Windows 控制 Microsoft Office（Word/Excel/PowerPoint）與金山 WPS Office。
- 提供 MCP 伺服器工具：開啟、讀寫、PDF 匯出、投影片版面分析與修正。

## 功能
- Word/Writer：開啟/新建、插入文字、尋找取代、讀取文字、儲存、匯出 PDF
- Excel/Spreadsheets：開啟/新建、讀/寫資料、讀取使用範圍、儲存、匯出 PDF
- PowerPoint/Presentation：開啟/新建、新增投影片/文字方塊、讀取文字、分析/修正版面
- 自動偵測 Office 與 WPS ProgID，並回報供應商
- 友善 Anaconda；PowerShell 啟動器可自動安裝依賴

## 安裝（Anaconda）
- `conda create -n office-mcp python=3.11`
- `conda activate office-mcp`
- `conda install -c conda-forge pywin32`

## IDE MCP 設定
- 詳見 `docs/MCP_Office.md` 使用 PowerShell 啟動器
- JSON 手動配置例使用 `scripts/office_mcp_launcher.ps1 run-stdio`

## 授權
- GPL-3.0-only（見 `LICENSE`）

