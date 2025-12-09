# Office MCP

- English: `README.en.md`
- 繁體中文: `README.zh-Hant.md`
- 简体中文: `README.zh-Hans.md`

See `docs/MCP_Office.md` for IDE MCP setup and PowerShell launcher.


## 兼容性與自動探測

- Microsoft Office：`Word.Application`、`Excel.Application`、`PowerPoint.Application`
- WPS Office：Writer `kwps.Application`；Spreadsheets `et.Application`（正式）/`ket.Application`（搶先）；Presentation `kwpp.Application`
- 程式會依序嘗試上述 ProgID，第一個成功者即綁定並於回傳中提供 `vendor` 欄位。

## 注意事項

- 僅支援 Windows 且需安裝對應 Office/WPS。
- 所有檔案路徑以絕對路徑處理；另存或匯出前請確認目標位置。
- 預設關閉互動提示；若需人工介入可自行開啟 `visible=True`。

