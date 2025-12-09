# Office MCP（Windows Microsoft Office 与 WPS 自动化）

- 通过 Python COM 在 Windows 控制 Microsoft Office（Word/Excel/PowerPoint）与金山 WPS Office。
- 提供 MCP 服务器工具：打开、读写、PDF 导出、幻灯片版面分析与修复。

## 功能
- Word/Writer：打开/新建、插入文本、查找替换、读取文本、保存、导出 PDF
- Excel/Spreadsheets：打开/新建、读/写数据、读取使用范围、保存、导出 PDF
- PowerPoint/Presentation：打开/新建、添加幻灯片/文本框、读取文字、分析/修复版面
- 自动检测 Office 与 WPS ProgID，并返回供应商
- 友好 Anaconda；PowerShell 启动器可自动安装依赖

## 安装（Anaconda）
- `conda create -n office-mcp python=3.11`
- `conda activate office-mcp`
- `conda install -c conda-forge pywin32`

## IDE MCP 设置
- 参见 `docs/MCP_Office.md` 使用 PowerShell 启动器
- JSON 手动配置示例使用 `scripts/office_mcp_launcher.ps1 run-stdio`

## 许可
- GPL-3.0-only（见 `LICENSE`）

