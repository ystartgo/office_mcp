# Office MCP (Windows Office & WPS Automation)

- Automate Microsoft Office (Word/Excel/PowerPoint) and WPS Office via Python COM on Windows.
- Provides MCP server tools to open, read, write, export PDF, and analyze PowerPoint layouts.

## Features
- Word/Writer: open/new, insert text, find/replace, get text, save, export PDF
- Excel/Spreadsheets: open/new, get/set values, get used range, save, export PDF
- PowerPoint/Presentation: open/new, add slide/textbox, get slide/all texts, analyze/fix layout
- Auto-detect Office vs WPS ProgID and return vendor information
- Anaconda-friendly environment bootstrap; PowerShell launcher auto-installs dependencies

## Installation (Anaconda)
- `conda create -n office-mcp python=3.11`
- `conda activate office-mcp`
- `conda install -c conda-forge pywin32`

## IDE MCP Setup
- See `docs/MCP_Office.md` for PowerShell launcher usage
- JSON manual config example uses `scripts/office_mcp_launcher.ps1 run-stdio`

## License
- GPL-3.0-only (see `LICENSE`)

