# ExcelFlow Office.js Add-in Sideloading Guide

For environments where you want live task-pane access inside **Microsoft Excel Desktop** or **Microsoft Excel for the Web**:

1. **Microsoft Excel on the Web**:
   - Open your `.xlsx` workbook in Excel Online.
   - Choose **Home → Add-ins → More Add-ins → MY ADD-INS → Upload My Add-in**.
   - Select `office_addin/manifest.xml`.

2. **Microsoft Excel Desktop (Windows)** — Preferred options:
   - Option A (Full COM Live Cell Editing): Run `windows_excel_agent/excelflow_agent.py` and pair it on the Excel Connection page. This updates open workbooks silently via Windows COM (`xlwings`), works behind corporate firewalls, and supports closed `.xlsx`/`.xlsm` files.
   - Option B (Office Task Pane): Host `manifest.xml` in a Windows shared folder catalog and add that catalog under **File → Options → Trust Center → Trusted Add-in Catalogs**.
