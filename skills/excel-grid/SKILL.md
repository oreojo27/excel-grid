---
name: excel-grid
description: Open, view, edit and save local Excel (.xlsx, .xls, .xlsb), OpenDocument (.ods) or CSV files with the excel-grid tools and its live grid UI. Use when the user wants to look at or change a spreadsheet file on their machine, or asks for an Excel viewer or editor.
---

# Working with spreadsheets through excel-grid

1. Call `open_workbook` with the file's absolute path (`create: true` for a new file).
   It returns the sheets and a `ui` URL.
2. Show the user the grid: open the `ui` URL in a browser. In Claude's desktop app, open it in the built-in browser pane.
   The user can click, type, copy and paste there like in Excel, while you work through the tools. Both of you see each other's edits live.
3. Read before you change: `read_range` on the cells you will touch. The user may have edited them in the grid.
4. Write with `write_range`. Formulas are strings that start with `=`, in Excel syntax.
   Check the `errors` it returns, and fix any formula that produced one.
5. Nothing reaches the disk until `save_workbook`. Ask before you overwrite the user's original file if they did not ask you to save.

Limits to tell the user about when relevant:
- .xls, .xlsb and .ods files open converted: saving writes a new .xlsx (the result's `file`) and leaves the original alone. Tell the user the new file's name. Their bold, font colors and borders are not read.
- Saving keeps cell values, formulas, number formats, fonts, fills, borders, alignment, column widths, merged cells and data validation.
- Charts, pivot tables, images and macros in the original file may be lost on save. Suggest saving to a new path if the file has them.
- Formulas are calculated by HyperFormula, which covers about 400 Excel functions. A function it does not know shows `#NAME?`.
