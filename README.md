# Excel Grid

An Excel-like spreadsheet for Claude. Claude opens, reads, edits, calculates and saves your local `.xlsx`, `.xls`, `.xlsb`, `.ods` and `.csv` files, and you get a live grid where you can edit the same workbook at the same time.

- **Real formula engine.** Formulas are calculated by [HyperFormula](https://hyperformula.handsontable.com/), which covers about 400 Excel functions, cross-sheet references, and dependency recalculation.
- **Your file, not a copy.** It edits the `.xlsx` on your disk. Untouched cells are written back as they were, including rich text, hyperlinks and styles.
- **Old formats too.** `.xls` (Excel 97–2003), `.xlsb` and `.ods` open with their formulas, number formats, fills, merges and column widths. Saving writes a new `.xlsx` beside the original (`budget.xls` → `budget.xlsx`, or `budget (converted).xlsx` if that exists), so the original is never changed.
- **Live grid UI.** Formula bar, name box, sheet tabs, multi-cell selection, copy and paste (to and from Excel too, with relative references shifted), fill down and right, insert and delete rows and columns, undo and redo, bold, italic, underline, alignment, wrap, number formats, fill and text color, column resize, and a sum, average and count status bar.
- **Shared state.** What you type in the grid, Claude sees on its next read. What Claude writes appears in your grid immediately.

## Install as a Claude Code plugin

In Claude Code:

```
/plugin marketplace add oreojo27/excel-grid
/plugin install excel-grid@excel-grid
```

You need Node.js 20 or later on your PATH. Nothing else to install: `dist/server.mjs` is one bundled file.

Then ask something like *"open ~/Documents/budget.xlsx in excel-grid"*. Claude gives you a `http://127.0.0.1:…` link. In the Claude desktop app it opens in the built-in browser pane.

## Use with Claude Desktop (chat) or another MCP client

Add to the client's MCP config:

```json
{
  "mcpServers": {
    "excel-grid": { "command": "node", "args": ["/path/to/excel-grid/dist/server.mjs"] }
  }
}
```

## Use without Claude

```
node dist/server.mjs path/to/file.xlsx
```

It prints a URL; open it in any browser. A missing file is created when you save.

## Tools

| Tool | What it does |
| --- | --- |
| `open_workbook` | Open `.xlsx` / `.xls` / `.xlsb` / `.ods` / `.csv`, or create an `.xlsx`; start the grid, return its URL |
| `workbook_info` | Sheets, used ranges, unsaved flag, grid URL |
| `read_range` | Values and formulas of a range |
| `write_range` | Write values and formulas; returns any formula errors |
| `format_range` | Bold, italic, underline, number format, fill, text color, alignment, wrap, font size |
| `insert_delete` | Insert or delete rows and columns, with references adjusted |
| `manage_sheet` | Add, rename or delete sheets |
| `evaluate` | Calculate a formula without writing it |
| `undo` | Undo the last content change |
| `save_workbook` | Save, or save as another `.xlsx` / `.csv` |

## Keyboard

Arrows, Shift+Arrows, Ctrl+Arrows (jump to data edge), Enter / Tab (and Shift), Page Up / Down, Ctrl+Home / End, F2 (edit), Alt+Enter (new line in a cell), Delete, Esc, Ctrl+C / X / V, Ctrl+Z / Y, Ctrl+S, Ctrl+B / I / U, Ctrl+A, Ctrl+D (fill down), Ctrl+R (fill right), Ctrl+; (today's date). Right-click cells or headers for insert and delete.

## Limits

- **Lost on save:** charts, pivot tables, macros, and possibly images in the original file. Save to a new path if your file has them.
- **`.xls`, `.xlsb`, `.ods`:** read only, saved as `.xlsx`; saving in these formats would drop formulas, so it is refused. Bold, italic, font colors and borders from these formats are not read.
- **Not shown in the grid:** frozen panes, theme colors (colors given as theme references show as default), conditional formatting. They are kept in the file.
- **Undo** covers cell contents. Formatting changes, and inserting or deleting rows, columns or sheets, cannot be undone (they clear the undo history).
- **Recalculation on open:** cached formula results are refreshed by Excel when the file is opened, because the save sets "full calculation on load".
- **Security:** the grid server listens on `127.0.0.1` only, and every request needs a random token in the URL, so other websites cannot reach it. Anyone with the URL on your machine can edit the open workbook.

## Develop

```
npm install
npm run build   # bundles src/ into dist/server.mjs
npm test        # drives the built server over MCP stdio and its web API
```

Set `EXCEL_GRID_PORT` to pin the grid's port; otherwise a free port is chosen.

## License

GPL-3.0-only. Old formats are read with [SheetJS Community Edition](https://sheetjs.com/) 0.20.3 (Apache-2.0, installed from the SheetJS CDN because the npm copy is outdated). HyperFormula is used under its GPLv3 option (versions 3.x; version 4 is proprietary, so this project pins 3.5.0). Third-party notices for the bundled code are in `dist/server.mjs.LEGAL.txt`.
