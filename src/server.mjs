// Entry point.
//   node dist/server.mjs              -> MCP server over stdio (what Claude runs)
//   node dist/server.mjs <file>       -> just the grid UI for that .xlsx/.xls/.xlsb/.ods/.csv, prints its URL
import path from 'node:path';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { Workbook } from './workbook.mjs';
import { startWeb } from './web.mjs';

const wb = new Workbook();
let uiUrl = null;
const ensureWeb = async () => (uiUrl ??= await startWeb(wb));

const cliFile = process.argv[2];
if (cliFile) {
  await wb.open(path.resolve(cliFile), { create: true });
  console.log(`Excel Grid: ${await ensureWeb()}`);
} else {
  const server = new McpServer({ name: 'excel-grid', version: '1.0.0' });
  const ok = (obj) => ({ content: [{ type: 'text', text: JSON.stringify(obj, null, 1) }] });
  const tool = (name, description, inputSchema, fn) =>
    server.registerTool(name, { description, inputSchema }, async (args) => {
      try { return ok(await fn(args)); } catch (e) { return { isError: true, content: [{ type: 'text', text: e.message }] }; }
    });
  const sheet = z.string().describe('Sheet name');

  tool('open_workbook',
    'Open a local .xlsx, .xls, .xlsb, .ods or .csv file (or create a new .xlsx) for reading and editing, and start the live grid UI. .xls, .xlsb and .ods files are converted on open: saving writes a new .xlsx beside the original (see convertedFrom/note in the result) and never changes the original. Bold, font colors and borders from those formats are not kept. Returns the sheets and a localhost URL the user can open in a browser (in Claude desktop: the browser pane) to see and edit the same workbook live. Opening replaces any workbook already open, discarding unsaved changes.',
    { path: z.string().describe('Absolute path to the file'), create: z.boolean().optional().describe('Create the file if it does not exist') },
    async ({ path: p, create }) => ({ ...(await wb.open(path.resolve(p), { create })), ui: await ensureWeb() }));

  tool('workbook_info', 'List sheets, used ranges, unsaved-changes flag, and the grid UI URL of the open workbook.', {},
    async () => ({ ...wb.summary(), ui: uiUrl }));

  tool('read_range',
    'Read cells. Returns a 2D array; formula cells come as {formula, value}. Errors come as their code, e.g. "#DIV/0!". Max 20,000 cells per call.',
    { sheet, range: z.string().describe('A1 range, e.g. "A1:D20" or "B3"') },
    ({ sheet, range }) => wb.read(sheet, range));

  tool('write_range',
    'Write a block of cells starting at top_left. Strings starting with "=" are formulas (Excel syntax, comma separators). null clears a cell. Typed strings like "50%", "$5" or "3/15/2026" become numbers with a matching format. Returns any formula errors produced. The user sees changes live in the grid. Not saved to disk until save_workbook.',
    { sheet, top_left: z.string().describe('A1 address of the top-left cell'), rows: z.array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()]))) },
    ({ sheet, top_left, rows }) => wb.write(sheet, top_left, rows));

  tool('format_range',
    'Set formatting on a range. Only the given keys change; pass null to remove one.',
    {
      sheet, range: z.string(),
      bold: z.boolean().nullable().optional(), italic: z.boolean().nullable().optional(), underline: z.boolean().nullable().optional(),
      numFmt: z.string().nullable().optional().describe('Excel number format, e.g. "$#,##0.00", "0.0%", "m/d/yyyy"'),
      fill: z.string().nullable().optional().describe('Background "#RRGGBB"'), color: z.string().nullable().optional().describe('Text "#RRGGBB"'),
      align: z.enum(['left', 'center', 'right']).nullable().optional(), wrap: z.boolean().nullable().optional(), fontSize: z.number().nullable().optional(),
    },
    ({ sheet, range, ...style }) => wb.format(sheet, range, style));

  tool('insert_delete',
    'Insert or delete whole rows or columns. Formulas referencing moved cells are updated. index is 1-based for rows; for columns pass the letter.',
    { sheet, op: z.enum(['insertRows', 'deleteRows', 'insertCols', 'deleteCols']), at: z.string().describe('Row number like "5" or column letter like "C"'), count: z.number().int().min(1).default(1) },
    ({ sheet, op, at, count }) => {
      const index = /^\d+$/.test(at) ? Number(at) - 1 : [...at.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      return wb.structure(sheet, op, index, count);
    });

  tool('manage_sheet', 'Add, rename or delete a sheet.',
    { action: z.enum(['add', 'rename', 'delete']), sheet: z.string().optional().describe('Existing sheet (rename/delete)'), name: z.string().optional().describe('New name (add/rename)') },
    ({ action, sheet: s, name }) => action === 'add' ? wb.addSheet(name) : action === 'rename' ? wb.renameSheet(s, name) : wb.deleteSheet(s));

  tool('evaluate', 'Evaluate a formula against the workbook without writing it anywhere, e.g. "=SUMIF(A:A,\\"x\\",B:B)".',
    { sheet, formula: z.string() }, ({ sheet, formula }) => wb.evaluate(sheet, formula));

  tool('undo', 'Undo the last content change (yours or the user\'s).', {}, () => wb.undo());

  tool('save_workbook',
    'Save to disk. Without path, overwrites the opened file (or, for a converted .xls/.xlsb/.ods, writes the new .xlsx). Saving as .xls, .xlsb or .ods is refused. A .csv path writes only the first sheet. Charts, pivot tables, images and macros in the original file are not preserved by the save.',
    { path: z.string().optional() }, ({ path: p }) => wb.save(p && path.resolve(p)));

  await server.connect(new StdioServerTransport());
}
