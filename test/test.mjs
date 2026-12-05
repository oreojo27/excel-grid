// End-to-end check: drive the built MCP server over stdio, then hit its web API.
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import assert from 'node:assert';
import os from 'node:os';
import path from 'node:path';
import fs from 'node:fs';

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'excel-grid-'));
const file = path.join(dir, 'budget.xlsx');
const client = new Client({ name: 'test', version: '1' });
await client.connect(new StdioClientTransport({ command: process.execPath, args: [new URL('../dist/server.mjs', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')] }));
const call = async (name, args = {}) => {
  const r = await client.callTool({ name, arguments: args });
  if (r.isError) throw new Error(`${name}: ${r.content[0].text}`);
  return JSON.parse(r.content[0].text);
};

const tools = (await client.listTools()).tools.map(t => t.name);
assert.deepEqual(tools.sort(), ['evaluate', 'format_range', 'insert_delete', 'manage_sheet', 'open_workbook', 'read_range', 'save_workbook', 'undo', 'workbook_info', 'write_range']);
const opened = await call('open_workbook', { path: file, create: true });
assert.match(opened.ui, /^http:\/\/127\.0\.0\.1:\d+\/\?t=[0-9a-f]{32}$/);
await call('write_range', { sheet: 'Sheet1', top_left: 'A1', rows: [['Item', 'Cost'], ['Rent', 1200], ['Food', '300'], ['Total', '=SUM(B2:B3)']] });
assert.equal((await call('read_range', { sheet: 'Sheet1', range: 'B4' })).rows[0][0].value, 1500);
const bad = await call('write_range', { sheet: 'Sheet1', top_left: 'C1', rows: [['=B2/0']] });
assert.equal(bad.errors[0].error, '#DIV/0!');
await call('undo');
assert.equal((await call('read_range', { sheet: 'Sheet1', range: 'C1' })).rows[0][0], null);
await call('insert_delete', { sheet: 'Sheet1', op: 'insertRows', at: '3', count: 1 });
assert.equal((await call('read_range', { sheet: 'Sheet1', range: 'B5' })).rows[0][0].formula, '=SUM(B2:B4)');
await call('format_range', { sheet: 'Sheet1', range: 'A1:B1', bold: true, fill: '#DDEEFF' });
await call('manage_sheet', { action: 'add', name: 'Summary' });
await call('write_range', { sheet: 'Summary', top_left: 'A1', rows: [['=Sheet1!B5*2']] });
assert.equal((await call('evaluate', { sheet: 'Summary', formula: 'A1+1' })).value, 3001);

// web API: token required, and edits from the UI show up for Claude
const base = opened.ui.split('/?')[0], t = opened.ui.split('t=')[1];
assert.equal((await fetch(`${base}/api/state`)).status, 403);
const sheet = await (await fetch(`${base}/api/sheet?i=0&t=${t}`)).json();
assert.equal(sheet.cells['0,0'].s.b, 1);
await fetch(`${base}/api/write?t=${t}`, { method: 'POST', body: JSON.stringify({ sheet: 0, row: 2, col: 0, rows: [['Gas', 50]] }) });
assert.equal((await call('read_range', { sheet: 'Summary', range: 'A1' })).rows[0][0].value, 3100);
await call('format_range', { sheet: 'Sheet1', range: 'B5', numFmt: '$#,##0.00' });
await fetch(`${base}/api/copy?t=${t}`, { method: 'POST', body: JSON.stringify({ sheet: 0, range: { r0: 4, c0: 1, r1: 4, c1: 1 } }) });
await fetch(`${base}/api/paste?t=${t}`, { method: 'POST', body: JSON.stringify({ sheet: 0, row: 4, col: 2 }) });
assert.equal((await call('read_range', { sheet: 'Sheet1', range: 'C5' })).rows[0][0].formula, '=SUM(C2:C4)');
assert.equal((await (await fetch(`${base}/api/sheet?i=0&t=${t}`)).json()).cells['4,2'].nf, '$#,##0.00');

await call('save_workbook');
const reopened = await call('open_workbook', { path: file });
assert.deepEqual(reopened.sheets.map(s => s.name), ['Sheet1', 'Summary']);
assert.equal((await call('read_range', { sheet: 'Summary', range: 'A1' })).rows[0][0].value, 3100);
// .xls (made by Excel 16): opens through SheetJS, saves as a new .xlsx, original untouched
const xls = path.join(dir, 'legacy.xls');
fs.copyFileSync(new URL('./fixtures/budget.xls', import.meta.url), xls);
const before = fs.readFileSync(xls);
fs.writeFileSync(path.join(dir, 'legacy.xlsx'), 'not mine'); // an existing .xlsx must not be overwritten
const lx = await call('open_workbook', { path: xls });
assert.equal(lx.convertedFrom, xls);
assert.equal(lx.file, path.join(dir, 'legacy (converted).xlsx'));
assert.deepEqual(lx.sheets.map(s => s.name), ['Budget', 'My Sheet']);
assert.deepEqual((await call('read_range', { sheet: 'Budget', range: 'B4' })).rows[0][0], { formula: '=SUM(B2:B3)', value: 1500.5 });
assert.equal((await call('read_range', { sheet: 'Budget', range: 'F2' })).rows[0][0].value, 15006);
assert.equal((await call('read_range', { sheet: 'Budget', range: 'E2' })).rows[0][0].value, 'big');
const ls = await (await fetch(`${base}/api/sheet?i=0&t=${t}`)).json();
assert.equal(ls.cells['3,1'].d, '$1,500.50');
assert.equal(ls.cells['1,3'].d, '3/15/26');
assert.ok(ls.cells['0,0'].s.fill);
assert.deepEqual(ls.merges, [[5, 0, 5, 2]]);
assert.equal(ls.colWidths[0], Math.round(20.7109375 * 7 + 5));
await call('write_range', { sheet: 'Budget', top_left: 'B2', rows: [[2000]] });
await assert.rejects(call('save_workbook', { path: path.join(dir, 'out.xls') }), /Cannot save as \.xls/);
assert.equal((await call('save_workbook')).saved, path.join(dir, 'legacy (converted).xlsx'));
assert.ok(fs.readFileSync(xls).equals(before));
assert.equal(fs.readFileSync(path.join(dir, 'legacy.xlsx'), 'utf8'), 'not mine');
await call('open_workbook', { path: path.join(dir, 'legacy (converted).xlsx') });
assert.equal((await call('read_range', { sheet: 'My Sheet', range: 'A1' })).rows[0][0].value, 23005);

await client.close();
console.log('ALL OK');
