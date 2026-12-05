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
await client.close();
console.log('ALL OK');
