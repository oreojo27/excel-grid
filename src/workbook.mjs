// One open workbook: exceljs holds the file (styles, widths, merges), HyperFormula holds
// cell contents and does all calculation. Contents sync back into exceljs on save.
import ExcelJS from 'exceljs';
import { HyperFormula, DetailedCellError } from 'hyperformula';
import SSF from 'ssf';
import fs from 'node:fs';
import * as XLSX from 'xlsx';

XLSX.set_fs(fs);
// Read through SheetJS; saved as .xlsx because SheetJS' free writers drop formulas in these formats.
const READ_ONLY_FORMATS = /\.(xls|xlsb|ods)$/i;

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const DEFAULT_COL_PX = 64;
const DEFAULT_ROW_PX = 20;
const TYPED_FORMATS = { NUMBER_PERCENT: '0%', NUMBER_CURRENCY: '$#,##0.00', NUMBER_DATE: 'm/d/yyyy', NUMBER_DATETIME: 'm/d/yyyy h:mm', NUMBER_TIME: 'h:mm' };

// ---------- A1 helpers ----------
export function colName(c) { // 0-based -> "A"
  let s = '';
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}
function colIndex(letters) { // "A" -> 0
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}
export function parseCell(a1) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a1.trim());
  if (!m) throw new Error(`Bad cell address "${a1}"`);
  return { row: +m[2] - 1, col: colIndex(m[1]) };
}
export function parseRange(a1) {
  const [a, b = a] = a1.split(':');
  const p = parseCell(a), q = parseCell(b);
  return { r0: Math.min(p.row, q.row), c0: Math.min(p.col, q.col), r1: Math.max(p.row, q.row), c1: Math.max(p.col, q.col) };
}
export const a1 = (r, c) => colName(c) + (r + 1);

// ---------- value conversion ----------
function argbToHex(color) {
  // shortcut: theme/indexed colors have no argb and are ignored; resolve the theme palette if users need them.
  return color?.argb && color.argb.length === 8 ? '#' + color.argb.slice(2) : undefined;
}

// exceljs cell -> HyperFormula raw content
function cellToRaw(cell) {
  const v = cell.value;
  if (v == null) return null;
  if (v instanceof Date) return (v.getTime() - EXCEL_EPOCH) / 86400000;
  if (typeof v === 'string') return v.startsWith('=') ? "'" + v : v;
  if (typeof v !== 'object') return v;
  if (cell.type === ExcelJS.ValueType.Formula && cell.formula) return '=' + cell.formula;
  if (v.richText) return v.richText.map(t => t.text).join('');
  if (v.text !== undefined) return typeof v.text === 'string' ? v.text : v.text.richText?.map(t => t.text).join('') ?? '';
  if (v.error) return v.error;
  return null;
}

// .xls / .xlsb / .ods -> exceljs workbook: values, formulas, number formats, fills, merges, sizes.
// shortcut: SheetJS' free reader gives no fonts or borders for these formats, so bold, font colors and borders are lost.
function fromSheetJS(path) {
  const src = XLSX.readFile(path, { cellFormula: true, cellNF: true, cellStyles: true });
  const xl = new ExcelJS.Workbook();
  for (const name of src.SheetNames) {
    const s = src.Sheets[name], ws = xl.addWorksheet(name);
    for (const [addr, c] of Object.entries(s)) {
      if (addr[0] === '!') continue;
      const cell = ws.getCell(addr);
      const err = c.t === 'e' ? { error: c.w } : undefined;
      if (c.f) cell.value = { formula: c.f, result: err ?? c.v };
      else if (c.l?.Target) cell.value = { text: String(c.v ?? ''), hyperlink: c.l.Target };
      else if (c.t !== 'z') cell.value = err ?? c.v;
      if (c.z && c.z !== 'General') cell.numFmt = c.z;
      const rgb = c.s?.patternType === 'solid' && c.s.fgColor?.rgb;
      if (rgb) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + rgb.slice(-6).toUpperCase() } };
    }
    for (const m of s['!merges'] || []) ws.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1);
    (s['!cols'] || []).forEach((col, i) => {
      if (col?.hidden) ws.getColumn(i + 1).hidden = true;
      else if (col?.width || col?.wch) ws.getColumn(i + 1).width = col.width ?? col.wch;
    });
    (s['!rows'] || []).forEach((row, i) => {
      if (row?.hidden) ws.getRow(i + 1).hidden = true;
      else if (row?.hpt) ws.getRow(i + 1).height = row.hpt;
    });
  }
  return xl;
}

// First of name.xlsx, "name (converted).xlsx", "name (converted 2).xlsx"... that does not exist, so a conversion never overwrites a file.
function freeXlsxPath(path) {
  const base = path.replace(/\.[^.\\/]+$/, '');
  for (let i = 0; ; i++) {
    const p = i === 0 ? base + '.xlsx' : `${base} (converted${i > 1 ? ' ' + i : ''}).xlsx`;
    if (!fs.existsSync(p)) return p;
  }
}

// HyperFormula value -> exceljs cached formula result
function toResult(val) {
  if (val instanceof DetailedCellError) return { error: val.value };
  return val ?? undefined;
}

function display(val, numFmt) {
  if (val === null || val === undefined) return { d: '', t: 's' };
  if (val instanceof DetailedCellError) return { d: val.value, t: 'e', err: val.message };
  if (typeof val === 'boolean') return { d: val ? 'TRUE' : 'FALSE', t: 'b' };
  if (typeof val === 'number') {
    if (numFmt && numFmt !== 'General') {
      try { return { d: SSF.format(numFmt, val), t: 'n' }; } catch { /* fall through to General */ }
    }
    return { d: Number.isInteger(val) ? String(val) : String(+val.toPrecision(11)), t: 'n' };
  }
  return { d: String(val), t: 's' };
}

function styleOf(cell) {
  if (!cell) return undefined;
  const f = cell.font || {}, al = cell.alignment || {}, fill = cell.fill;
  const s = {};
  if (f.bold) s.b = 1;
  if (f.italic) s.i = 1;
  if (f.underline) s.u = 1;
  if (f.strike) s.x = 1;
  if (f.size && f.size !== 11) s.fs = f.size;
  const color = argbToHex(f.color);
  if (color && color !== '#000000') s.color = color;
  const bg = fill?.type === 'pattern' && fill.pattern === 'solid' ? argbToHex(fill.fgColor) : undefined;
  if (bg) s.fill = bg;
  if (al.horizontal) s.h = al.horizontal;
  if (al.wrapText) s.wrap = 1;
  const bd = cell.border;
  if (bd) for (const side of ['top', 'right', 'bottom', 'left']) if (bd[side]?.style) (s.bd ??= {})[side[0]] = argbToHex(bd[side].color) || '#000';
  return Object.keys(s).length ? s : undefined;
}

// ---------- Workbook ----------
export class Workbook {
  constructor() {
    this.path = null;
    this.xl = null;
    this.hf = null;
    this.sheets = []; // [{ name, sid, ws }]
    this.dirty = false;
    this.listeners = new Set();
  }

  on(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit(ev) { for (const fn of this.listeners) fn(ev); }

  async open(path, { create = false } = {}) {
    let xl = new ExcelJS.Workbook();
    const exists = fs.existsSync(path);
    const legacy = READ_ONLY_FORMATS.test(path);
    if (exists) {
      if (path.toLowerCase().endsWith('.csv')) await xl.csv.readFile(path);
      else if (legacy) xl = fromSheetJS(path);
      else await xl.xlsx.readFile(path);
    } else if (create) {
      xl.addWorksheet('Sheet1');
    } else {
      throw new Error(`File not found: ${path} (pass create=true to make a new workbook)`);
    }
    if (!xl.worksheets.length) xl.addWorksheet('Sheet1');

    const hf = HyperFormula.buildEmpty({
      licenseKey: 'gpl-v3', maxRows: 1048576, maxColumns: 16384,
      dateFormats: ['MM/DD/YYYY', 'MM/DD/YY', 'YYYY-MM-DD'], timeFormats: ['hh:mm', 'hh:mm:ss.sss'],
    });
    const sheets = [];
    for (const ws of xl.worksheets) {
      const name = hf.addSheet(ws.name);
      const sid = hf.getSheetId(name);
      const data = [];
      ws.eachRow({ includeEmpty: false }, (row, rn) => {
        const out = (data[rn - 1] = []);
        row.eachCell({ includeEmpty: false }, (cell, cn) => { out[cn - 1] = cellToRaw(cell); });
      });
      for (let i = 0; i < data.length; i++) data[i] ??= [];
      sheets.push({ name, sid, ws, data });
    }
    // Load contents only after every sheet exists, so cross-sheet references resolve.
    hf.batch(() => { for (const s of sheets) hf.setSheetContent(s.sid, s.data); });
    hf.clearUndoStack();
    for (const s of sheets) delete s.data;

    this.convertedFrom = exists && legacy ? path : null;
    this.path = exists && !legacy ? path : /\.(xlsx|csv)$/i.test(path) ? path : freeXlsxPath(path);
    this.xl = xl; this.hf = hf; this.sheets = sheets; this.dirty = !exists || legacy;
    this.emit({ type: 'reload' });
    return this.summary();
  }

  requireOpen() { if (!this.hf) throw new Error('No workbook open. Call open_workbook first.'); }

  sheet(ref) {
    this.requireOpen();
    const s = typeof ref === 'number' ? this.sheets[ref] : this.sheets.find(x => x.name.toLowerCase() === String(ref).toLowerCase());
    if (!s) throw new Error(`No sheet "${ref}". Sheets: ${this.sheets.map(x => x.name).join(', ')}`);
    return s;
  }
  sheetIndex(s) { return this.sheets.indexOf(s); }

  summary() {
    this.requireOpen();
    return {
      file: this.path,
      ...(this.convertedFrom && { convertedFrom: this.convertedFrom, note: `Opened from ${this.convertedFrom}; saving writes ${this.path} and leaves the original unchanged.` }),
      dirty: this.dirty,
      canUndo: this.hf.isThereSomethingToUndo(),
      canRedo: this.hf.isThereSomethingToRedo(),
      sheets: this.sheets.map(s => {
        const { width, height } = this.hf.getSheetDimensions(s.sid);
        return { name: s.name, usedRange: width && height ? `A1:${a1(height - 1, width - 1)}` : null, rows: height, cols: width };
      }),
    };
  }

  // Everything the grid needs to draw one cell.
  cellInfo(s, r, c) {
    const addr = { sheet: s.sid, row: r, col: c };
    const raw = this.hf.getCellSerialized(addr);
    const xc = s.ws.findCell(r + 1, c + 1);
    const st = styleOf(xc);
    if ((raw === null || raw === undefined || raw === '') && !st) return null;
    const val = this.hf.getCellValue(addr);
    const out = display(val, xc?.numFmt);
    if (typeof raw === 'string' && raw.startsWith('=')) out.f = raw;
    if (typeof val === 'number') out.v = val;
    if (st) out.s = st;
    if (xc?.numFmt && xc.numFmt !== 'General') out.nf = xc.numFmt;
    return out;
  }

  sheetData(ref) {
    const s = this.sheet(ref);
    const { width, height } = this.hf.getSheetDimensions(s.sid);
    const cells = {};
    const put = (r, c) => { const k = r + ',' + c; if (!(k in cells)) { const v = this.cellInfo(s, r, c); if (v) cells[k] = v; } };
    for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) put(r, c);
    // Styled-but-empty cells (fills, borders) beyond HyperFormula's used area.
    s.ws.eachRow({ includeEmpty: false }, (row, rn) => row.eachCell({ includeEmpty: true }, (cell, cn) => { if (cell.style && Object.keys(cell.style).length) put(rn - 1, cn - 1); }));

    const colWidths = {}, rowHeights = {};
    const lastCol = Math.max(width, s.ws.columnCount);
    for (let c = 1; c <= lastCol; c++) {
      const col = s.ws.getColumn(c);
      if (col.hidden) colWidths[c - 1] = 0;
      else if (col.width) colWidths[c - 1] = Math.round(col.width * 7 + 5);
    }
    s.ws.eachRow({ includeEmpty: true }, (row, rn) => {
      if (row.hidden) rowHeights[rn - 1] = 0;
      else if (row.height) rowHeights[rn - 1] = Math.round(row.height * 96 / 72);
    });
    // shortcut: reads exceljs' private _merges map; switch to a public API if exceljs adds one.
    const merges = Object.values(s.ws._merges || {}).map(m => [m.top - 1, m.left - 1, m.bottom - 1, m.right - 1]);
    const view = s.ws.views?.[0];
    const frozen = view?.state === 'frozen' ? { rows: view.ySplit || 0, cols: view.xSplit || 0 } : null;
    return {
      index: this.sheetIndex(s), name: s.name,
      rowCount: Math.max(height, s.ws.rowCount) , colCount: lastCol,
      defaultColWidth: DEFAULT_COL_PX, defaultRowHeight: DEFAULT_ROW_PX,
      colWidths, rowHeights, merges, frozen, cells,
    };
  }

  patchFor(s, addrs) {
    const cells = {};
    for (const { row, col } of addrs) cells[row + ',' + col] = this.cellInfo(s, row, col);
    return cells;
  }

  changed(s, editedAddrs, hfChanges) {
    this.dirty = true;
    const bySheet = new Map();
    const add = (sid, row, col) => { if (!bySheet.has(sid)) bySheet.set(sid, []); bySheet.get(sid).push({ row, col }); };
    for (const a of editedAddrs) add(s.sid, a.row, a.col);
    for (const ch of hfChanges) if (ch.address) add(ch.address.sheet, ch.address.row, ch.address.col);
    for (const [sid, addrs] of bySheet) {
      const sh = this.sheets.find(x => x.sid === sid);
      if (sh) this.emit({ type: 'cells', sheet: this.sheetIndex(sh), cells: this.patchFor(sh, addrs) });
    }
    this.emit({ type: 'state', state: this.summary() });
  }

  // rows: 2D array; strings starting with "=" are formulas, null clears.
  write(ref, topLeft, rows) {
    const s = this.sheet(ref);
    const { row, col } = typeof topLeft === 'string' ? parseCell(topLeft) : topLeft;
    const clean = rows.map(r => r.map(v => (v === '' || v === undefined ? null : v)));
    const changes = this.hf.setCellContents({ sheet: s.sid, row, col }, clean);
    const edited = [];
    clean.forEach((r, i) => r.forEach((_, j) => edited.push({ row: row + i, col: col + j })));
    // Typed "50%", "$5", "3/15/2026" become numbers; give General cells the matching format, as Excel does.
    clean.forEach((r, i) => r.forEach((v, j) => {
      if (typeof v !== 'string' || v.startsWith('=')) return;
      const fmt = TYPED_FORMATS[this.hf.getCellValueDetailedType({ sheet: s.sid, row: row + i, col: col + j })];
      const cell = s.ws.getCell(row + i + 1, col + j + 1);
      if (fmt && (!cell.numFmt || cell.numFmt === 'General')) cell.numFmt = fmt;
    }));
    this.changed(s, edited, changes);
    // Report formula errors so callers notice broken formulas.
    const errors = [];
    for (const a of edited) {
      const v = this.hf.getCellValue({ sheet: s.sid, ...a });
      if (v instanceof DetailedCellError) errors.push({ cell: a1(a.row, a.col), error: v.value, message: v.message });
    }
    return { written: edited.length, errors };
  }

  read(ref, range) {
    const s = this.sheet(ref);
    const { r0, c0, r1, c1 } = parseRange(range);
    if ((r1 - r0 + 1) * (c1 - c0 + 1) > 20000) throw new Error('Range too large (max 20,000 cells per read). Read it in parts.');
    const rows = [];
    for (let r = r0; r <= r1; r++) {
      const out = [];
      for (let c = c0; c <= c1; c++) {
        const addr = { sheet: s.sid, row: r, col: c };
        const raw = this.hf.getCellSerialized(addr);
        let val = this.hf.getCellValue(addr);
        if (val instanceof DetailedCellError) val = val.value;
        out.push(typeof raw === 'string' && raw.startsWith('=') ? { formula: raw, value: val } : val);
      }
      rows.push(out);
    }
    return { sheet: s.name, range: `${a1(r0, c0)}:${a1(r1, c1)}`, rows };
  }

  // style: { bold, italic, underline, numFmt, fill, color, align, wrap, fontSize } — null removes.
  format(ref, range, style) {
    const s = this.sheet(ref);
    const { r0, c0, r1, c1 } = typeof range === 'string' ? parseRange(range) : range;
    if ((r1 - r0 + 1) * (c1 - c0 + 1) > 200000) throw new Error('Range too large to format at once.');
    const edited = [];
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
      const cell = s.ws.getCell(r + 1, c + 1);
      const font = { ...(cell.font || {}) };
      if ('bold' in style) font.bold = !!style.bold;
      if ('italic' in style) font.italic = !!style.italic;
      if ('underline' in style) font.underline = !!style.underline;
      if ('fontSize' in style) font.size = style.fontSize || 11;
      if ('color' in style) font.color = style.color ? { argb: 'FF' + style.color.replace('#', '').toUpperCase() } : undefined;
      cell.font = font;
      if ('fill' in style) cell.fill = style.fill ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + style.fill.replace('#', '').toUpperCase() } } : { type: 'pattern', pattern: 'none' };
      if ('align' in style || 'wrap' in style) {
        const al = { ...(cell.alignment || {}) };
        if ('align' in style) al.horizontal = style.align || undefined;
        if ('wrap' in style) al.wrapText = !!style.wrap;
        cell.alignment = al;
      }
      if ('numFmt' in style) cell.numFmt = style.numFmt || 'General';
      edited.push({ row: r, col: c });
    }
    // shortcut: style changes are not on HyperFormula's undo stack; undo covers contents only.
    this.changed(s, edited, []);
    return { formatted: edited.length };
  }

  setColumnWidth(ref, col, px) {
    const s = this.sheet(ref);
    s.ws.getColumn(col + 1).width = Math.max(0, (px - 5) / 7);
    this.dirty = true;
    this.emit({ type: 'state', state: this.summary() });
  }

  // op: insertRows | deleteRows | insertCols | deleteCols ; index 0-based
  structure(ref, op, index, count = 1) {
    const s = this.sheet(ref);
    const blanks = Array.from({ length: count }, () => []);
    if (op === 'insertRows') { this.hf.addRows(s.sid, [index, count]); s.ws.spliceRows(index + 1, 0, ...blanks); }
    else if (op === 'deleteRows') { this.hf.removeRows(s.sid, [index, count]); s.ws.spliceRows(index + 1, count); }
    else if (op === 'insertCols') { this.hf.addColumns(s.sid, [index, count]); s.ws.spliceColumns(index + 1, 0, ...blanks); }
    else if (op === 'deleteCols') { this.hf.removeColumns(s.sid, [index, count]); s.ws.spliceColumns(index + 1, count); }
    else throw new Error(`Unknown op ${op}`);
    // shortcut: exceljs styles moved too, but undo would only move contents back, so structural ops clear undo.
    this.hf.clearUndoStack();
    this.dirty = true;
    this.emit({ type: 'reload' });
    return this.summary();
  }

  addSheet(name) {
    this.requireOpen();
    const n = this.hf.addSheet(name || undefined);
    const ws = this.xl.addWorksheet(n);
    this.sheets.push({ name: n, sid: this.hf.getSheetId(n), ws });
    this.hf.clearUndoStack();
    this.dirty = true;
    this.emit({ type: 'reload' });
    return this.summary();
  }

  renameSheet(ref, name) {
    const s = this.sheet(ref);
    this.hf.renameSheet(s.sid, name);
    s.ws.name = name; s.name = name;
    this.dirty = true;
    this.emit({ type: 'reload' });
    return this.summary();
  }

  deleteSheet(ref) {
    const s = this.sheet(ref);
    if (this.sheets.length === 1) throw new Error('A workbook needs at least one sheet.');
    this.hf.removeSheet(s.sid);
    this.xl.removeWorksheet(s.ws.id);
    this.sheets.splice(this.sheets.indexOf(s), 1);
    this.hf.clearUndoStack();
    this.dirty = true;
    this.emit({ type: 'reload' });
    return this.summary();
  }

  // Engine clipboard: pasting shifts relative references and carries formatting, like Excel.
  copy(ref, range, cut = false) {
    const s = this.sheet(ref);
    const { r0, c0, r1, c1 } = range;
    const src = { start: { sheet: s.sid, row: r0, col: c0 }, end: { sheet: s.sid, row: r1, col: c1 } };
    if (cut) this.hf.cut(src); else this.hf.copy(src);
    const styles = [];
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) styles.push(structuredClone(s.ws.findCell(r + 1, c + 1)?.style ?? {}));
    this.clip = { s, r0, c0, rows: r1 - r0 + 1, cols: c1 - c0 + 1, cut, styles };
    return { copied: this.clip.rows * this.clip.cols };
  }

  paste(ref, row, col) {
    const s = this.sheet(ref);
    if (!this.clip || this.hf.isClipboardEmpty()) throw new Error('Nothing to paste.');
    const { rows, cols, cut, s: src, r0, c0, styles } = this.clip;
    const changes = this.hf.paste({ sheet: s.sid, row, col });
    styles.forEach((st, i) => { s.ws.getCell(row + Math.floor(i / cols) + 1, col + (i % cols) + 1).style = structuredClone(st); });
    const edited = [], vacated = [];
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
      edited.push({ row: row + i, col: col + j });
      vacated.push({ row: r0 + i, col: c0 + j });
    }
    if (cut) { this.clip = null; this.changed(src, vacated, []); }
    this.changed(s, edited, changes);
    return { pasted: edited.length };
  }

  // Fill the first row (down) or first column (right) of the range across the rest of it.
  fill(ref, range, dir) {
    const s = this.sheet(ref);
    const { r0, c0, r1, c1 } = range;
    const edited = [], changes = [];
    if (dir === 'down') {
      this.hf.copy({ start: { sheet: s.sid, row: r0, col: c0 }, end: { sheet: s.sid, row: r0, col: c1 } });
      for (let r = r0 + 1; r <= r1; r++) { changes.push(...this.hf.paste({ sheet: s.sid, row: r, col: c0 })); for (let c = c0; c <= c1; c++) edited.push({ row: r, col: c }); }
    } else {
      this.hf.copy({ start: { sheet: s.sid, row: r0, col: c0 }, end: { sheet: s.sid, row: r1, col: c0 } });
      for (let c = c0 + 1; c <= c1; c++) { changes.push(...this.hf.paste({ sheet: s.sid, row: r0, col: c })); for (let r = r0; r <= r1; r++) edited.push({ row: r, col: c }); }
    }
    this.hf.clearClipboard(); this.clip = null;
    this.changed(s, edited, changes);
    return { filled: edited.length };
  }

  undo() { this.requireOpen(); if (this.hf.isThereSomethingToUndo()) { this.hf.undo(); this.dirty = true; } this.emit({ type: 'reload' }); return this.summary(); }
  redo() { this.requireOpen(); if (this.hf.isThereSomethingToRedo()) { this.hf.redo(); this.dirty = true; } this.emit({ type: 'reload' }); return this.summary(); }

  evaluate(ref, formula) {
    const s = this.sheet(ref);
    const v = this.hf.calculateFormula(formula.startsWith('=') ? formula : '=' + formula, s.sid);
    return v instanceof DetailedCellError ? { error: v.value, message: v.message } : { value: v };
  }

  // Copy HyperFormula contents into exceljs, leaving untouched cells (rich text, links, shared formulas) as they were.
  sync() {
    for (const s of this.sheets) {
      const ser = this.hf.getSheetSerialized(s.sid);
      const vals = this.hf.getSheetValues(s.sid);
      s.ws.eachRow({ includeEmpty: false }, (row, rn) => row.eachCell({ includeEmpty: false }, (cell, cn) => {
        const v = ser[rn - 1]?.[cn - 1];
        if (v === null || v === undefined || v === '') cell.value = null;
      }));
      ser.forEach((row, r) => row.forEach((raw, c) => {
        if (raw === null || raw === undefined || raw === '') return;
        const cell = s.ws.getCell(r + 1, c + 1);
        if (cellToRaw(cell) === raw && !(typeof raw === 'string' && raw.startsWith('='))) return;
        if (typeof raw === 'string' && raw.startsWith('=')) cell.value = { formula: raw.slice(1), result: toResult(vals[r]?.[c]) };
        else if (typeof raw === 'string' && raw.startsWith("'")) cell.value = raw.slice(1);
        else cell.value = raw;
      }));
    }
    this.xl.calcProperties = { ...(this.xl.calcProperties || {}), fullCalcOnLoad: true };
  }

  async save(path) {
    this.requireOpen();
    this.sync();
    const target = path || this.path;
    if (READ_ONLY_FORMATS.test(target)) throw new Error('Cannot save as .xls, .xlsb or .ods: formulas would be lost. Save as .xlsx (or .csv) instead.');
    if (target.toLowerCase().endsWith('.csv')) {
      // CSV holds one sheet: the first.
      await this.xl.csv.writeFile(target, { sheetName: this.sheets[0].name });
    } else {
      await this.xl.xlsx.writeFile(target);
    }
    if (!target.toLowerCase().endsWith('.csv')) this.path = target;
    this.dirty = false;
    this.emit({ type: 'state', state: this.summary() });
    return { saved: target };
  }
}
