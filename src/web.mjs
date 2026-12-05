// Local web UI: serves the grid page and a small JSON API over the shared Workbook.
// Binds 127.0.0.1 only; every request needs the per-process token, so other web pages can't drive it.
import http from 'node:http';
import crypto from 'node:crypto';
import uiHtml from './ui.html';

export function startWeb(wb, port = Number(process.env.EXCEL_GRID_PORT) || 0) {
  const token = crypto.randomBytes(16).toString('hex');
  const clients = new Set();
  wb.on(ev => { const msg = `data: ${JSON.stringify(ev)}\n\n`; for (const res of clients) res.write(msg); });

  const routes = {
    'GET /api/state': () => wb.summary(),
    'GET /api/sheet': (q) => wb.sheetData(Number(q.get('i'))),
    'POST /api/write': (_, b) => wb.write(b.sheet, { row: b.row, col: b.col }, b.rows),
    'POST /api/format': (_, b) => wb.format(b.sheet, b.range, b.style),
    'POST /api/structure': (_, b) => wb.structure(b.sheet, b.op, b.index, b.count),
    'POST /api/colwidth': (_, b) => wb.setColumnWidth(b.sheet, b.col, b.px),
    'POST /api/addSheet': (_, b) => wb.addSheet(b.name),
    'POST /api/renameSheet': (_, b) => wb.renameSheet(b.sheet, b.name),
    'POST /api/deleteSheet': (_, b) => wb.deleteSheet(b.sheet),
    'POST /api/copy': (_, b) => wb.copy(b.sheet, b.range, b.cut),
    'POST /api/paste': (_, b) => wb.paste(b.sheet, b.row, b.col),
    'POST /api/fill': (_, b) => wb.fill(b.sheet, b.range, b.dir),
    'POST /api/undo': () => wb.undo(),
    'POST /api/redo': () => wb.redo(),
    'POST /api/save': () => wb.save(),
  };

  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url, 'http://x');
    if (url.searchParams.get('t') !== token) { res.writeHead(403).end('Forbidden: missing or wrong token'); return; }
    if (url.pathname === '/') { res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' }).end(uiHtml); return; }
    if (url.pathname === '/events') {
      res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache', Connection: 'keep-alive' });
      res.write(': ok\n\n');
      clients.add(res);
      req.on('close', () => clients.delete(res));
      return;
    }
    const handler = routes[`${req.method} ${url.pathname}`];
    if (!handler) { res.writeHead(404).end(); return; }
    try {
      let body = {};
      if (req.method === 'POST') {
        let s = '';
        for await (const chunk of req) { s += chunk; if (s.length > 50e6) throw new Error('Body too large'); }
        body = s ? JSON.parse(s) : {};
      }
      const out = await handler(url.searchParams, body);
      res.writeHead(200, { 'Content-Type': 'application/json' }).end(JSON.stringify(out ?? { ok: true }));
    } catch (e) {
      res.writeHead(400, { 'Content-Type': 'application/json' }).end(JSON.stringify({ error: e.message }));
    }
  });

  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, '127.0.0.1', () => resolve(`http://127.0.0.1:${server.address().port}/?t=${token}`));
  });
}
