// Model Aero local server: serves the site and saves reservations to Excel.
const http = require('http');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const PORT = process.env.PORT || 3000;
const PAGE = path.join(__dirname, 'public', 'index.html');
const DATA = path.join(__dirname, 'data');
const XLSX = path.join(DATA, 'reservations.xlsx');
const PENDING = path.join(DATA, 'pending.json'); // safety queue while Excel has the file locked
fs.mkdirSync(DATA, { recursive: true });

const readPending = () => fs.existsSync(PENDING) ? JSON.parse(fs.readFileSync(PENDING, 'utf8')) : [];
const writePending = rows => {
  fs.writeFileSync(PENDING + '.tmp', JSON.stringify(rows, null, 2));
  fs.renameSync(PENDING + '.tmp', PENDING);
};

async function openBook() {
  const book = new ExcelJS.Workbook();
  if (fs.existsSync(XLSX)) { await book.xlsx.readFile(XLSX); return book; }
  const sheet = book.addWorksheet('Reservations', { views: [{ state: 'frozen', ySplit: 1 }] });
  sheet.columns = [['ID', 16], ['Date', 22], ['Name', 26], ['Email', 32], ['Configuration', 22], ['Status', 14], ['Notes', 40]]
    .map(([header, width]) => ({ header, width }));
  sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B5960' } };
  sheet.autoFilter = 'A1:G1';
  return book;
}

async function flush() {
  const rows = readPending();
  if (!rows.length) return;
  try {
    const book = await openBook();
    const sheet = book.getWorksheet('Reservations') || book.worksheets[0];
    for (const r of rows) {
      const row = sheet.addRow([r.id, r.date, r.name, r.email, r.configuration, 'New', '']);
      row.getCell(6).dataValidation = { type: 'list', allowBlank: true, formulae: ['"New,Contacted,Confirmed,Cancelled"'] };
    }
    await book.xlsx.writeFile(XLSX + '.tmp');
    fs.renameSync(XLSX + '.tmp', XLSX);
    writePending([]);
    console.log(`Saved ${rows.length} reservation(s) to data/reservations.xlsx`);
  } catch (err) {
    console.warn('Excel file is busy. Close it; saving retries every 10 seconds.', err.code || err.message);
  }
}

// Run saves one at a time so two visitors can't overwrite each other
let queue = Promise.resolve();
const save = entry => (queue = queue.catch(() => {}).then(() => {
  if (entry) writePending([...readPending(), entry]);
  return flush();
}));

http.createServer((req, res) => {
  const send = (code, body, type = 'text/plain') => { res.writeHead(code, { 'Content-Type': type + '; charset=utf-8' }); res.end(body); };
  const url = req.url.split('?')[0];

  if (req.method === 'GET') {
    // Only the page is served, so the spreadsheet can't be downloaded from the site
    return url === '/' || url === '/index.html' ? send(200, fs.readFileSync(PAGE), 'text/html') : send(404, 'Not found');
  }
  if (req.method !== 'POST' || url !== '/') return send(404, 'Not found');

  let body = '';
  req.on('data', chunk => { body += chunk; if (body.length > 5000) req.destroy(); });
  req.on('end', async () => {
    const f = new URLSearchParams(body);
    const clean = k => (f.get(k) || '').trim().slice(0, 120);
    const entry = { id: 'MA-' + Date.now().toString(36).toUpperCase(), date: new Date().toLocaleString(),
      name: clean('name'), email: clean('email'), configuration: clean('configuration') };
    if (clean('company') || !entry.name || !/^\S+@\S+\.\S+$/.test(entry.email)) return send(400, 'Invalid reservation');
    try { await save(entry); send(200, 'Saved'); }
    catch (err) { console.error(err); send(500, 'Could not save'); }
  });
}).listen(PORT, '127.0.0.1', () => {
  console.log(`Model Aero running at http://localhost:${PORT}`);
  save();
  setInterval(save, 10000);
});
