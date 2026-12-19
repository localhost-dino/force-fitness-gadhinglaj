// Force Fitness – review storage (Google Apps Script, free)
// Paste this into Extensions → Apps Script of a new Google Sheet, then Deploy → New deployment → Web app
// (Execute as: Me, Who has access: Anyone). Copy the Web app URL into index.html (REVIEWS_API).
// To remove a review, delete its row in the sheet.

const SHEET = 'Reviews';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(['time', 'name', 'stars', 'text', 'id', 'edited']); }
  return sh;
}

function clean_(s, max) {
  s = String(s || '').replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;           // stop spreadsheet formulas
  return s;
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return out_({ ok: false });       // honeypot: bots fill hidden field
  const id = clean_(p.id, 20).replace(/[^a-z0-9]/g, ''), name = clean_(p.name, 60), text = clean_(p.text, 800), stars = Math.round(+p.stars);
  if (name.length < 2 || text.length < 5 || !(stars >= 1 && stars <= 5)) return out_({ ok: false, error: 'invalid' });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(), rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues() : [];
    const mine = id ? rows.findIndex(r => r[4] === id) : -1;
    if (mine >= 0) { sh.getRange(mine + 2, 2, 1, 5).setValues([[name, stars, text, id, new Date()]]); return out_({ ok: true, edited: true }); } // edit, one review per person
    const now = Date.now();
    if (rows.some(r => r[3] === text)) return out_({ ok: false, error: 'duplicate' });
    if (rows.filter(r => now - new Date(r[0]).getTime() < 60000).length >= 5) return out_({ ok: false, error: 'busy' }); // max 5 a minute
    sh.appendRow([new Date(), name, stars, text, id, '']);
  } finally { lock.releaseLock(); }
  return out_({ ok: true });
}

function doGet() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
  const list = rows.filter(r => r[1] && r[3]).map(r => ({ t: new Date(r[0]).getTime(), n: String(r[1]).replace(/^'/, ''), s: +r[2], x: String(r[3]).replace(/^'/, ''), id: r[4], e: r[5] ? 1 : 0 }))
    .sort((a, b) => b.t - a.t).slice(0, 50);
  return out_({ ok: true, reviews: list });
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
