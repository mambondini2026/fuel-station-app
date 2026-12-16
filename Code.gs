// Fuel Station sync - paste into Extensions > Apps Script of a Google Sheet.
// Version 3: accepts multi-driveway lanes (date may end with a lane letter, e.g. 2026-12-08B).
const SECRET = '';
const SHEET = 'Days';
const COLS = ['date','ref','sbA','sbB','sdA','sdB','bA','bB','dA','dB','pb','pd','rb','rd','dipB','dipD','tb','td','odB','odD','openB','openD',
  'cc100','cc50','cc20','cc10','cc5','cc2','cc1'];
for (let i = 1; i <= 9; i++) COLS.push('dd' + i + 'n', 'dd' + i + 'a');
COLS.push('updatedAt', 'source', 'deleted', 'locked');

function setup() { sheet_(); }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (sh) {
    if (sh.getMaxColumns() < COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), COLS.length - sh.getMaxColumns());
    if (sh.getRange(1, COLS.length).getValue() !== 'locked') sh.getRange(1, COLS.length).setValue('locked');
  }
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function rows_(sh) {
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, COLS.length).getValues();
}

function toObj_(row) {
  const o = {};
  COLS.forEach((c, i) => { if (row[i] !== '' && row[i] !== null) o[c] = row[i]; });
  return o;
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== SECRET) return out_({ ok: false, error: 'bad key' });
  if (p.action === 'ping') return out_({ ok: true, now: Date.now() });
  if (p.action === 'list') {
    const since = Number(p.since || 0), ui = COLS.indexOf('updatedAt');
    const days = rows_(sheet_()).filter(r => Number(r[ui] || 0) > since).map(toObj_);
    return out_({ ok: true, days: days, now: Date.now() });
  }
  return out_({ ok: false, error: 'unknown action' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  if (body.key !== SECRET) return out_({ ok: false, error: 'bad key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(), data = rows_(sh), ui = COLS.indexOf('updatedAt'), li = COLS.indexOf('locked'), di = COLS.indexOf('deleted'), si = COLS.indexOf('source');
    const at = {};
    data.forEach((r, i) => { at[r[0]] = { row: i + 2, t: Number(r[ui] || 0), locked: String(r[li]) === '1', deleted: String(r[di]) === '1', source: String(r[si] || '') }; });
    const saved = [], conflicts = [], refused = [];
    (body.days || []).forEach(d => {
      if (!/^\d{4}-\d{2}-\d{2}[A-Za-z]?$/.test(d.date || '')) return;
      const t = Number(d.updatedAt || Date.now());
      const old = at[d.date];
      const isExcel = String(d.source || '') === 'excel';
      const isForce = String(d.force || '') === '1';
      if (old && old.source === 'excel' && !isExcel && !isForce) { conflicts.push(d.date); return; }
      if (old && old.locked && String(d.unlock) !== '1' && !isExcel) { refused.push(d.date); return; }
      if (old && old.t > t && !isExcel && !isForce) { conflicts.push(d.date); return; }
      d.updatedAt = t;
      const line = COLS.map(c => (d[c] === undefined || d[c] === null ? '' : d[c]));
      const r = old ? old.row : sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, COLS.length).setValues([line]);
      at[d.date] = { row: r, t: t, locked: String(d.locked) === '1', source: String(d.source || '') };
      saved.push(d.date);
    });
    return out_({ ok: true, saved: saved, conflicts: conflicts, locked: refused, now: Date.now() });
  } finally { lock.releaseLock(); }
}
