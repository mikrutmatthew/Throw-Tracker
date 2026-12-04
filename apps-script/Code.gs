/**
 * Disc Golf Throw Tracker - Google Sheet connector
 * Paste this whole file into Extensions > Apps Script, replacing anything there.
 * Then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

const KEY = 'rMMPC4kothPvxtO2EedIqPb5'; // the app sends this so only it can write here

const TABS = {
  Discs: ['id', 'name', 'brand', 'plastic', 'weight_g', 'type', 'color', 'speed', 'glide', 'turn', 'fade', 'added'],
  Throws: ['id', 'date', 'disc_id', 'disc_name', 'disc_type', 'distance_ft', 'style', 'elevation_ft', 'elevation_dir',
           'start_lat', 'start_lng', 'end_lat', 'end_lng', 'gps_accuracy_m']
};

/** Run once from the editor (or it runs itself on first use): creates both tabs with headers and filters. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = TABS[name];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (!sh.getFilter()) sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), headers.length).createFilter();
  });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 2 && blank.getLastRow() === 0) ss.deleteSheet(blank);
}

function readTab(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  return values.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    headers.forEach(function (h, i) { o[h] = r[i] instanceof Date ? r[i].toISOString() : r[i]; });
    return o;
  });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** GET ?key=...  -> all discs and throws */
function doGet(e) {
  if (!e || !e.parameter || e.parameter.key !== KEY) return json({ ok: false, error: 'bad key' });
  if (!SpreadsheetApp.getActive().getSheetByName('Throws')) setup();
  return json({ ok: true, discs: readTab('Discs'), throws: readTab('Throws') });
}

/** POST {key, action: 'add', tab: 'Discs'|'Throws', rows: [ {...}, ... ]} */
function doPost(e) {
  const body = JSON.parse(e.postData.contents || '{}');
  if (body.key !== KEY) return json({ ok: false, error: 'bad key' });
  if (!SpreadsheetApp.getActive().getSheetByName('Throws')) setup();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (body.action === 'add' && TABS[body.tab]) {
      const sh = SpreadsheetApp.getActive().getSheetByName(body.tab);
      const headers = TABS[body.tab];
      const existing = sh.getLastRow() > 1
        ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); })
        : [];
      const rows = (body.rows || [])
        .filter(function (r) { return existing.indexOf(String(r.id)) === -1; }) // skip duplicates from offline retries
        .map(function (r) { return headers.map(function (h) { return r[h] === undefined ? '' : r[h]; }); });
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
      return json({ ok: true, added: rows.length });
    }
    return json({ ok: false, error: 'unknown action' });
  } finally {
    lock.releaseLock();
  }
}
