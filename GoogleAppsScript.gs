/** AR Edutech Claims V4 — Google Sheets sync endpoint.
 * 1) Create a Google Sheet.
 * 2) Extensions > Apps Script; replace the editor contents with this file.
 * 3) Change SYNC_TOKEN below to a long private passphrase.
 * 4) Deploy > New deployment > Web app; Execute as: Me; Who has access: Anyone.
 * 5) Copy the /exec URL into the app's Cloud button on each device.
 */
const SHEET_NAME = 'Claims';
const SETTINGS_SHEET_NAME = 'App Settings';
const RECEIPT_FOLDER_NAME = 'AR Edutech Claims Receipts';
const SYNC_TOKEN = 'CHANGE-THIS-TO-A-LONG-PRIVATE-PASSPHRASE';

function doGet(e) {
  const p = (e && e.parameter) || {};
  const action = String(p.action || '');
  if (!action) return json_({ ok: true, service: 'AR Edutech Claims V4', message: 'Endpoint is ready. Use the app to sync.' });
  const callback = String(p.callback || '');
  if (!/^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(callback)) return json_({ ok: false, error: 'Invalid callback.' });
  try {
    if (!SYNC_TOKEN || SYNC_TOKEN.indexOf('CHANGE-THIS') === 0 || String(p.token || '') !== SYNC_TOKEN) return jsonp_(callback, { ok: false, error: 'Invalid sync passphrase.' });
    if (action === 'read') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = getSheet_(ss, SHEET_NAME, ['Record ID', 'Updated At', 'Record JSON']);
      return jsonp_(callback, { ok: true, records: readRecords_(sheet), settings: readSettings_(ss) });
    }
    if (action === 'getReceipt') {
      const file = DriveApp.getFileById(String(p.fileId || ''));
      const blob = file.getBlob();
      return jsonp_(callback, { ok: true, dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) });
    }
    return jsonp_(callback, { ok: false, error: 'Unsupported action.' });
  } catch (err) { return jsonp_(callback, { ok: false, error: String(err && err.message || err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = (e && e.parameter && e.parameter.payload) || (e && e.postData && e.postData.contents) || '{}';
    const payload = JSON.parse(raw);
    if (!SYNC_TOKEN || SYNC_TOKEN.indexOf('CHANGE-THIS') === 0 || payload.token !== SYNC_TOKEN) {
      return json_({ ok: false, error: 'Invalid sync passphrase.' });
    }
    if (payload.action === 'getReceipt') {
      const file = DriveApp.getFileById(String(payload.fileId || ''));
      const blob = file.getBlob();
      return json_({ ok: true, dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) });
    }
    if (payload.action !== 'sync') return json_({ ok: false, error: 'Unsupported action.' });
    lock.waitLock(20000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getSheet_(ss, SHEET_NAME, ['Record ID', 'Updated At', 'Record JSON']);
    const remote = readRecords_(sheet);
    const merged = new Map(remote.map(r => [String(r.id), r]));
    (Array.isArray(payload.records) ? payload.records : []).forEach(record => {
      if (!record || !record.id) return;
      const id = String(record.id);
      const old = merged.get(id);
      const next = Object.assign({}, record);
      if (next.receiptData && String(next.receiptData).indexOf('data:image/') === 0) {
        if (!next.receiptFileId) next.receiptFileId = saveReceipt_(next);
        delete next.receiptData;
      } else if (!next.receiptFileId && old && old.receiptFileId) {
        next.receiptFileId = old.receiptFileId;
      }
      if (!old || stamp_(next) >= stamp_(old)) merged.set(id, next);
    });
    const all = Array.from(merged.values()).sort((a,b) => String(a.date || '').localeCompare(String(b.date || '')));
    writeRecords_(sheet, all);
    const settings = mergeSettings_(ss, payload.settings || {});
    return json_({ ok: true, records: all, settings: settings, syncedAt: new Date().toISOString() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function saveReceipt_(record) {
  const match = String(record.receiptData).match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return '';
  const bytes = Utilities.base64Decode(match[2]);
  const ext = match[1].split('/')[1] || 'jpg';
  const safe = String(record.id).replace(/[^a-zA-Z0-9_-]/g, '_');
  const folder = getReceiptFolder_();
  const blob = Utilities.newBlob(bytes, match[1], safe + '.' + ext);
  return folder.createFile(blob).getId();
}
function getReceiptFolder_() {
  const folders = DriveApp.getFoldersByName(RECEIPT_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(RECEIPT_FOLDER_NAME);
}
function getSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}
function readRecords_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 3).getValues().map(row => {
    try { return JSON.parse(row[2]); } catch (_) { return null; }
  }).filter(Boolean);
}
function writeRecords_(sheet, records) {
  const last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, 3).clearContent();
  if (!records.length) return;
  const rows = records.map(r => [String(r.id), String(r.updatedAt || r.timestamp || ''), JSON.stringify(r)]);
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
}
function mergeSettings_(ss, incoming) {
  const sh = getSheet_(ss, SETTINGS_SHEET_NAME, ['Setting', 'JSON']);
  let current = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(row => {
      try { current[row[0]] = JSON.parse(row[1]); } catch (_) {}
    });
  }
  ['categories', 'projectDescriptions'].forEach(key => {
    const prior = Array.isArray(current[key]) ? current[key] : [];
    const next = Array.isArray(incoming[key]) ? incoming[key] : [];
    current[key] = Array.from(new Set(prior.concat(next).map(x => String(x).trim()).filter(Boolean)));
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  const rows = Object.keys(current).map(k => [k, JSON.stringify(current[k])]);
  if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);
  return current;
}
function readSettings_(ss) {
  const sh = ss.getSheetByName(SETTINGS_SHEET_NAME);
  const result = {};
  if (!sh || sh.getLastRow() < 2) return result;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(row => {
    try { result[String(row[0])] = JSON.parse(row[1]); } catch (_) {}
  });
  return result;
}
function stamp_(r) { return Date.parse(r.updatedAt || r.timestamp || 0) || 0; }
function jsonp_(callback, obj) {
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(obj) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
