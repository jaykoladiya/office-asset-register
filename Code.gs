/**
 * Office Asset Register: Google Sheets database + web portal.
 * This script lives inside the Google Sheet (Extensions > Apps Script).
 * Files in this project: Code.gs (this file) and Index.html (the portal page).
 * The sheet tabs are created automatically the first time the portal opens.
 */
var TABS = {
  Assets: ['Asset No', 'Vendor', 'Purchase Date', 'Life (months)', 'Depreciable Date', 'Purchase Price', 'Transport / Install', 'Category', 'Department', 'Employee', 'Status', 'Description', 'Make', 'Model', 'Serial No', 'Barcode', 'Remark', 'Updated On', 'Old Attachment', 'Attachments (do not edit)', 'History (do not edit)', 'Details (do not edit)'],
  Movements: ['Date', 'Asset No', 'Movement', 'By'],
  Audits: ['Month', 'Status', 'Started On', 'Started By', 'Closed On', 'Closed By', 'Total', 'Found', 'Damaged', 'Missing', 'Not Checked'],
  AuditChecks: ['Month', 'Asset No', 'Result', 'Note', 'Checked On', 'Checked By'],
  Masters: ['Type', 'Name', 'Department', 'Active', 'Detail Fields']
};
var AKEYS = ['no', 'vendor', 'pdate', 'life', 'ddate', 'price', 'transport', 'cat', 'dept', 'emp', 'status', 'desc', 'make', 'model', 'serial', 'barcode', 'remark', 'updatedAt', 'hadAtt', 'att', 'log', 'specs'];
var MTYPES = {employees: 'Employee', departments: 'Department', categories: 'Category', vendors: 'Vendor', makes: 'Make'};

function doGet() {
  Object.keys(TABS).forEach(tab_);
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Office Asset Register')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- sheet helpers ---------- */
function book_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab_(name) {
  var ss = book_(), sh = ss.getSheetByName(name), head = TABS[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@'); // plain text keeps serials, IMEIs and dates exactly as typed
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); // a newer version added columns
  }
  return sh;
}
function text_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, book_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}
function rows_(name) {
  var sh = tab_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, TABS[name].length).getValues().map(function (r) { return r.map(text_); });
}
function write_(name, rows) {
  var sh = tab_(name), w = TABS[name].length, last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, w).clearContent();
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(2, 1, rows.length, w).setNumberFormat('@').setValues(rows);
  }
}
function append_(name, rows) {
  if (!rows.length) return;
  var sh = tab_(name), w = TABS[name].length, start = sh.getLastRow() + 1;
  if (sh.getMaxRows() < start + rows.length - 1) sh.insertRowsAfter(sh.getMaxRows(), start + rows.length - 1 - sh.getMaxRows());
  sh.getRange(start, 1, rows.length, w).setNumberFormat('@').setValues(rows);
}
function json_(s, fallback) { try { return s ? JSON.parse(s) : fallback; } catch (e) { return fallback; } }
function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}
function assetFromRow_(r) {
  var a = {};
  AKEYS.forEach(function (k, i) { a[k] = r[i]; });
  a.no = Number(a.no); a.life = Number(a.life) || 0; a.price = Number(a.price) || 0; a.transport = Number(a.transport) || 0;
  a.hadAtt = a.hadAtt === 'yes'; a.att = json_(a.att, []); a.log = json_(a.log, []); a.specs = json_(a.specs, {});
  return a;
}
function assetToRow_(a) {
  return AKEYS.map(function (k) {
    if (k === 'att' || k === 'log') return JSON.stringify(a[k] || []);
    if (k === 'specs') return a.specs && Object.keys(a.specs).length ? JSON.stringify(a.specs) : '';
    if (k === 'hadAtt') return a.hadAtt ? 'yes' : '';
    return text_(a[k]);
  });
}

/* ---------- API called by the portal page ---------- */
function apiGetAll() {
  var assets = rows_('Assets').filter(function (r) { return Number(r[0]) > 0; }).map(assetFromRow_);
  var audits = {};
  rows_('Audits').forEach(function (r) {
    if (!r[0]) return;
    var a = audits[r[0]] = {status: r[1] || 'open', startedAt: r[2], startedBy: r[3], closedAt: r[4], closedBy: r[5], checks: {}};
    if (a.status === 'closed') a.summary = {total: Number(r[6]) || 0, ok: Number(r[7]) || 0, damaged: Number(r[8]) || 0, missing: Number(r[9]) || 0, pending: Number(r[10]) || 0};
  });
  rows_('AuditChecks').forEach(function (r) {
    if (audits[r[0]] && r[1]) audits[r[0]].checks[r[1]] = {r: r[2] === 'Found' ? 'ok' : r[2] === 'Damaged' ? 'damaged' : r[2] === 'Missing' ? 'missing' : '', n: r[3], at: r[4], by: r[5]};
  });
  var mrows = rows_('Masters'), masters = null;
  if (mrows.length) {
    masters = {employees: [], departments: [], categories: [], vendors: [], makes: [], specs: {}};
    mrows.forEach(function (r) {
      if (!r[1]) return;
      if (r[0] === 'Employee') masters.employees.push({name: r[1], dept: r[2], active: r[3] !== 'no'});
      else Object.keys(MTYPES).forEach(function (k) { if (MTYPES[k] === r[0]) masters[k].push(r[1]); });
      if (r[0] === 'Category' && r[4]) masters.specs[r[1]] = r[4] === '(none)' ? [] : r[4].split(',').map(function (x) { return x.trim(); }).filter(String);
    });
  }
  return JSON.stringify({me: Session.getActiveUser().getEmail() || '', assets: assets, audits: audits, masters: masters});
}

function apiSaveAssets(json) {
  var list = JSON.parse(json);
  return locked_(function () {
    var rows = rows_('Assets'), at = {}, moves = [];
    rows.forEach(function (r, i) { at[r[0]] = i; });
    list.forEach(function (a) {
      var key = String(a.no), i = at[key], old = i === undefined ? [] : json_(rows[i][20], []);
      var seen = {}; old.forEach(function (l) { seen[JSON.stringify(l)] = true; });
      (a.log || []).forEach(function (l) { if (!seen[JSON.stringify(l)]) moves.push([text_(l.t), key, text_(l.text), text_(l.by)]); });
      if (i === undefined) { at[key] = rows.length; rows.push(assetToRow_(a)); } else rows[i] = assetToRow_(a);
    });
    rows.sort(function (x, y) { return Number(x[0]) - Number(y[0]); });
    write_('Assets', rows);
    append_('Movements', moves);
    return JSON.stringify({saved: list.length});
  });
}

function apiDeleteAsset(no) {
  return locked_(function () {
    write_('Assets', rows_('Assets').filter(function (r) { return r[0] !== String(no); }));
    return JSON.stringify({deleted: no});
  });
}

function apiAuditWrite(ym, json, create) {
  var patch = JSON.parse(json), NAME = {ok: 'Found', damaged: 'Damaged', missing: 'Missing'};
  return locked_(function () {
    var audits = rows_('Audits'), i = -1;
    audits.forEach(function (r, k) { if (r[0] === ym) i = k; });
    if (i < 0) { audits.push([ym, 'open', '', '', '', '', '', '', '', '', '']); i = audits.length - 1; }
    var row = audits[i];
    if (patch.status) row[1] = patch.status;
    if (patch.startedAt !== undefined) row[2] = text_(patch.startedAt);
    if (patch.startedBy !== undefined) row[3] = text_(patch.startedBy);
    if (patch.closedAt !== undefined) row[4] = text_(patch.closedAt);
    if (patch.closedBy !== undefined) row[5] = text_(patch.closedBy);
    if (patch.summary) { var s = patch.summary; row[6] = String(s.total); row[7] = String(s.ok); row[8] = String(s.damaged); row[9] = String(s.missing); row[10] = String(s.pending); }
    if (patch.status === 'open') { row[4] = ''; row[5] = ''; }
    write_('Audits', audits);
    if (patch.checks) {
      var sh = tab_('AuditChecks'), rows = rows_('AuditChecks'), at = {}, fresh = [], changed = [];
      rows.forEach(function (r, k) { at[r[0] + '|' + r[1]] = k; });
      Object.keys(patch.checks).forEach(function (no) {
        var c = patch.checks[no], line = [ym, String(no), NAME[c.r] || '', text_(c.n), text_(c.at), text_(c.by)], k = at[ym + '|' + no];
        if (k === undefined) fresh.push(line); else { rows[k] = line; changed.push(k); }
      });
      if (changed.length > 10) write_('AuditChecks', rows); // many rows at once: one write is much faster
      else changed.forEach(function (k) { sh.getRange(k + 2, 1, 1, 6).setNumberFormat('@').setValues([rows[k]]); });
      append_('AuditChecks', fresh);
    }
    return JSON.stringify({ok: true});
  });
}

function apiSaveMasters(json) {
  var m = JSON.parse(json), rows = [];
  (m.employees || []).forEach(function (e) { rows.push(['Employee', text_(e.name), text_(e.dept), e.active === false ? 'no' : 'yes', '']); });
  var specs = m.specs || {};
  ['departments', 'categories', 'vendors', 'makes'].forEach(function (k) { (m[k] || []).forEach(function (v) { var f = k === 'categories' ? specs[v] : null; rows.push([MTYPES[k], text_(v), '', 'yes', f ? (f.length ? f.join(', ') : '(none)') : '']); }); });
  return locked_(function () { write_('Masters', rows); return JSON.stringify({ok: true}); });
}

/* ---------- attachments go to a Google Drive folder beside the sheet ---------- */
function folder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('ATTACH_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('Asset Register Attachments');
  props.setProperty('ATTACH_FOLDER', f.getId());
  return f;
}
function apiUpload(name, type, b64) {
  var file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), type, name));
  return JSON.stringify({id: file.getId(), name: name, size: file.getSize(), type: type, url: file.getUrl()});
}
function apiDeleteFile(id) {
  DriveApp.getFileById(id).setTrashed(true);
  return JSON.stringify({ok: true});
}
