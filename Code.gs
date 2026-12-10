/**
 * Office Asset Register: Google Sheets database + web portal.
 * This script lives inside the Google Sheet (Extensions > Apps Script).
 * Files in this project: Code.gs (this file) and Index.html (the portal page).
 * The sheet tabs are created automatically the first time the portal opens.
 */
var TABS = {
  Assets: ['Asset No', 'Vendor', 'Purchase Date', 'Life (months)', 'Depreciable Date', 'Purchase Price', 'Transport / Install', 'Category', 'Department', 'Employee', 'Status', 'Description', 'Make', 'Model', 'Serial No', 'Barcode', 'Remark', 'Updated On', 'Old Attachment', 'Attachments (do not edit)', 'History (do not edit)', 'Details (do not edit)', 'Label Printed'],
  Movements: ['Date', 'Asset No', 'Movement', 'By'],
  Audits: ['Month', 'Status', 'Started On', 'Started By', 'Closed On', 'Closed By', 'Total', 'Found', 'Damaged', 'Missing', 'Not Checked'],
  AuditChecks: ['Month', 'Asset No', 'Result', 'Note', 'Checked On', 'Checked By'],
  Masters: ['Type', 'Name', 'Department', 'Active', 'Detail Fields'],
  Users: ['Username', 'Name', 'Role (admin / staff / viewer)', 'Active', 'New Password (type here to set)', 'Password Hash (do not edit)', 'Salt (do not edit)', 'Last Login']
};
var AKEYS = ['no', 'vendor', 'pdate', 'life', 'ddate', 'price', 'transport', 'cat', 'dept', 'emp', 'status', 'desc', 'make', 'model', 'serial', 'barcode', 'remark', 'updatedAt', 'hadAtt', 'att', 'log', 'specs', 'labelAt'];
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
function apiGetAll(token) {
  var user = auth_(token, 'viewer');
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
      if (r[0] === 'Setting' && r[1] === 'labels') masters.labels = json_(r[4], {});
      if (r[0] === 'Category' && r[4]) masters.specs[r[1]] = r[4] === '(none)' ? [] : r[4].split(',').map(function (x) { return x.trim(); }).filter(String);
    });
  }
  var url = ''; try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  return JSON.stringify({me: user.name, user: user, url: url, assets: assets, audits: audits, masters: masters});
}

function apiSaveAssets(token, json) {
  auth_(token, 'staff');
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

function apiDeleteAsset(token, no) {
  auth_(token, 'admin');
  return locked_(function () {
    write_('Assets', rows_('Assets').filter(function (r) { return r[0] !== String(no); }));
    return JSON.stringify({deleted: no});
  });
}

function apiAuditWrite(token, ym, json, create) {
  auth_(token, 'staff');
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

function apiSaveMasters(token, json) {
  auth_(token, 'staff');
  var m = JSON.parse(json), rows = [];
  (m.employees || []).forEach(function (e) { rows.push(['Employee', text_(e.name), text_(e.dept), e.active === false ? 'no' : 'yes', '']); });
  var specs = m.specs || {};
  ['departments', 'categories', 'vendors', 'makes'].forEach(function (k) { (m[k] || []).forEach(function (v) { var f = k === 'categories' ? specs[v] : null; rows.push([MTYPES[k], text_(v), '', 'yes', f ? (f.length ? f.join(', ') : '(none)') : '']); }); });
  if (m.labels) rows.push(['Setting', 'labels', '', 'yes', JSON.stringify(m.labels)]);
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
function apiUpload(token, name, type, b64) {
  auth_(token, 'staff');
  var file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), type, name));
  return JSON.stringify({id: file.getId(), name: name, size: file.getSize(), type: type, url: file.getUrl()});
}
function apiDeleteFile(token, id) {
  auth_(token, 'staff');
  DriveApp.getFileById(id).setTrashed(true);
  return JSON.stringify({ok: true});
}

/* ---------- sign-in with username and password ----------
 * Users live in the Users tab. To add the first admin, open the Users tab and type:
 *   Username, Name, admin, yes, and a password in "New Password".
 * The password is turned into a salted hash the next time anyone opens the portal,
 * and the typed password is cleared from the sheet.
 */
var ROLES = {viewer: 0, staff: 1, admin: 2};
var SESSION_DAYS = 30;

function role_(r) { var x = String(r[2] || '').trim().toLowerCase(); return ROLES.hasOwnProperty(x) ? x : 'viewer'; }
function userOut_(r) { return {username: r[0], name: r[1] || r[0], role: role_(r)}; }
function findUser_(rows, username) {
  var u = String(username || '').trim().toLowerCase();
  for (var i = 0; i < rows.length; i++) if (rows[i][0] && rows[i][0].trim().toLowerCase() === u) return i;
  return -1;
}
function hash_(pw, salt) {
  var extra = Utilities.newBlob(salt).getBytes();
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  for (var i = 0; i < 500; i++) d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, d.concat(extra));
  return Utilities.base64Encode(d);
}
function setPassword_(r, pw) { var salt = Utilities.getUuid(); r[5] = hash_(pw, salt); r[6] = salt; r[4] = ''; }
/* hash any password typed into the sheet, and tidy the role and active columns */
function applyNewPasswords_() {
  var rows = rows_('Users'), changed = false;
  rows.forEach(function (r) {
    if (!r[0]) return;
    if (r[4]) { setPassword_(r, r[4]); changed = true; }
    var role = role_(r); if (r[2] !== role) { r[2] = role; changed = true; }
    var act = String(r[3]).trim().toLowerCase() === 'no' ? 'no' : 'yes'; if (r[3] !== act) { r[3] = act; changed = true; }
  });
  if (changed) write_('Users', rows);
  return rows;
}
function adminCount_(rows) { return rows.filter(function (r) { return r[0] && r[5] && r[3] !== 'no' && role_(r) === 'admin'; }).length; }
function issueToken_(r) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var props = PropertiesService.getScriptProperties(), now = Date.now(), all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('tok_') === 0) { var t = json_(all[k], {}); if (!t.exp || t.exp < now) props.deleteProperty(k); } });
  props.setProperty('tok_' + token, JSON.stringify({u: r[0], s: r[6], exp: now + SESSION_DAYS * 864e5}));
  return token;
}
/* every API call goes through this: no valid session, no data */
function auth_(token, need) {
  var t = token ? json_(PropertiesService.getScriptProperties().getProperty('tok_' + token), null) : null;
  if (!t || !t.exp || t.exp < Date.now()) throw new Error('AUTH: Please sign in.');
  var rows = rows_('Users'), i = findUser_(rows, t.u);
  if (i < 0 || rows[i][3] === 'no') throw new Error('AUTH: Your account is switched off. Ask your admin.');
  if (rows[i][6] !== t.s) throw new Error('AUTH: Your password was changed. Please sign in again.');
  var u = userOut_(rows[i]);
  if (ROLES[u.role] < ROLES[need]) throw new Error('Your role (' + u.role + ') cannot do this.');
  return u;
}
function apiAuthStatus(token) {
  var rows = locked_(applyNewPasswords_), user = null;
  try { user = auth_(token, 'viewer'); } catch (e) {}
  return JSON.stringify({ready: adminCount_(rows) > 0, user: user});
}
function apiLogin(username, password) {
  var key = 'fail_' + String(username || '').trim().toLowerCase(), cache = CacheService.getScriptCache(), fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Too many wrong passwords. Try again in 10 minutes.');
  return locked_(function () {
    var rows = applyNewPasswords_(), i = findUser_(rows, username), r = rows[i];
    if (i < 0 || r[3] === 'no' || !r[5] || hash_(String(password), r[6]) !== r[5]) {
      cache.put(key, String(fails + 1), 600);
      throw new Error('Wrong username or password.');
    }
    cache.remove(key);
    r[7] = Utilities.formatDate(new Date(), book_().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
    tab_('Users').getRange(i + 2, 8).setNumberFormat('@').setValues([[r[7]]]);
    return JSON.stringify({token: issueToken_(r), user: userOut_(r)});
  });
}
function apiLogout(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty('tok_' + token);
  return JSON.stringify({ok: true});
}
function apiChangePassword(token, oldPw, newPw) {
  var me = auth_(token, 'viewer');
  if (String(newPw).length < 6) throw new Error('The new password needs at least 6 characters.');
  return locked_(function () {
    var rows = rows_('Users'), i = findUser_(rows, me.username), r = rows[i];
    if (hash_(String(oldPw), r[6]) !== r[5]) throw new Error('Your current password is not right.');
    setPassword_(r, String(newPw)); write_('Users', rows);
    apiLogout(token);
    return JSON.stringify({token: issueToken_(r), user: userOut_(r)});
  });
}
function apiListUsers(token) {
  auth_(token, 'admin');
  return JSON.stringify(rows_('Users').filter(function (r) { return r[0]; }).map(function (r) {
    return {username: r[0], name: r[1], role: role_(r), active: r[3] !== 'no', hasPassword: !!r[5], lastLogin: r[7]};
  }));
}
function apiSaveUser(token, json) {
  var me = auth_(token, 'admin'), u = JSON.parse(json);
  var name = String(u.username || '').trim();
  if (!/^[A-Za-z0-9._@-]{3,40}$/.test(name)) throw new Error('Usernames need 3 to 40 letters, numbers or . _ @ -');
  if (u.password && String(u.password).length < 6) throw new Error('Passwords need at least 6 characters.');
  return locked_(function () {
    var rows = rows_('Users'), i = findUser_(rows, name);
    if (u.isNew && i >= 0) throw new Error('The username ' + name + ' is already taken.');
    if (!u.isNew && i < 0) throw new Error('No user named ' + name + '.');
    if (u.isNew) { if (!u.password) throw new Error('Give the new user a password.'); rows.push([name, '', 'viewer', 'yes', '', '', '', '']); i = rows.length - 1; }
    var r = rows[i];
    if (u.name !== undefined) r[1] = String(u.name).trim();
    if (u.role !== undefined) r[2] = ROLES.hasOwnProperty(u.role) ? u.role : 'viewer';
    if (u.active !== undefined) r[3] = u.active ? 'yes' : 'no';
    if (u.password) setPassword_(r, String(u.password));
    if (adminCount_(rows) < 1) throw new Error('Keep at least one active admin.');
    if (r[0].toLowerCase() === me.username.toLowerCase() && (r[3] === 'no' || role_(r) !== 'admin')) throw new Error('You cannot switch off or demote your own account.');
    write_('Users', rows);
    return apiListUsers(token);
  });
}
