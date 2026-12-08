/**
 * Dashboard sign-in.
 *
 * One master account (created by setup) can see everything, edit tree records, and add or remove
 * view-only accounts. Viewers can only look at the dashboard and download data.
 * Passwords are stored as salted SHA-256 hashes in Script properties (key USERS); sessions last 6 hours.
 */

const SESSION_SECONDS = 6 * 60 * 60;

function users_() { try { return JSON.parse(PROP.getProperty('USERS') || '{}'); } catch (e) { return {}; } }
function saveUsers_(u) { PROP.setProperty('USERS', JSON.stringify(u)); }

function hash_(salt, password) {
  let h = salt + ':' + password;
  for (let i = 0; i < 300; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + h, Utilities.Charset.UTF_8));
  }
  return h;
}
function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }
function randomPassword_() {
  const words = ['Sal', 'Sisau', 'Saj', 'Khayar', 'Chilaune', 'Uttis', 'Kapur', 'Bar', 'Pipal', 'Simal', 'Okhar', 'Lali'];
  const n = () => Math.floor(Math.random() * words.length);
  return words[n()] + '-' + words[n()] + '-' + String(Math.floor(1000 + Math.random() * 9000));
}
function validUsername_(u) { return /^[a-z0-9._-]{3,30}$/.test(u); }

/** Creates the master account once. Returns the new password (or '' if it already exists). */
function ensureMaster_() {
  const u = users_();
  if (Object.keys(u).some(k => u[k].role === 'master')) return '';
  const pw = randomPassword_(), salt = newSalt_();
  u.master = { role: 'master', name: 'Master', salt: salt, hash: hash_(salt, pw), created: new Date().toISOString() };
  saveUsers_(u);
  return pw;
}

/** Run from the editor if the master password is lost: sets a new one and logs it. */
function resetMasterPassword() {
  const u = users_();
  const k = Object.keys(u).find(x => u[x].role === 'master') || 'master';
  const pw = randomPassword_(), salt = newSalt_();
  u[k] = Object.assign(u[k] || { role: 'master', name: 'Master', created: new Date().toISOString() }, { salt: salt, hash: hash_(salt, pw) });
  saveUsers_(u);
  Logger.log('Master username: ' + k + '  new password: ' + pw);
}

function session_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get('tok_' + token);
  if (!v) return null;
  const s = JSON.parse(v), u = users_()[s.u];
  if (!u) return null;                       // account removed since login
  return { username: s.u, role: u.role, name: u.name };
}

/** Single entry point for the dashboard: { action, token, ... } -> result object. */
function api_(req) {
  const a = req.action;
  if (a === 'login') {
    const name = String(req.username || '').trim().toLowerCase();
    const cache = CacheService.getScriptCache(), failKey = 'fail_' + name;
    const fails = Number(cache.get(failKey) || 0);
    if (fails >= 8) return { ok: false, error: 'locked' };
    const u = users_()[name];
    if (!u || hash_(u.salt, String(req.password || '')) !== u.hash) {
      cache.put(failKey, String(fails + 1), 900);
      return { ok: false, error: 'wrong' };
    }
    cache.remove(failKey);
    const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    cache.put('tok_' + token, JSON.stringify({ u: name }), SESSION_SECONDS);
    log_('INFO', '', 'Dashboard login: ' + name);
    return { ok: true, token: token, username: name, role: u.role, name: u.name };
  }

  const s = session_(req.token);
  if (!s) return { ok: false, error: 'session' };
  const isMaster = s.role === 'master';

  if (a === 'logout') { CacheService.getScriptCache().remove('tok_' + req.token); return { ok: true }; }
  if (a === 'data') {
    const d = getDashboardData_();
    d.me = s;
    try { d.users = usersSummary_(isMaster); } catch (err) { d.users = null; log_('ERROR', '', 'usersSummary: ' + err); }
    if (isMaster) {
      d.links = { sheet: SpreadsheetApp.openById(PROP.getProperty('SHEET_ID')).getUrl(), folder: rootFolder_().getUrl() };
    }
    return Object.assign({ ok: true }, d);
  }
  if (a === 'changePassword') {
    const u = users_(), me = u[s.username];
    if (hash_(me.salt, String(req.old || '')) !== me.hash) return { ok: false, error: 'wrong' };
    if (String(req.password || '').length < 8) return { ok: false, error: 'short' };
    me.salt = newSalt_(); me.hash = hash_(me.salt, String(req.password));
    saveUsers_(u);
    log_('INFO', '', 'Password changed: ' + s.username);
    return { ok: true };
  }

  if (a === 'treePhoto') return treePhoto_(req);         // tree photos: any signed-in user

  if (!isMaster) return { ok: false, error: 'forbidden' };

  if (a === 'users') {
    const u = users_();
    return { ok: true, users: Object.keys(u).map(k => ({ username: k, name: u[k].name, role: u[k].role, created: u[k].created })) };
  }
  if (a === 'addUser') {
    const name = String(req.username || '').trim().toLowerCase(), pw = String(req.password || '');
    if (!validUsername_(name)) return { ok: false, error: 'username' };
    if (pw.length < 8) return { ok: false, error: 'short' };
    const u = users_();
    if (u[name]) return { ok: false, error: 'exists' };
    const salt = newSalt_();
    u[name] = { role: 'viewer', name: String(req.name || name).slice(0, 60), salt: salt, hash: hash_(salt, pw), created: new Date().toISOString() };
    saveUsers_(u);
    log_('INFO', '', 'Viewer added by ' + s.username + ': ' + name);
    return { ok: true };
  }
  if (a === 'removeUser') {
    const name = String(req.username || ''), u = users_();
    if (!u[name] || u[name].role === 'master') return { ok: false, error: 'forbidden' };
    delete u[name];
    saveUsers_(u);
    log_('INFO', '', 'Viewer removed by ' + s.username + ': ' + name);
    return { ok: true };
  }
  if (a === 'resetUserPassword') {
    const name = String(req.username || ''), pw = String(req.password || ''), u = users_();
    if (!u[name] || u[name].role === 'master') return { ok: false, error: 'forbidden' };
    if (pw.length < 8) return { ok: false, error: 'short' };
    u[name].salt = newSalt_(); u[name].hash = hash_(u[name].salt, pw);
    saveUsers_(u);
    return { ok: true };
  }
  if (a === 'updateTree') return updateTree_(req, s);
  if (a === 'deleteTree') return deleteTree_(req, s);
  if (a === 'getSubmission') return getSubmission_(req);
  if (a === 'updateSubmission') return updateSubmission_(req, s);
  if (a === 'deleteSubmission') return deleteSubmission_(req, s);
  return { ok: false, error: 'unknown action' };
}

/** Master edits one tree: species, size, height, age, location or inside-boundary flag. Volume is recalculated. */
function updateTree_(req, s) {
  const sh = sheet_('Trees'), H = HEADERS.Trees, col = n => H.indexOf(n);
  const last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'not found' };
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(req.id));
  if (i < 0) return { ok: false, error: 'not found' };
  const rowNo = i + 2, row = sh.getRange(rowNo, 1, 1, H.length).getValues()[0];
  const f = req.fields || {}, changes = [];
  const set = (name, v) => { if (String(row[col(name)]) !== String(v)) { changes.push(name + ': ' + row[col(name)] + ' → ' + v); row[col(name)] = v; } };
  if (f.species) {
    const sp = SPECIES[f.species];
    if (f.species === 'other') {
      const nm = String(f.species_other || '').trim();
      if (!nm) return { ok: false, error: 'species' };
      set('Species code', 'other'); set('Species (English)', nm); set('Species (Nepali)', nm); set('Scientific name', '');
    } else if (sp) {
      set('Species code', f.species); set('Species (English)', sp[0]); set('Species (Nepali)', sp[1]); set('Scientific name', sp[2]);
    } else return { ok: false, error: 'species' };
  }
  if (f.dbh != null && f.dbh !== '') {
    const d = Number(f.dbh); if (!(d > 0 && d < 700)) return { ok: false, error: 'dbh' };
    set('DBH (cm)', round_(d, 2));
  }
  if (f.height != null && f.height !== '') {
    const h = Number(f.height); if (!(h > 0 && h < 120)) return { ok: false, error: 'height' };
    set('Height (m)', round_(h, 2));
  }
  if (f.inside === 'Yes' || f.inside === 'No') set('Inside boundary', f.inside);
  if (f.lat != null && f.lat !== '' && f.lon != null && f.lon !== '') {
    const la = Number(f.lat), lo = Number(f.lon);
    if (!(la > 26 && la < 30.6 && lo > 80 && lo < 88.3)) return { ok: false, error: 'loc' };
    if (Math.abs(la - Number(row[col('Latitude')])) > 1e-7 || Math.abs(lo - Number(row[col('Longitude')])) > 1e-7) {
      const u = utm_(la, lo);
      set('Latitude', round_(la, 7)); set('Longitude', round_(lo, 7));
      set('UTM zone', u.zone + 'N'); set('UTM easting', u.e); set('UTM northing', u.n);
    }
  }
  if (f.age != null && f.age !== '') {
    const g = Number(f.age); if (!(g > 0 && g < 2000)) return { ok: false, error: 'age' };
    set('Age (years)', round_(g, 1));
  }
  if (!changes.length) return { ok: true, changed: 0 };
  set('Volume (m3)', round_(CFG.FORM_FACTOR * Math.PI / 4 * Math.pow(Number(row[col('DBH (cm)')]) / 100, 2) * Number(row[col('Height (m)')]), 4));
  sh.getRange(rowNo, 1, 1, H.length).setValues([row]);
  refreshSubmissionTotal_(row[col('Submission UUID')]);
  log_('INFO', row[col('Submission UUID')], 'Tree ' + req.id + ' edited by ' + s.username + ': ' + changes.join('; '));
  return { ok: true, changed: changes.length };
}

/** Recalculates the tree count and total volume of one submission after an edit or delete. */
function refreshSubmissionTotal_(uuid) {
  const T = sheet_('Trees'), H = HEADERS.Trees;
  const rows = T.getLastRow() > 1 ? T.getRange(2, 1, T.getLastRow() - 1, H.length).getValues().filter(r => r[H.indexOf('Submission UUID')] === uuid) : [];
  const total = round_(rows.reduce((a, r) => a + Number(r[H.indexOf('Volume (m3)')] || 0), 0), 3);
  const S = sheet_('Submissions'), SH = HEADERS.Submissions;
  const rowNo = rowIndex_(S, 1, uuid);
  if (rowNo > 0) {
    S.getRange(rowNo, SH.indexOf('Total volume (m3)') + 1).setValue(total);
    S.getRange(rowNo, SH.indexOf('Tree count') + 1).setValue(rows.length);
  }
}

// ---------------------------------------------------------------- correcting and deleting records (master only)
// Deleted rows are never lost: each one is copied to the "Deleted" tab of the master sheet with who, when and why.
const AREA_M2_ = { ropani: 508.72, aana: 31.80, bigha: 6772.63, kattha: 338.63, dhur: 16.93, sqm: 1, hectare: 10000, acre: 4046.86 };
const SUB_EDIT_ = { owner: 'Owner name', ownerPhone: 'Owner phone', citizenship: 'Citizenship no.', kitta: 'Kitta no.',
  ward: 'Ward', tole: 'Tole', areaValue: 'Declared area', areaUnit: 'Area unit' };

function rowIndex_(sh, col, value) {
  const last = sh.getLastRow(); if (last < 2) return -1;
  const v = sh.getRange(2, col, last - 1, 1).getValues().map(r => String(r[0]));
  const i = v.indexOf(String(value)); return i < 0 ? -1 : i + 2;
}
function deletedSheet_() {
  const ss = SpreadsheetApp.openById(PROP.getProperty('SHEET_ID'));
  let sh = ss.getSheetByName('Deleted');
  if (!sh) {
    sh = ss.insertSheet('Deleted');
    const h = ['Deleted at', 'Deleted by', 'Type', 'ID', 'Submission UUID', 'Reason', 'Record (JSON)'];
    sh.appendRow(h); sh.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#8a1c1c').setFontColor('#FFFFFF'); sh.setFrozenRows(1);
  }
  return sh;
}
function archive_(type, id, uuid, reason, headers, row, s) {
  const rec = {}; headers.forEach((h, i) => { rec[h] = row[i] instanceof Date ? row[i].toISOString() : row[i]; });
  deletedSheet_().appendRow([new Date(), s.username, type, id, uuid, String(reason || '').slice(0, 300), JSON.stringify(rec)]);
}

function deleteTree_(req, s) {
  const sh = sheet_('Trees'), H = HEADERS.Trees, rowNo = rowIndex_(sh, 1, req.id);
  if (rowNo < 0) return { ok: false, error: 'not found' };
  const row = sh.getRange(rowNo, 1, 1, H.length).getValues()[0], uuid = row[H.indexOf('Submission UUID')];
  archive_('tree', req.id, uuid, req.reason, H, row, s);
  sh.deleteRow(rowNo);
  refreshSubmissionTotal_(uuid);
  log_('INFO', uuid, 'Tree ' + req.id + ' deleted by ' + s.username + (req.reason ? ': ' + req.reason : ''));
  return { ok: true };
}

/** Owner and land details of one submission, for the master's edit form (not sent to viewers). */
function getSubmission_(req) {
  const sh = sheet_('Submissions'), H = HEADERS.Submissions, rowNo = rowIndex_(sh, 1, req.uuid);
  if (rowNo < 0) return { ok: false, error: 'not found' };
  const r = sh.getRange(rowNo, 1, 1, H.length).getValues()[0], g = n => r[H.indexOf(n)];
  const f = {}; Object.keys(SUB_EDIT_).forEach(k => { f[k] = String(g(SUB_EDIT_[k]) ?? ''); });
  const status = String(g('E-mail status') || '');
  return { ok: true, uuid: req.uuid, fields: f, place: g('Municipality') + ', ' + g('District'), code: g('Municipality code'),
    submitted: fmtDate_(g('Submitted at')), trees: g('Tree count'), folder: g('Drive folder'), report: g('Report PDF'),
    collector: String(g('Filled by') || ''), collectorPhone: String(g('Login phone') || '').replace(/^'/, ''), role: String(g('Role') || ''),
    sender: String(g('User e-mail') || ''), receivers: String(g('E-mail sent to') || ''), emailStatus: status,
    sendMode: /own phone/.test(status) ? 'device' : 'system', consentTime: fmtDate_(g('Consent time')),
    evidence: evidence_(g('Drive folder')) };
}

/** Photos kept in a submission's Drive folder: documents and the collector's signature (images only). */
function evidence_(folderUrl) {
  const m = String(folderUrl || '').match(/[-\w]{25,}/); if (!m) return [];
  const order = [['Citizenship_back_', 'citBack'], ['Citizenship_', 'cit'], ['Lalpurja_', 'lalpurja'], ['Other_document_', 'otherDoc'], ['Collector_signature', 'signature']];
  const out = [];
  try {
    const it = DriveApp.getFolderById(m[0]).getFiles();
    while (it.hasNext()) {
      const f = it.next(), name = f.getName(), hit = order.find(o => name.indexOf(o[0]) === 0);
      if (!hit || !/^image\//.test(f.getMimeType())) continue;
      out.push({ kind: hit[1], name: name, mime: f.getMimeType(), b64: Utilities.base64Encode(f.getBlob().getBytes()) });
    }
  } catch (err) { log_('WARN', '', 'evidence: ' + err); }
  const rank = k => ['cit', 'citBack', 'lalpurja', 'otherDoc', 'signature'].indexOf(k);
  return out.sort((x, y) => rank(x.kind) - rank(y.kind));
}

/** One tree's photo for the dashboard. */
function treePhoto_(req) {
  const sh = sheet_('Trees'), H = HEADERS.Trees, rowNo = rowIndex_(sh, 1, req.id);
  if (rowNo < 0) return { ok: false, error: 'not found' };
  const m = String(sh.getRange(rowNo, H.indexOf('Photo') + 1).getValue() || '').match(/[-\w]{25,}/);
  if (!m) return { ok: false, error: 'no photo' };
  const f = DriveApp.getFileById(m[0]);
  return { ok: true, id: req.id, mime: f.getMimeType(), b64: Utilities.base64Encode(f.getBlob().getBytes()) };
}

function updateSubmission_(req, s) {
  const sh = sheet_('Submissions'), H = HEADERS.Submissions, rowNo = rowIndex_(sh, 1, req.uuid);
  if (rowNo < 0) return { ok: false, error: 'not found' };
  const row = sh.getRange(rowNo, 1, 1, H.length).getValues()[0], col = n => H.indexOf(n), f = req.fields || {}, changes = [];
  const clean = v => String(v == null ? '' : v).trim().slice(0, 120);
  if (f.owner != null && !clean(f.owner)) return { ok: false, error: 'owner' };
  if (f.kitta != null && !clean(f.kitta)) return { ok: false, error: 'kitta' };
  if (f.ward != null && !(Number(f.ward) >= 1 && Number(f.ward) <= 35)) return { ok: false, error: 'ward' };
  if (f.areaValue != null && !(Number(f.areaValue) > 0)) return { ok: false, error: 'area' };
  if (f.areaUnit != null && !AREA_M2_[f.areaUnit]) return { ok: false, error: 'area' };
  Object.keys(SUB_EDIT_).forEach(k => {
    if (f[k] == null) return;
    const name = SUB_EDIT_[k], text = /citizenship|kitta/.test(k);
    let v = k === 'areaValue' || k === 'ward' ? Number(f[k]) : clean(f[k]);
    if (String(row[col(name)]) === String(v)) return;
    changes.push(name + ': ' + row[col(name)] + ' → ' + v);
    row[col(name)] = text ? "'" + v : v;
  });
  if (!changes.length) return { ok: true, changed: 0 };
  ['Citizenship no.', 'Kitta no.'].forEach(n => { const v = String(row[col(n)]); if (v && v[0] !== "'") row[col(n)] = "'" + v; });
  row[col('Declared area (ha)')] = round_(Number(row[col('Declared area')]) * (AREA_M2_[row[col('Area unit')]] || 0) / 10000, 4);
  sh.getRange(rowNo, 1, 1, H.length).setValues([row]);
  // the tree rows carry copies of kitta and ward
  const T = sheet_('Trees'), TH = HEADERS.Trees;
  if (T.getLastRow() > 1) {
    const tv = T.getRange(2, 1, T.getLastRow() - 1, TH.length).getValues();
    tv.forEach((r, i) => {
      if (r[TH.indexOf('Submission UUID')] !== req.uuid) return;
      T.getRange(i + 2, TH.indexOf('Kitta no.') + 1).setValue(row[col('Kitta no.')]);
      T.getRange(i + 2, TH.indexOf('Ward') + 1).setValue(row[col('Ward')]);
    });
  }
  log_('INFO', req.uuid, 'Submission edited by ' + s.username + ': ' + changes.join('; '));
  return { ok: true, changed: changes.length };
}

/** Deletes a whole submission: the parcel row and all its trees. Drive files are kept. */
function deleteSubmission_(req, s) {
  const S = sheet_('Submissions'), H = HEADERS.Submissions, rowNo = rowIndex_(S, 1, req.uuid);
  if (rowNo < 0) return { ok: false, error: 'not found' };
  const T = sheet_('Trees'), TH = HEADERS.Trees;
  let n = 0;
  if (T.getLastRow() > 1) {
    const tv = T.getRange(2, 1, T.getLastRow() - 1, TH.length).getValues();
    for (let i = tv.length - 1; i >= 0; i--) {
      if (tv[i][TH.indexOf('Submission UUID')] !== req.uuid) continue;
      archive_('tree', tv[i][0], req.uuid, req.reason, TH, tv[i], s);
      T.deleteRow(i + 2); n++;
    }
  }
  const row = S.getRange(rowNo, 1, 1, H.length).getValues()[0];
  archive_('submission', String(row[H.indexOf('Municipality code')]) + '/' + String(row[H.indexOf('Kitta no.')]).replace(/^'/, ''), req.uuid, req.reason, H, row, s);
  S.deleteRow(rowNo);
  log_('INFO', req.uuid, 'Submission deleted by ' + s.username + ' with ' + n + ' trees' + (req.reason ? ': ' + req.reason : ''));
  return { ok: true, trees: n };
}

/** Called by the Apps Script-hosted dashboard through google.script.run. */
function apiCall(req) { return api_(req || {}); }
