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
  return { ok: false, error: 'unknown action' };
}

/** Master edits one tree: species, size, height, age or inside-boundary flag. Volume is recalculated. */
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

function refreshSubmissionTotal_(uuid) {
  const T = sheet_('Trees'), H = HEADERS.Trees;
  const rows = T.getRange(2, 1, T.getLastRow() - 1, H.length).getValues().filter(r => r[H.indexOf('Submission UUID')] === uuid);
  const total = round_(rows.reduce((a, r) => a + Number(r[H.indexOf('Volume (m3)')] || 0), 0), 3);
  const S = sheet_('Submissions'), SH = HEADERS.Submissions;
  const ids = S.getRange(2, 1, Math.max(1, S.getLastRow() - 1), 1).getValues().map(r => r[0]);
  const i = ids.indexOf(uuid);
  if (i >= 0) S.getRange(i + 2, SH.indexOf('Total volume (m3)') + 1).setValue(total);
}

/** Called by the Apps Script-hosted dashboard through google.script.run. */
function apiCall(req) { return api_(req || {}); }
