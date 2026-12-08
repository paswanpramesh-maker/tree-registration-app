/**
 * Tree Register – backend (Google Apps Script)
 * Runs inside the Google account that owns the registry (data is stored in its Drive).
 *
 * Flow:
 *   Field app (GitHub Pages)  --POST JSON-->  doPost()  -> saved to Queue folder (fast reply)
 *   time trigger (5 min)      --> processQueue() -> Tree IDs, Drive folders, Sheet rows,
 *                                                 CSV + GeoJSON dataset, PDF report, e-mail
 *   doGet()                   --> web dashboard / JSON / GeoJSON for GIS
 *
 * Run setup() once from the editor, then installTriggers(). See the deployment guide.
 */

// ---------------------------------------------------------------- config
const PROP = PropertiesService.getScriptProperties();
const CFG = {
  ROOT_FOLDER_NAME: 'Tree Registration Data',
  SHEET_NAME: 'Tree Registry – Master',
  FORM_FACTOR: Number(PROP.getProperty('FORM_FACTOR') || 0.5),   // stem form factor for volume
  MAX_ATTACH_BYTES: 20 * 1024 * 1024,                              // Gmail limit is 25 MB
  TZ: 'Asia/Kathmandu',
  APP_NAME: 'Tree Register',
  REGISTRY: 'Carbon Management and REDD Forestry Centre (CMRFC), Kathmandu, Nepal',
};

const HEADERS = {
  Submissions: ['Submission UUID', 'Source', 'Submitted at', 'Processed at', 'Login phone', 'Filled by', 'Role',
    'User e-mail', 'Owner name', 'Owner phone', 'Citizenship no.', 'Province', 'District', 'Municipality',
    'Municipality code', 'Ward', 'Tole', 'Kitta no.', 'Map sheet no.', 'Declared area', 'Area unit',
    'Declared area (ha)', 'GPS area (ha)', 'Boundary point count', 'Boundary points (lon lat)', 'Tree count',
    'Total volume (m3)', 'Consent', 'Consent time', 'E-mail sent to', 'E-mail status', 'Drive folder', 'Report PDF',
    'Dataset CSV', 'GeoJSON', 'Report language'],
  Trees: ['Tree ID', 'Submission UUID', 'Province', 'District', 'Municipality', 'Ward', 'Kitta no.', 'Species code',
    'Species (English)', 'Species (Nepali)', 'Scientific name', 'Size type', 'Size value', 'Size unit', 'DBH (cm)',
    'Height value', 'Height unit', 'Height (m)', 'Volume (m3)', 'Latitude', 'Longitude', 'GPS accuracy (m)',
    'UTM zone', 'UTM easting', 'UTM northing', 'Location source', 'Inside boundary', 'Photo', 'Boundary points (lon lat)', 'Age (years)'],
  Municipalities: ['District', 'Municipality key', 'Municipality', 'ID code', 'Last tree number'],
  Log: ['Time', 'Level', 'Submission UUID', 'Message'],
  Devices: ['Device ID', 'First seen', 'Last seen', 'Days used', 'Platform', 'App version', 'Language', 'User name', 'Login phone', 'User e-mail'],
};

// ---------------------------------------------------------------- setup
/** Adds header cells for columns added in later versions (e.g. Age). Safe to run any time. */
function ensureHeaders_() {
  const ss = SpreadsheetApp.openById(PROP.getProperty('SHEET_ID'));
  Object.keys(HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() === 0) return;
    const h = HEADERS[name], cur = sh.getRange(1, 1, 1, h.length).getValues()[0];
    if (cur.some((v, i) => String(v) !== h[i])) {
      sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#2E6B3F').setFontColor('#FFFFFF');
    }
  });
}

/** Run once. Creates the Drive folder, the master Sheet and the secret keys. */
function setup() {
  let root = getFolderByProp_('ROOT_FOLDER_ID');
  if (!root) {
    root = DriveApp.createFolder(CFG.ROOT_FOLDER_NAME);
    PROP.setProperty('ROOT_FOLDER_ID', root.getId());
  }
  ['Queue', 'Queue_done', 'Submissions', 'Exports'].forEach(n => subFolder_(root, n));

  let ss = PROP.getProperty('SHEET_ID') ? SpreadsheetApp.openById(PROP.getProperty('SHEET_ID')) : null;
  if (!ss) {
    ss = SpreadsheetApp.create(CFG.SHEET_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    PROP.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS[name]);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold').setBackground('#2E6B3F').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
    }
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  if (!PROP.getProperty('WEBFORM_KEY')) PROP.setProperty('WEBFORM_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  if (!PROP.getProperty('FORM_FACTOR')) PROP.setProperty('FORM_FACTOR', '0.5');
  if (!PROP.getProperty('ADMIN_EMAIL')) PROP.setProperty('ADMIN_EMAIL', Session.getEffectiveUser().getEmail() || '');

  Logger.log('Root folder: ' + root.getUrl());
  Logger.log('Master sheet: ' + ss.getUrl());
  Logger.log('WEBFORM_KEY (put in web/config.js): ' + PROP.getProperty('WEBFORM_KEY'));
  const pw = ensureMaster_();
  Logger.log(pw ? 'DASHBOARD master username: master   password: ' + pw + '   (change it after first login)'
    : 'Dashboard master account already exists (run resetMasterPassword if the password is lost).');
  Logger.log('ADMIN_EMAIL (copies and alerts): ' + PROP.getProperty('ADMIN_EMAIL'));
}

/** Run once after setup(). Processes the queue every 5 minutes and checks health daily. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('dailyHealthCheck').timeBased().atHour(8).everyDays(1).inTimezone(CFG.TZ).create();
  Logger.log('Triggers installed.');
}

// ---------------------------------------------------------------- web entry points
/** The field app posts each submission here: <web app URL>?key=WEBFORM_KEY */
function doPost(e) {
  if (e && e.parameter && e.parameter.api) {          // dashboard calls: sign-in, data, user management, edits
    let req = {};
    try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad request' }); }
    try { return json_(api_(req)); } catch (err) { log_('ERROR', '', 'api ' + req.action + ': ' + err); return json_({ ok: false, error: String(err) }); }
  }
  const k = e && e.parameter && e.parameter.key;
  if (!k || k !== PROP.getProperty('WEBFORM_KEY')) {
    return json_({ ok: false, error: 'unauthorised' });
  }
  if (e.parameter.report) {                            // the phone fetches its finished PDF report to e-mail it itself
    try { return json_(reportFor_(e.parameter.report, !!e.parameter.nopdf)); }
    catch (err) { log_('ERROR', e.parameter.report, 'reportFor: ' + err); return json_({ ok: false, ready: false, state: 'error' }); }
  }
  if (e.parameter.ping) {
    try { recordDevice_(JSON.parse(e.postData.contents)); return json_({ ok: true }); }
    catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  try {
    const body = JSON.parse(e.postData.contents);
    const uuid = String(body._uuid || Utilities.getUuid()).replace(/[^\w-]/g, '');
    const queue = subFolder_(rootFolder_(), 'Queue');
    queue.createFile(uuid + '.json', e.postData.contents, MimeType.PLAIN_TEXT);
    return json_({ ok: true, queued: uuid });
  } catch (err) {
    log_('ERROR', '', 'doPost: ' + err);
    return json_({ ok: false, error: String(err) });
  }
}

/** Returns the PDF report of one submission, processing it first if it is still in the queue. */
function reportFor_(uuid, noPdf) {
  uuid = String(uuid || '').replace(/[^\w-]/g, '');
  if (!uuid) return { ok: false, ready: false, state: 'error' };
  const h = HEADERS.Submissions;
  const find = () => {
    const sh = sheet_('Submissions'); if (sh.getLastRow() < 2) return null;
    const i = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().indexOf(uuid);
    return i < 0 ? null : sh.getRange(i + 2, 1, 1, h.length).getValues()[0];
  };
  let row = find();
  if (!row) {
    const root = rootFolder_(), it = subFolder_(root, 'Queue').getFilesByName(uuid + '.json');
    if (!it.hasNext()) return { ok: true, ready: false, state: 'not received' };
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) return { ok: true, ready: false, state: 'busy' };
    try {
      ensureHeaders_();
      const f = it.next();
      if (!find()) {
        try { processSubmission_(JSON.parse(f.getBlob().getDataAsString())); f.moveTo(subFolder_(root, 'Queue_done')); }
        catch (err) { f.setDescription('FAILED ' + new Date().toISOString() + ': ' + err); throw err; }
      }
    } finally { lock.releaseLock(); }
    row = find();
    if (!row) return { ok: true, ready: false, state: 'error' };
  }
  const id = String(row[h.indexOf('Report PDF')]).match(/[-\w]{25,}/);
  if (!id) return { ok: true, ready: false, state: 'error' };
  if (noPdf) return { ok: true, ready: true };
  const file = DriveApp.getFileById(id[0]);
  return { ok: true, ready: true, name: file.getName(), b64: Utilities.base64Encode(file.getBlob().getBytes()) };
}

/** Records one app install (device) – called once a day by the field app. */
function recordDevice_(b) {
  const id = String(b.device_id || '').replace(/[^\w-]/g, '').slice(0, 64);
  if (!id) return;
  const clip = (v, n) => String(v || '').replace(/^[=+\-@]/, "'$&").slice(0, n || 80);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(PROP.getProperty('SHEET_ID'));
    let sh = ss.getSheetByName('Devices');
    if (!sh) {
      sh = ss.insertSheet('Devices');
      sh.appendRow(HEADERS.Devices);
      sh.getRange(1, 1, 1, HEADERS.Devices.length).setFontWeight('bold').setBackground('#2E6B3F').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
    }
    const now = new Date(), today = Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd');
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat() : [];
    const i = ids.indexOf(id);
    const info = [clip(b.platform, 30), clip(b.version, 10), clip(b.lang, 5), clip(b.user_name), clip(b.user_phone, 15), clip(b.user_email, 80)];
    if (i < 0) { sh.appendRow([id, now, now, 1].concat(info)); return; }
    const row = i + 2, r = sh.getRange(row, 1, 1, HEADERS.Devices.length).getValues()[0];
    const last = r[2] instanceof Date ? Utilities.formatDate(r[2], CFG.TZ, 'yyyy-MM-dd') : '';
    const keep = (nv, ov) => nv && nv !== "'" ? nv : ov;
    sh.getRange(row, 3, 1, 8).setValues([[now, (Number(r[3]) || 0) + (last === today ? 0 : 1), info[0], info[1], info[2],
      keep(info[3], r[7]), keep(info[4], r[8]), keep(info[5], r[9])]]);
  } finally { lock.releaseLock(); }
}

/** Install and user counts for the dashboard; the list with names only for the master. */
function usersSummary_(withList) {
  const sh = sheet_('Devices');
  const rows = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Devices.length).getValues() : [];
  const cut = Date.now() - 30 * 864e5, byPlatform = {};
  let active = 0;
  rows.forEach(r => { const p = String(r[4] || 'Unknown'); byPlatform[p] = (byPlatform[p] || 0) + 1; if (r[2] instanceof Date && r[2].getTime() >= cut) active++; });
  const sub = sheet_('Submissions'), sh2 = HEADERS.Submissions;
  const phones = sub.getLastRow() > 1 ? sub.getRange(2, sh2.indexOf('Login phone') + 1, sub.getLastRow() - 1, 1).getValues().flat().map(String).filter(Boolean) : [];
  const perPhone = {}; phones.forEach(p => { p = p.replace(/^'/, ''); perPhone[p] = (perPhone[p] || 0) + 1; });
  const out = { installs: rows.length, active30: active, byPlatform: byPlatform, submitters: Object.keys(perPhone).length };
  if (withList) out.list = rows.map(r => [String(r[7] || ''), String(r[8] || '').replace(/^'/, ''), String(r[9] || ''), String(r[4] || ''),
    fmtDate_(r[1]), fmtDate_(r[2]), Number(r[3]) || 0, perPhone[String(r[8] || '').replace(/^'/, '')] || 0])
    .sort((a, b) => String(b[5]).localeCompare(String(a[5])));
  return out;
}

/** The dashboard page (sign-in required inside the page). */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Dashboard').setTitle('Tree Register – Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------- queue processing
function processQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    ensureHeaders_();
    const root = rootFolder_();
    const queue = subFolder_(root, 'Queue'), done = subFolder_(root, 'Queue_done');
    const files = queue.getFiles();
    const started = Date.now();
    while (files.hasNext() && Date.now() - started < 4.5 * 60 * 1000) {
      const f = files.next();
      try {
        processSubmission_(JSON.parse(f.getBlob().getDataAsString()));
        f.moveTo(done);
      } catch (err) {
        log_('ERROR', f.getName(), 'processQueue: ' + err + '\n' + (err.stack || ''));
        f.setDescription('FAILED ' + new Date().toISOString() + ': ' + err);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- core
function processSubmission_(sub) {
  const uuid = String(sub._uuid || val_(sub, 'instanceID') || '').replace('uuid:', '');
  if (!uuid) throw new Error('Submission has no _uuid');
  const subSheet = sheet_('Submissions');
  if (subSheet.getRange('A2:A').getValues().flat().indexOf(uuid) >= 0) {
    log_('INFO', uuid, 'Duplicate ignored');
    return;
  }

  const S = {
    uuid: uuid,
    source: sub._source || 'web',
    submittedAt: sub._submission_time || val_(sub, 'end') || '',
    phone: val_(sub, 'user_phone'), userName: val_(sub, 'user_name'), role: val_(sub, 'user_role'),
    userEmail: val_(sub, 'user_email'), lang: val_(sub, 'pref_lang') || 'en',
    owner: val_(sub, 'owner_name'), ownerPhone: val_(sub, 'owner_phone'), citizenship: val_(sub, 'citizenship_no'),
    province: val_(sub, 'province'), district: val_(sub, 'district'),
    municipality: titleCase_(val_(sub, 'municipality')), ward: val_(sub, 'ward'), tole: val_(sub, 'tole'),
    kitta: val_(sub, 'kitta_no'), mapSheet: val_(sub, 'map_sheet_no'),
    areaValue: num_(val_(sub, 'area_value')), areaUnit: val_(sub, 'area_unit'), areaHa: num_(val_(sub, 'area_ha')),
    consent: val_(sub, 'consent'), consentTime: val_(sub, 'consent_time') || sub._submission_time || '',
    email: '',
  };
  // recipients: the user's own e-mail from the login page plus any addresses added at submission
  // 'device': the user e-mails the data from their own phone; the system then sends only the office copy
  S.sendMode = val_(sub, 'send_mode') === 'device' ? 'device' : 'system';
  S.senderEmail = emailList_(val_(sub, 'sender_email') || S.userEmail)[0] || '';
  S.receivers = emailList_(val_(sub, 'final_email'));      // typed by the user; older app versions sent the user's own e-mail here
  S.recipients = S.sendMode === 'device' ? [] : S.receivers;
  S.collectorName = val_(sub, 'collector_name') || S.userName;
  S.email = S.receivers.join(', ');

  // boundary
  S.boundary = rep_(sub, 'boundary').map(r => { const g = parseGeo_(val_(r, 'bp_point')); if (g) g.src = val_(r, 'bp_src') || ''; return g; }).filter(Boolean);
  if (S.boundary.length < 3) throw new Error('Fewer than 3 boundary points');
  S.boundaryText = S.boundary.map(p => p.lon.toFixed(7) + ' ' + p.lat.toFixed(7)).join(', ');
  S.gpsAreaHa = polygonAreaHa_(S.boundary);

  // Tree IDs – numbered within the municipality, unique across Nepal
  const code = municipalityCode_(S.district, S.municipality);
  S.muniCode = code;
  const treeRows = rep_(sub, 'trees');
  const firstSeq = reserveTreeNumbers_(S.district, S.municipality, treeRows.length);

  const attachments = sub._attachments || [];
  S.trees = treeRows.map((r, i) => {
    const pt = parseGeo_(val_(r, 'tree_point')) || {};
    const spCode = val_(r, 'species');
    const sp = SPECIES[spCode] || ['', '', ''];
    const other = val_(r, 'species_other');
    const dbh = num_(val_(r, 'dbh_cm')), h = num_(val_(r, 'height_m'));
    const u = pt.lat != null ? utm_(pt.lat, pt.lon) : {};
    return {
      id: code + '-' + String(firstSeq + i).padStart(4, '0'),
      spCode: spCode,
      spEn: spCode === 'other' ? other : sp[0], spNe: spCode === 'other' ? other : sp[1], sci: spCode === 'other' ? '' : sp[2],
      sizeType: val_(r, 'size_type'), sizeValue: num_(val_(r, 'size_value')), sizeUnit: val_(r, 'size_unit'),
      dbh: dbh, heightValue: num_(val_(r, 'height_value')), heightUnit: val_(r, 'height_unit'), height: h,
      volume: round_(CFG.FORM_FACTOR * Math.PI / 4 * Math.pow(dbh / 100, 2) * h, 4),
      lat: pt.lat, lon: pt.lon, acc: pt.acc, utmZone: u.zone ? u.zone + 'N' : '', utmE: u.e, utmN: u.n,
      src: val_(r, 'tree_src') || 'gps',
      // the field user's choice wins; the map test is only a fallback (GPS can be off in the hills)
      inside: val_(r, 'in_boundary') === 'no' ? 'No' : val_(r, 'in_boundary') === 'yes' ? 'Yes'
        : pt.lat != null ? (pointInPolygon_(pt, S.boundary) ? 'Yes' : 'No') : '',
      photo: val_(r, 'tree_photo'),
      age: num_(val_(r, 'age_years')) || '',
    };
  });
  S.totalVolume = round_(S.trees.reduce((a, t) => a + t.volume, 0), 3);

  // Drive folder for this submission
  const subRoot = subFolder_(rootFolder_(), 'Submissions');
  const folder = subFolder_(subFolder_(subFolder_(subRoot, S.district || 'Unknown'), S.municipality || 'Unknown'),
    code + '_kitta-' + safe_(S.kitta) + '_' + uuid.slice(0, 8));
  S.folderUrl = folder.getUrl();

  // documents
  const docs = [];
  S.annex = [];
  // data collector's signature (drawn on the phone)
  const sigName = val_(sub, 'collector_signature');
  const sigBlob = sigName ? downloadAttachment_(attachments, sigName) : null;
  if (sigBlob) { S.signature = Utilities.base64Encode(sigBlob.getBytes()); folder.createFile(sigBlob.setName('Collector_signature.png')); }
  [['doc_citizenship', 'Citizenship'], ['doc_citizenship_back', 'Citizenship_back'], ['doc_lalpurja', 'Lalpurja'],
   ['doc_other', 'Other_document']].forEach(([field, label]) => {
    const fname = val_(sub, field);
    if (!fname) return;
    const blob = downloadAttachment_(attachments, fname);
    if (!blob) { log_('WARN', uuid, 'Attachment not found: ' + fname); return; }
    blob.setName(label + '_' + fname);
    if (/^image\//.test(blob.getContentType())) S.annex.push({ label: label, mime: blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) });
    else S.annex.push({ label: label, pdfName: fname });
    folder.createFile(blob);
    docs.push({ label: label });
  });
  // tree photos are stored in Drive (not e-mailed)
  const photoFolder = S.trees.some(t => t.photo) ? subFolder_(folder, 'Tree_photos') : null;
  S.trees.forEach(t => {
    if (!t.photo) return;
    const b = downloadAttachment_(attachments, t.photo);
    if (b) { b.setName(t.id + '_' + t.photo); t.photoUrl = photoFolder.createFile(b).getUrl();
      if (/^image\//.test(b.getContentType())) { t.photoMime = b.getContentType(); t.photoB64 = Utilities.base64Encode(b.getBytes()); } }
  });

  // dataset files
  const csv = folder.createFile(Utilities.newBlob('﻿' + buildCsv_(S), 'text/csv', 'Dataset_' + code + '_kitta-' + safe_(S.kitta) + '.csv'));
  const geo = folder.createFile(Utilities.newBlob(JSON.stringify(buildGeoJSON_(S), null, 1), 'application/geo+json',
    'Map_' + code + '_kitta-' + safe_(S.kitta) + '.geojson'));
  const reportBlob = Utilities.newBlob(buildReportHtml_(S, docs), 'text/html', 'report.html')
    .getAs(MimeType.PDF).setName('Registration_Report_' + code + '_kitta-' + safe_(S.kitta) + '.pdf');
  const report = folder.createFile(reportBlob);

  // e-mail
  let emailStatus = 'not sent';
  if (S.consent === 'agree') {
    try {
      emailStatus = (S.sendMode === 'device' ? 'user e-mails from own phone; ' : '') +
        sendEmail_(S, [reportBlob], csv, geo);
    } catch (err) {
      emailStatus = 'FAILED: ' + err;
      log_('ERROR', uuid, 'E-mail: ' + err);
    }
  }

  // write rows (only after everything above succeeded)
  subSheet.appendRow([uuid, S.source, S.submittedAt, new Date(), S.phone, S.userName, S.role, S.userEmail, S.owner,
    S.ownerPhone, "'" + S.citizenship, S.province, S.district, S.municipality, code, S.ward, S.tole, "'" + S.kitta,
    S.mapSheet, S.areaValue, S.areaUnit, S.areaHa, S.gpsAreaHa, S.boundary.length, S.boundaryText, S.trees.length,
    S.totalVolume, S.consent, S.consentTime, S.email, emailStatus, S.folderUrl, report.getUrl(), csv.getUrl(),
    geo.getUrl(), S.lang]);
  if (S.trees.length) {
    const rows = S.trees.map(t => [t.id, uuid, S.province, S.district, S.municipality, S.ward, "'" + S.kitta, t.spCode,
      t.spEn, t.spNe, t.sci, t.sizeType, t.sizeValue, t.sizeUnit, t.dbh, t.heightValue, t.heightUnit, t.height,
      t.volume, t.lat, t.lon, t.acc, t.utmZone, t.utmE, t.utmN, t.src, t.inside, t.photoUrl || '', S.boundaryText, t.age]);
    const sh = sheet_('Trees');
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
  log_('INFO', uuid, 'Processed: ' + S.trees.length + ' trees, ' + code + ', e-mail ' + emailStatus);
}

// ---------------------------------------------------------------- tree ID numbering
/**
 * ID code = first letter of district + first letter of municipality (e.g. Morang + Belbari = MB).
 * If another municipality already uses the same two letters, the newcomer gets the next free code
 * (MBe, MBel, ... then MB2, MB3) so every tree ID stays unique in Nepal.
 */
function municipalityCode_(district, municipality) {
  const sh = sheet_('Municipalities');
  const key = municipality.toLowerCase().replace(/\s+/g, ' ').trim();
  const data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
  const hit = data.find(r => r[0] === district && r[1] === key);
  if (hit) return hit[3];
  const used = new Set(data.map(r => r[3]));
  const d = district.charAt(0).toUpperCase();
  const m = municipality.replace(/[^A-Za-z]/g, '');
  let code = d + m.charAt(0).toUpperCase();
  for (let n = 2; used.has(code) && n <= m.length; n++) code = d + m.charAt(0).toUpperCase() + m.slice(1, n).toLowerCase();
  for (let n = 2; used.has(code); n++) code = d + m.charAt(0).toUpperCase() + n;
  sh.appendRow([district, key, municipality, code, 0]);
  return code;
}

/** Reserves `count` consecutive numbers for the municipality and returns the first one. */
function reserveTreeNumbers_(district, municipality, count) {
  const sh = sheet_('Municipalities');
  const key = municipality.toLowerCase().replace(/\s+/g, ' ').trim();
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const idx = data.findIndex(r => r[0] === district && r[1] === key);
  const last = Number(data[idx][4]) || 0;
  sh.getRange(idx + 2, 5).setValue(last + count);
  return last + 1;
}

// ---------------------------------------------------------------- outputs
function buildCsv_(S) {
  const head = ['Tree ID', 'Species (English)', 'Species (Nepali)', 'Scientific name', 'Age (years)', 'Size type', 'Size value',
    'Size unit', 'DBH (cm)', 'Height value', 'Height unit', 'Height (m)', 'Volume (m3)', 'Latitude', 'Longitude',
    'GPS accuracy (m)', 'UTM zone', 'UTM easting', 'UTM northing', 'Location source', 'Inside boundary', 'District',
    'Municipality', 'Ward', 'Kitta no.', 'Boundary points (lon lat)'];
  const lines = [head].concat(S.trees.map(t => [t.id, t.spEn, t.spNe, t.sci, t.age, t.sizeType, t.sizeValue, t.sizeUnit,
    t.dbh, t.heightValue, t.heightUnit, t.height, t.volume, t.lat, t.lon, t.acc, t.utmZone, t.utmE, t.utmN, t.src, t.inside, S.district, S.municipality,
    S.ward, S.kitta, S.boundaryText]));
  return lines.map(r => r.map(csvCell_).join(',')).join('\r\n');
}

function buildGeoJSON_(S) {
  const ring = S.boundary.map(p => [p.lon, p.lat]);
  ring.push(ring[0]);
  const feats = [{
    type: 'Feature',
    geometry: { type: 'Polygon', coordinates: [ring] },
    properties: { feature: 'parcel_boundary', submission: S.uuid, district: S.district, municipality: S.municipality,
      ward: S.ward, kitta: S.kitta, declared_area_ha: S.areaHa, gps_area_ha: S.gpsAreaHa, trees: S.trees.length,
      volume_m3: S.totalVolume },
  }];
  S.trees.forEach(t => {
    if (t.lat == null) return;
    feats.push({ type: 'Feature', geometry: { type: 'Point', coordinates: [t.lon, t.lat] },
      properties: { feature: 'tree', tree_id: t.id, species: t.spEn, species_ne: t.spNe, scientific: t.sci, age_years: t.age,
        dbh_cm: t.dbh, height_m: t.height, volume_m3: t.volume, utm: t.utmZone + ' ' + t.utmE + ' ' + t.utmN,
        location_source: t.src, inside_boundary: t.inside } });
  });
  return { type: 'FeatureCollection', features: feats };
}

/**
 * Registration report (HTML, converted to PDF). Three main sections: 1 owner, 2 land parcel with boundary
 * coordinates, 3 trees; then methods, data quality and declarations. Laid out like a field inventory
 * record for carbon projects: unique IDs, WGS 84 coordinates with accuracy, measurement protocol and sign-off.
 */
function buildReportHtml_(S, docs) {
  const ne = S.lang === 'ne';
  const L = (en, np) => ne ? np + '<span class="en"> / ' + en + '</span>' : en + '<span class="np"> / ' + np + '</span>';
  const e = esc_, dash = v => (v === '' || v == null) ? '–' : e(v);
  const n = (v, d) => (v === '' || v == null || isNaN(v)) ? '–' : Number(v).toFixed(d);
  const median = a => { const b = a.filter(x => x > 0).sort((x, y) => x - y); return b.length ? b[Math.floor((b.length - 1) / 2)] : null; };
  const srcName = s => ({ gps: 'GPS (averaged)', map: 'Satellite map', manual: 'Typed coordinates' }[s] || s || '–');
  const unitName = u => ({ ropani: 'ropani', aana: 'aana', bigha: 'bigha', kattha: 'kattha', dhur: 'dhur', sqm: 'm²', hectare: 'ha', acre: 'acre' }[u] || u);
  const reportId = 'TR-' + S.muniCode + '-' + safe_(S.kitta) + '-' + S.uuid.slice(0, 8).toUpperCase();
  S.reportId = reportId;
  const issued = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') + ' NPT';
  const when = v => { try { return Utilities.formatDate(new Date(v), CFG.TZ, 'yyyy-MM-dd HH:mm') + ' NPT'; } catch (err) { return e(v); } };

  // figures
  const trees = S.trees, nT = trees.length;
  const ba = t => Math.PI / 4 * Math.pow(t.dbh / 100, 2);
  const totBA = trees.reduce((a, t) => a + ba(t), 0);
  const ages = trees.map(t => Number(t.age)).filter(x => x > 0);
  const meanAge = ages.length ? ages.reduce((a, b) => a + b, 0) / ages.length : null;
  const inside = trees.filter(t => t.inside !== 'No').length;
  const areaRef = S.gpsAreaHa || S.areaHa;
  const diffPct = S.areaHa ? (S.gpsAreaHa - S.areaHa) / S.areaHa * 100 : null;
  const zones = {}; S.boundary.forEach(p => { zones[utm_(p.lat, p.lon).zone] = 1; });
  const zoneTxt = Object.keys(zones).map(z => 'UTM ' + z + 'N (EPSG:326' + z + ')').join(', ');
  const sp = {};
  trees.forEach(t => {
    const k = t.spCode === 'other' ? 'other:' + t.spEn : t.spCode;
    const o = sp[k] = sp[k] || { local: ne ? t.spNe : t.spEn, sci: t.sci, n: 0, ba: 0, v: 0, dbh: 0, h: 0, age: [] };
    o.n++; o.ba += ba(t); o.v += t.volume; o.dbh += t.dbh; o.h += t.height; if (Number(t.age) > 0) o.age.push(Number(t.age));
  });
  const bpAcc = median(S.boundary.map(p => Number(p.acc))), trAcc = median(trees.map(t => Number(t.acc)));
  const gpsTrees = trees.filter(t => t.src === 'gps'), good = gpsTrees.filter(t => Number(t.acc) > 0 && Number(t.acc) <= 5).length;
  const srcCount = list => { const c = {}; list.forEach(x => { const k = srcName(x.src); c[k] = (c[k] || 0) + 1; }); return Object.keys(c).map(k => k + ': ' + c[k]).join(', ') || '–'; };

  // map (Google static map: satellite with boundary and trees); skipped quietly if unavailable
  let mapImg = '';
  try {
    const m = Maps.newStaticMap().setSize(640, 360).setMapType(Maps.StaticMap.Type.HYBRID)
      .setPathStyle(3, '0xFFD54AFF', '0xFFD54A33').beginPath();
    S.boundary.forEach(p => m.addPoint(p.lat, p.lon));
    m.addPoint(S.boundary[0].lat, S.boundary[0].lon).endPath();
    m.setMarkerStyle(Maps.StaticMap.MarkerSize.SMALL, '0x3FBF5A', 'T');
    trees.slice(0, 80).forEach(t => { if (t.lat != null) m.addMarker(t.lat, t.lon); });
    mapImg = '<img src="data:image/png;base64,' + Utilities.base64Encode(m.getBlob().getBytes()) + '" width="640" height="360" style="width:100%;max-width:640px;border:1px solid #9aa79e">';
  } catch (err) { log_('WARN', S.uuid, 'Report map skipped: ' + err); }

  const kv = rows => '<table class="kv">' + rows.map(r => '<tr><th>' + r[0] + '</th><td>' + r[1] + '</td>' +
    (r[2] ? '<th>' + r[2] + '</th><td>' + r[3] + '</td>' : '<td colspan="2" class="blank"></td>') + '</tr>').join('') + '</table>';
  const grid = (head, body, cls) => '<table class="grid ' + (cls || '') + '"><tr>' + head.map(h => '<th bgcolor="#e3efe6">' + h + '</th>').join('') + '</tr>' +
    body.map(r => '<tr>' + r.map(c => '<td>' + c + '</td>').join('') + '</tr>').join('') + '</table>';
  const sec = (no, en, np, sub) => '<h2><span class="no">' + no + '.</span>' + L(en, np) + '</h2>' + (sub ? '<p class="lead">' + sub + '</p>' : '');

  const css = '<style>' +
    'body{font-family:"Noto Sans","Noto Sans Devanagari",Arial,sans-serif;font-size:9pt;color:#1f2a22;margin:0}' +
    '.band{border-top:6px solid #1f5b35;border-bottom:2px solid #1f5b35;padding:8px 2px}.band td{border:0;vertical-align:middle}' +
    '.brand{font-size:20pt;font-weight:bold;letter-spacing:1px;color:#1f5b35}.sub{font-size:10pt;color:#3d4a41}.rid{text-align:right;font-size:8.5pt;line-height:1.6;color:#1f2a22}' +
    '.status{background:#fff6d8;border:1px solid #e9cf7a;padding:5px 8px;font-size:8pt;margin:8px 0}' +
    '.kpi{width:100%;border-collapse:separate;border-spacing:4px 0;margin:6px 0 4px}.kpi td{background:#edf5ef;border:1px solid #c5dccb;text-align:center;padding:6px 2px;width:16.6%}' +
    '.kpi b{display:block;font-size:14pt;color:#1f5b35}.kpi span{font-size:7.5pt;color:#4d5a51}' +
    'h2{font-size:11.5pt;color:#1f5b35;border-bottom:2px solid #1f5b35;padding-bottom:2px;margin:16px 0 6px}' +
    'h2 .no{color:#1f5b35;margin-right:7px}' +
    'h3{font-size:9.5pt;color:#1f5b35;margin:10px 0 4px}.lead{font-size:8pt;color:#4d5a51;margin:0 0 6px}' +
    'table{border-collapse:collapse;width:100%;font-size:8.5pt}td,th{font-size:inherit}' +
    '.kv th,.kv td{border:1px solid #c9d3cc;padding:4px 6px;text-align:left;vertical-align:top}.kv th{background:#f1f6f2;width:19%;font-weight:600;font-size:8pt}.kv td{width:31%}.kv td.blank{background:#fafcfa}' +
    '.grid th{background:#e3efe6;color:#1f5b35;font-weight:bold;font-size:7.5pt;padding:4px 4px;text-align:left;border:1px solid #9fbfa8;border-bottom:2px solid #1f5b35}' +
    '.grid td{border:1px solid #d3dbd5;padding:3px 4px;font-size:8pt;vertical-align:top}.grid tr:nth-child(even) td{background:#f6f9f7}' +
    '.ax{margin:6px 0 12px;page-break-inside:avoid}.axl{font-weight:bold;font-size:9pt;margin:0 0 4px}' +
    '.grid.inv td{font-size:7pt;padding:2px 3px}.grid.inv th{font-size:6.6pt;padding:3px 3px}.grid.inv .note{font-size:6pt;margin:0}' +
    '.grid tr.tot td{background:#e3efe6;font-weight:bold}.num{text-align:right}.en,.np{color:#6b776e;font-weight:normal}' +
    '.note{font-size:7.5pt;color:#4d5a51}.sign td{height:46px;border:1px solid #c9d3cc;padding:4px 6px;vertical-align:top;font-size:8pt}' +
    '.sign th{background:#f1f6f2;border:1px solid #c9d3cc;padding:4px 6px;font-size:8pt;text-align:left}' +
    '.foot{border-top:1px solid #c9d3cc;margin-top:14px;padding-top:5px;font-size:7pt;color:#6b776e}ul{margin:2px 0 4px 16px;padding:0}li{margin:1px 0}' +
    '</style>';

  const head = '<div class="band"><table><tr><td><div class="brand">TREE REGISTER</div>' +
    '<div class="sub">' + L('Private Tree Registration Report', 'निजी रूख दर्ता प्रतिवेदन') + '</div></td>' +
    '<td class="rid">' + L('Report ID', 'प्रतिवेदन नं.') + ': <b>' + reportId + '</b><br>' + L('Issued', 'जारी मिति') + ': ' + issued +
    '<br>' + L('Field data submitted', 'तथ्याङ्क पेस') + ': ' + when(S.submittedAt) + '</td></tr></table></div>' +
    '<div class="status"><b>' + L('Record status', 'अभिलेखको अवस्था') + ':</b> ' +
    (S.signature ? L('Field registration, verified and signed by the data collector', 'तथ्याङ्क सङ्कलकले प्रमाणित गरी हस्ताक्षर गरेको क्षेत्र दर्ता') + ' (' + e(S.collectorName) + ').'
      : L('Field registration, declared by the owner or an authorised person.', 'जग्गाधनी वा अधिकारप्राप्त व्यक्तिले घोषणा गरेको क्षेत्र दर्ता।')) +
    ' &nbsp;|&nbsp; <b>' + L('Registry', 'दर्ता निकाय') + ':</b> ' + e(CFG.REGISTRY) + '</div>' +
    '<table class="kpi"><tr>' +
    [[nT, L('Trees registered', 'दर्ता रूख')], [Object.keys(sp).length, L('Species', 'प्रजाति')],
     [n(areaRef, 4), L('Parcel area (ha)', 'क्षेत्रफल (हे.)')], [n(totBA, 3), L('Basal area (m²)', 'आधार क्षेत्रफल (व.मि.)')],
     [n(S.totalVolume, 3), L('Stem volume (m³)', 'काण्ड आयतन (घ.मि.)')], [meanAge ? n(meanAge, 1) : '–', L('Mean age (years)', 'औसत उमेर (वर्ष)')]]
      .map(k => '<td><b>' + k[0] + '</b><span>' + k[1] + '</span></td>').join('') + '</tr></table>';

  // 1. owner
  const address = [S.tole, e(S.municipality) + (S.ward ? ' – ' + L('Ward', 'वडा') + ' ' + e(S.ward) : ''), S.district, S.province, 'Nepal']
    .filter(Boolean).map((x, i) => i === 1 ? x : e(x)).join(', ');
  const s1 = sec('1', 'Private tree owner', 'निजी रूखधनी') + kv([
    [L('Owner name', 'धनीको नाम'), '<b>' + dash(S.owner) + '</b>', L('Citizenship certificate no.', 'नागरिकता नं.'), dash(S.citizenship)],
    [L('Owner phone', 'धनीको फोन'), dash(S.ownerPhone || S.phone), L('Owner ID in registry', 'दर्ता अभिलेख नं.'), e(S.uuid)],
    [L('Permanent address', 'स्थायी ठेगाना'), address, '', ''],
    [L('Data collected by', 'तथ्याङ्क सङ्कलक'), dash(S.userName) + ' (' + dash(S.role) + ')', L('Collector mobile', 'सङ्कलकको मोबाइल'), dash(S.phone)],
    [L('Consent', 'सहमति'), (S.consent === 'agree' ? L('Given electronically', 'विद्युतीय रूपमा दिइएको') : L('Not given', 'दिइएको छैन')) +
      ' – ' + when(S.consentTime), L('Report sender', 'प्रतिवेदन पठाउने'), dash(S.senderEmail || S.userEmail) + '<br><span class="note">' +
      (S.sendMode === 'device' ? L('from own e-mail app', 'आफ्नै इमेल एपबाट') : L('via Tree Register', 'ट्री रजिस्टरमार्फत')) + '</span>'],
    [L('Report receivers', 'प्रतिवेदन पाउने'), dash(S.email), '', ''],
  ]);

  // 2. land
  const bpRows = S.boundary.map((p, i) => { const u = utm_(p.lat, p.lon);
    return ['P' + (i + 1), '<span class="num">' + n(p.lat, 7) + '</span>', '<span class="num">' + n(p.lon, 7) + '</span>', u.zone + 'N',
      '<span class="num">' + n(u.e, 1) + '</span>', '<span class="num">' + n(u.n, 1) + '</span>',
      '<span class="num">' + (Number(p.acc) > 0 ? n(p.acc, 1) : '–') + '</span>', srcName(p.src)]; });
  const wkt = 'POLYGON((' + S.boundary.concat([S.boundary[0]]).map(p => p.lon.toFixed(7) + ' ' + p.lat.toFixed(7)).join(', ') + '))';
  const s2 = sec('2', 'Land parcel', 'जग्गाको विवरण') + kv([
    [L('Parcel ID', 'कित्ता परिचय'), '<b>' + e(S.muniCode + '/' + S.kitta) + '</b>', L('Kitta no.', 'कित्ता नं.'), dash(S.kitta)],
    [L('Location', 'स्थान'), e([S.municipality + '-' + S.ward, S.tole, S.district, S.province].filter(Boolean).join(', ')), L('Land use', 'भू-उपयोग'), L('Private land (trees on private land)', 'निजी जग्गा (निजी जग्गाका रूख)')],
    [L('Area in ownership certificate', 'लालपुर्जाअनुसार क्षेत्रफल'), n(S.areaValue, 2) + ' ' + e(unitName(S.areaUnit)) + ' = <b>' + n(S.areaHa, 4) + ' ha</b>',
      L('Area from boundary survey', 'सिमाना नापअनुसार क्षेत्रफल'), '<b>' + n(S.gpsAreaHa, 4) + ' ha</b>' + (diffPct != null ? ' (' + (diffPct >= 0 ? '+' : '') + n(diffPct, 1) + '%)' : '')],
    [L('Boundary vertices', 'सिमाना बिन्दु'), S.boundary.length + (bpAcc ? ' · ' + L('median accuracy', 'मध्यिका शुद्धता') + ' ± ' + n(bpAcc, 1) + ' m' : ''),
      L('Coordinate reference system', 'निर्देशाङ्क प्रणाली'), 'WGS 84 (EPSG:4326); ' + zoneTxt],
  ]) + (mapImg ? '<h3>' + L('Map: parcel boundary (yellow) and trees (green)', 'नक्सा: सिमाना (पहेँलो) र रूख (हरियो)') + '</h3>' + mapImg : '') +
    '<h3>' + L('2.1 Boundary coordinates', '२.१ सिमानाका निर्देशाङ्क') + '</h3>' +
    grid(['Point', 'Latitude (°N)', 'Longitude (°E)', 'UTM zone', 'Easting (m)', 'Northing (m)', 'Accuracy ± m', 'Method'], bpRows) +
    '<p class="note">WKT: ' + e(wkt) + '</p>';

  // 3. trees
  const spRows = Object.keys(sp).map(k => { const o = sp[k];
    return [e(o.local), '<i>' + dash(o.sci) + '</i>', '<span class="num">' + o.n + '</span>',
      '<span class="num">' + (o.age.length ? n(o.age.reduce((a, b) => a + b, 0) / o.age.length, 1) : '–') + '</span>',
      '<span class="num">' + n(o.dbh / o.n, 1) + '</span>', '<span class="num">' + n(o.h / o.n, 1) + '</span>',
      '<span class="num">' + n(o.ba, 4) + '</span>', '<span class="num">' + n(o.v, 3) + '</span>']; });
  const spTable = grid(['Species', 'Scientific name', 'Trees', 'Mean age (yr)', 'Mean DBH (cm)', 'Mean height (m)', 'Basal area (m²)', 'Volume (m³)'], spRows)
    .replace('</table>', '<tr class="tot"><td>' + L('Total', 'जम्मा') + '</td><td></td><td class="num">' + nT + '</td><td class="num">' + (meanAge ? n(meanAge, 1) : '–') +
      '</td><td></td><td></td><td class="num">' + n(totBA, 4) + '</td><td class="num">' + n(S.totalVolume, 3) + '</td></tr></table>');
  // one table per tree: measurements and location side by side, so each row can be checked in the field
  const invRows = trees.map(t => { const ok = t.lat != null;
    return ['<b>' + t.id + '</b>' + (t.photo ? '<br><span class="note">' + L('photo', 'फोटो') + '</span>' : ''),
      e(ne ? t.spNe : t.spEn) + (t.sci ? '<br><i>' + e(t.sci) + '</i>' : ''),
      '<span class="num">' + dash(t.age) + '</span>',
      '<span class="num">' + n(t.dbh, 1) + '</span><br><span class="note">' + e(t.sizeType) + ' ' + n(t.sizeValue, 1) + ' ' + e(t.sizeUnit) + '</span>',
      '<span class="num">' + n(t.height, 1) + '</span>', '<span class="num">' + n(ba(t), 4) + '</span>', '<span class="num">' + n(t.volume, 4) + '</span>',
      ok ? '<span class="num">' + n(t.lat, 7) + '</span>' : '–', ok ? '<span class="num">' + n(t.lon, 7) + '</span>' : '–',
      ok ? '<span class="num">' + dash(t.utmZone) + '<br>' + n(t.utmE, 1) + ' E<br>' + n(t.utmN, 1) + ' N</span>' : '–',
      (Number(t.acc) > 0 ? '<span class="num">' + n(t.acc, 1) + '</span><br>' : '') + '<span class="note">' + srcName(t.src) + '</span>',
      t.inside === 'No' ? 'No' : 'Yes']; });
  const s3 = sec('3', 'Trees', 'रूखको विवरण', L(nT + ' trees registered; ' + inside + ' recorded inside the parcel boundary. Tree IDs are unique and permanent in the registry.',
      nT + ' रूख दर्ता; ' + inside + ' सिमानाभित्र अभिलेख। रूख आईडी अद्वितीय र स्थायी हुन्।')) +
    '<h3>' + L('3.1 Summary by species', '३.१ प्रजातिगत सारांश') + '</h3>' + spTable +
    '<h3>' + L('3.2 Tree inventory with GPS location', '३.२ रूखको सूची र जीपीएस स्थान') + '</h3>' +
    grid(['Tree ID', 'Species', 'Age (yr)', 'DBH (cm)<br>as measured at 1.3 m', 'Height (m)', 'Basal area (m²)', 'Volume (m³)',
      'Latitude (°N)', 'Longitude (°E)', 'UTM zone, easting, northing (m)', 'GPS accuracy ± m, method', 'Inside boundary'], invRows, 'inv');

  // 4. methods, quality, declarations
  const s4 = sec('4', 'Methods, data quality and verification', 'विधि, तथ्याङ्क गुणस्तर र प्रमाणीकरण') +
    '<h3>' + L('4.1 Measurement methods', '४.१ नाप्ने विधि') + '</h3><ul>' +
    '<li>DBH: stem girth or diameter measured at 1.3 m above ground; DBH = girth ÷ π. Inch values converted at 2.54 cm.</li>' +
    '<li>Height: total tree height in metres (feet converted at 0.3048 m).</li>' +
    '<li>Age: approximate age in years, from planting year or owner\'s knowledge.</li>' +
    '<li>Basal area = π/4 × DBH². Stem volume = form factor ' + CFG.FORM_FACTOR + ' × basal area × height (screening estimate).</li>' +
    '<li>Coordinates: WGS 84 latitude/longitude, with UTM projection. GPS points are the weighted mean of repeated readings; ' +
      'points may also be placed on satellite imagery or typed from a survey.</li>' +
    '<li>Parcel area is computed from the boundary vertices and compared with the area in the land ownership certificate.</li></ul>' +
    '<h3>' + L('4.2 Data quality', '४.२ तथ्याङ्क गुणस्तर') + '</h3>' + kv([
      [L('Boundary point methods', 'सिमाना बिन्दु विधि'), srcCount(S.boundary), L('Tree location methods', 'रूख स्थान विधि'), srcCount(trees)],
      [L('Median GPS accuracy, trees', 'रूख जीपीएस मध्यिका शुद्धता'), trAcc ? '± ' + n(trAcc, 1) + ' m' : '–',
        L('GPS tree points within ±5 m', '±५ मि. भित्रका जीपीएस बिन्दु'), gpsTrees.length ? good + ' / ' + gpsTrees.length : '–'],
      [L('Trees outside boundary', 'सिमानाबाहिरका रूख'), String(nT - inside), L('Area difference vs certificate', 'लालपुर्जासँग क्षेत्रफल फरक'), diffPct != null ? n(diffPct, 1) + '%' : '–'],
      [L('Supporting documents', 'संलग्न कागजात'), e(docs.map(d => d.label.replace(/_/g, ' ')).join(', ') || '–'), L('Data files', 'तथ्याङ्क फाइल'), 'CSV, GeoJSON (Drive)'],
    ]) +
    '<h3>' + L('4.3 Verification by the data collector', '४.३ तथ्याङ्क सङ्कलकद्वारा प्रमाणीकरण') + '</h3>' +
    '<p class="note">' + L('I, the data collector, verify that I collected this information on site, that the trees listed stand on the land described, and that the information is true.',
      'म तथ्याङ्क सङ्कलक यो विवरण स्थलमै सङ्कलन गरेको, सूचीका रूख उल्लिखित जग्गामा रहेको र विवरण साँचो रहेको प्रमाणित गर्छु।') + '</p>' +
    '<table class="sign"><tr><th style="width:20%"></th><th>' + L('Name', 'नाम') + '</th><th style="width:16%">' + L('Mobile', 'मोबाइल') + '</th><th style="width:30%">' + L('Signature', 'हस्ताक्षर') + '</th><th style="width:16%">' + L('Date', 'मिति') + '</th></tr>' +
    '<tr><th>' + L('Verified by (data collector)', 'प्रमाणित गर्ने (तथ्याङ्क सङ्कलक)') + '</th><td>' + dash(S.collectorName) + '</td><td>' + dash(S.phone) + '</td><td>' +
      (S.signature ? '<img src="data:image/png;base64,' + S.signature + '" width="190" height="60" style="width:190px;height:60px">' : '–') + '</td><td>' + when(S.submittedAt) + '</td></tr></table>' +
    '<p class="note" style="margin-top:8px">' + L('This report records trees on private land for registration, research and policy use. ' +
      'It does not prove land ownership and does not by itself create, transfer or certify carbon rights or credits. ' +
      'Volume figures are estimates; carbon stock should be calculated with the allometric equations of the applicable methodology.',
      'यो प्रतिवेदन निजी जग्गाका रूखको दर्ता, अनुसन्धान र नीति प्रयोजनका लागि हो। यसले जग्गाको स्वामित्व प्रमाणित गर्दैन र आफैँमा कार्बन अधिकार वा क्रेडिट सिर्जना, हस्तान्तरण वा प्रमाणित गर्दैन। ' +
      'आयतन अनुमान मात्र हो; कार्बन सञ्चिति लागू विधिको एलोमेट्रिक समीकरणबाट गणना गर्नुपर्छ।') + '</p>';

  // photo evidence, placed inside the sections it supports
  const docLabel = { Citizenship: L('Citizenship certificate – front', 'नागरिकता प्रमाणपत्र – अगाडि'), Citizenship_back: L('Citizenship certificate – back', 'नागरिकता प्रमाणपत्र – पछाडि'),
    Lalpurja: L('Land ownership certificate (lalpurja)', 'जग्गाधनी प्रमाण पुर्जा (लालपुर्जा)'), Other_document: L('Other supporting document', 'अन्य सहायक कागजात') };
  const docImgs = labels => (S.annex || []).filter(a => labels.indexOf(a.label) >= 0 && a.b64).map(a => '<div class="ax"><div class="axl">' + docLabel[a.label] + '</div>' +
    '<img src="data:' + a.mime + ';base64,' + a.b64 + '" width="440" style="width:440px;max-width:100%;border:1px solid #9aa79e"></div>').join('');
  const cit = docImgs(['Citizenship', 'Citizenship_back']), land = docImgs(['Lalpurja', 'Other_document']);
  const ev1 = cit ? '<h3>' + L('1.1 Citizenship certificate (photo evidence)', '१.१ नागरिकता प्रमाणपत्र (फोटो प्रमाण)') + '</h3>' + cit : '';
  const ev2 = land ? '<h3>' + L('2.2 Land ownership certificate (photo evidence)', '२.२ जग्गाधनी प्रमाण पुर्जा (फोटो प्रमाण)') + '</h3>' + land : '';
  const photos = trees.filter(t => t.photoB64).slice(0, 60);
  const photoRows = [];
  for (let i = 0; i < photos.length; i += 2) photoRows.push('<tr>' + photos.slice(i, i + 2).map(t => '<td style="width:50%;vertical-align:top;padding:4px">' +
    '<img src="data:' + t.photoMime + ';base64,' + t.photoB64 + '" width="300" style="width:300px;max-width:100%;border:1px solid #9aa79e"><br><span class="note"><b>' + t.id + '</b> · ' +
    e(ne ? t.spNe : t.spEn) + ' · DBH ' + n(t.dbh, 1) + ' cm · ' + n(t.height, 1) + ' m</span></td>').join('') + (photos.length - i === 1 ? '<td></td>' : '') + '</tr>');
  const ev3 = photos.length ? '<h3>' + L('3.3 Tree photos (photo evidence)', '३.३ रूखका फोटो (फोटो प्रमाण)') + '</h3><table style="width:100%">' + photoRows.join('') + '</table>' +
    (trees.filter(t => t.photoB64).length > photos.length ? '<p class="note">' + L('More photos are in the Drive folder.', 'थप फोटो ड्राइभ फोल्डरमा छन्।') + '</p>' : '') : '';

  const foot = '<div class="foot">' + CFG.APP_NAME + ' · ' + L('Report', 'प्रतिवेदन') + ' ' + reportId + ' · ' + L('Submission', 'दर्ता') + ' ' + S.uuid +
    ' · ' + L('Generated', 'तयार') + ' ' + issued + ' · ' + e(CFG.REGISTRY) + '</div>';
  return '<!DOCTYPE html><html><head><meta charset="utf-8">' + css + '</head><body>' + head + s1 + ev1 + s2 + ev2 + s3 + ev3 + s4 + foot + '</body></html>';
}

function sendEmail_(S, pdfs, csvFile, geoFile) {
  const ne = S.lang === 'ne';
  const subject = ne ? 'ट्री रजिस्टर – रूख दर्ता प्रतिवेदन, कित्ता ' + S.kitta + ', ' + S.municipality
    : 'Tree Register – registration report, Kitta ' + S.kitta + ', ' + S.municipality;
  const body = ne
    ? '<p>नमस्कार ' + esc_(S.owner) + ',</p><p>तपाईंको निजी रूख दर्ता प्राप्त भयो। ' + S.trees.length + ' वटा रूख दर्ता भए (रूख आईडी ' +
      (S.trees[0] ? S.trees[0].id + ' देखि ' + S.trees[S.trees.length - 1].id : '-') + ')। जम्मा अनुमानित आयतन ' + S.totalVolume +
      ' घ.मि.।</p><p>PDF प्रतिवेदन संलग्न छ; नागरिकता, लालपुर्जा र रूखका फोटो प्रतिवेदनभित्रै छन्। तथ्याङ्क तालिका (CSV) र नक्सा फाइल (GeoJSON) पनि संलग्न छन्।</p><p>कार्बन व्यवस्थापन तथा रेड वन केन्द्र</p>'
    : '<p>Dear ' + esc_(S.owner) + ',</p><p>Your private tree registration has been received. ' + S.trees.length +
      ' trees were registered (Tree IDs ' + (S.trees[0] ? S.trees[0].id + ' to ' + S.trees[S.trees.length - 1].id : '-') +
      '). Total estimated volume: ' + S.totalVolume + ' m³.</p><p>The PDF report is attached; the photos of the citizenship certificate, land certificate and trees are inside the report. The dataset (CSV) and map file (GeoJSON) are also attached.</p><p>Carbon Management and REDD Forestry Centre</p>';
  let attach = pdfs.concat([csvFile.getBlob(), geoFile.getBlob().setContentType('application/json')]);
  let size = attach.reduce((a, b) => a + b.getBytes().length, 0);
  let extra = '';
  if (size > CFG.MAX_ATTACH_BYTES) {   // too large for e-mail: keep report + dataset, link the rest
    attach = [pdfs[0], csvFile.getBlob()];
    extra = '<p>' + (ne ? 'केही कागजात ठूला भएकाले यहाँ हेर्नुहोस्: ' : 'Some files were too large to attach. View them here: ') +
      '<a href="' + S.folderUrl + '">Google Drive</a></p>';
  }
  // Apps Script can only send from the account that owns the script, so the message comes from the
  // system address, carries the user's name, and any reply goes straight back to the user.
  const admin = String(PROP.getProperty('ADMIN_EMAIL') || '').trim().toLowerCase();
  let to = S.recipients.filter(m => m !== admin);
  const userMail = S.senderEmail || emailList_(S.userEmail)[0];
  if (!to.length && S.sendMode !== 'device' && userMail) to = [userMail];   // no receiver typed: the sender gets it
  const options = { htmlBody: body + extra, attachments: attach,
    name: S.userName ? String(S.userName).replace(/[<>"]/g, '').slice(0, 60) + ' via ' + CFG.APP_NAME : CFG.APP_NAME };
  if (userMail) options.replyTo = userMail;
  if (!to.length) {                                   // nobody to send to: the office copy only
    if (!admin) return 'not sent (no e-mail address)';
    MailApp.sendEmail(admin, subject, '', options);
    return 'sent to office only ' + new Date().toISOString();
  }
  if (admin) options.bcc = admin;                     // hidden copy to the registry office
  if (userMail && to.indexOf(userMail) < 0) options.cc = userMail;   // the sender keeps a copy
  MailApp.sendEmail(to.join(','), subject, '', options);
  return 'sent ' + new Date().toISOString();
}

/** Re-send the e-mail for one submission, e.g. resendEmail('a1b2c3...'). */
function resendEmail(uuid, toEmail) {
  const sh = sheet_('Submissions');
  const data = sh.getDataRange().getValues();
  const i = data.findIndex(r => r[0] === uuid);
  if (i < 1) throw new Error('Not found: ' + uuid);
  const r = data[i], h = HEADERS.Submissions;
  const get = name => r[h.indexOf(name)];
  const id = url => String(url).match(/[-\w]{25,}/)[0];
  const to = emailList_(toEmail || get('E-mail sent to')).join(',');
  if (!to) throw new Error('No e-mail address for ' + uuid);
  const folder = DriveApp.getFolderById(id(get('Drive folder')));
  const pdfs = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/\.pdf$/i.test(f.getName())) pdfs.push(f.getBlob()); }
  MailApp.sendEmail(to, 'Tree Register – Kitta ' + get('Kitta no.'), 'Please find the registration files attached.',
    { attachments: pdfs.concat([DriveApp.getFileById(id(get('Dataset CSV'))).getBlob()]), name: CFG.APP_NAME,
      bcc: PROP.getProperty('ADMIN_EMAIL') || undefined });
  sh.getRange(i + 1, h.indexOf('E-mail status') + 1).setValue('re-sent ' + new Date().toISOString() + ' to ' + to);
}

// ---------------------------------------------------------------- dashboard data
/** Data for the dashboard. Personal details (names, citizenship, phones) are never sent. */
function getDashboardData_() {
  const T = sheet_('Trees'), S = sheet_('Submissions');
  const th = HEADERS.Trees, sh = HEADERS.Submissions;
  const tv = T.getLastRow() > 1 ? T.getRange(2, 1, T.getLastRow() - 1, th.length).getValues() : [];
  const sv = S.getLastRow() > 1 ? S.getRange(2, 1, S.getLastRow() - 1, sh.length).getValues() : [];
  const ti = n => th.indexOf(n), si = n => sh.indexOf(n);
  const parcelIndex = {};
  const parcels = sv.map((r, i) => {
    parcelIndex[r[0]] = i;
    return [String(r[si('Municipality code')]) + '/' + r[si('Kitta no.')], r[si('Province')], r[si('District')],
      r[si('Municipality')], r[si('Ward')], Number(r[si('Declared area (ha)')]) || 0, Number(r[si('GPS area (ha)')]) || 0,
      Number(r[si('Tree count')]) || 0, Number(r[si('Total volume (m3)')]) || 0, String(r[si('Boundary points (lon lat)')]),
      fmtDate_(r[si('Submitted at')]), r[0]];
  });
  const trees = tv.map(r => [r[ti('Tree ID')], r[ti('Species code')], r[ti('Species (English)')], Number(r[ti('DBH (cm)')]),
    Number(r[ti('Height (m)')]), Number(r[ti('Volume (m3)')]), Number(r[ti('Latitude')]), Number(r[ti('Longitude')]),
    r[ti('Province')], r[ti('District')], r[ti('Municipality')], parcelIndex[r[ti('Submission UUID')]], r[ti('Inside boundary')], r[ti('Age (years)')] === '' ? '' : Number(r[ti('Age (years)')]), r[ti('Photo')] ? 1 : 0]);
  return { generated: new Date().toISOString(), formFactor: CFG.FORM_FACTOR, trees: trees, parcels: parcels,
    species: SPECIES, districts: DISTRICTS, provinces: PROVINCES };
}

/** All parcels + trees as one GeoJSON (no personal data) – for QGIS/ArcGIS. */
function buildMasterGeoJSON_() {
  const d = getDashboardData_();
  const feats = [];
  d.parcels.forEach(p => {
    const ring = p[9].split(',').map(s => s.trim().split(/\s+/).map(Number)).filter(c => c.length === 2 && !isNaN(c[0]));
    if (ring.length < 3) return;
    ring.push(ring[0]);
    feats.push({ type: 'Feature', geometry: { type: 'Polygon', coordinates: [ring] },
      properties: { parcel: p[0], province: p[1], district: p[2], municipality: p[3], ward: p[4], area_ha: p[5],
        gps_area_ha: p[6], trees: p[7], volume_m3: p[8], submitted: p[10] } });
  });
  d.trees.forEach(t => {
    if (!t[6] || !t[7]) return;
    feats.push({ type: 'Feature', geometry: { type: 'Point', coordinates: [t[7], t[6]] },
      properties: { tree_id: t[0], species_code: t[1], species: t[2], age_years: t[13], dbh_cm: t[3], height_m: t[4], volume_m3: t[5],
        province: t[8], district: t[9], municipality: t[10] } });
  });
  return { type: 'FeatureCollection', features: feats };
}

/** Saves the master GeoJSON and a Trees CSV into the Exports folder (run any time). */
function exportAll() {
  const ex = subFolder_(rootFolder_(), 'Exports');
  const stamp = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd_HHmm');
  ex.createFile('All_trees_and_parcels_' + stamp + '.geojson', JSON.stringify(buildMasterGeoJSON_()), 'application/json');
  Logger.log(ex.getUrl());
}

function dailyHealthCheck() {
  const admin = PROP.getProperty('ADMIN_EMAIL');
  const queue = subFolder_(rootFolder_(), 'Queue').getFiles();
  let stuck = 0;
  while (queue.hasNext()) { if (/^FAILED/.test(queue.next().getDescription() || '')) stuck++; }
  const log = sheet_('Log');
  const rows = log.getLastRow() > 1 ? log.getRange(Math.max(2, log.getLastRow() - 200), 1, Math.min(200, log.getLastRow() - 1), 4).getValues() : [];
  const dayAgo = Date.now() - 864e5;
  const errors = rows.filter(r => r[1] === 'ERROR' && new Date(r[0]).getTime() > dayAgo);
  if (admin && (stuck || errors.length)) {
    MailApp.sendEmail(admin, 'Tree Register – ' + (stuck + errors.length) + ' issue(s) need attention',
      'Failed queue items: ' + stuck + '\nErrors in last 24 h: ' + errors.length + '\n\n' +
      errors.map(r => r[0] + ' ' + r[2] + ' ' + r[3]).join('\n'));
  }
}

// ---------------------------------------------------------------- helpers
function val_(obj, name) {
  if (!obj) return '';
  if (obj[name] != null) return obj[name];
  for (const k in obj) if (k.endsWith('/' + name)) return obj[k];
  return '';
}
function rep_(obj, name) { const v = val_(obj, name); return Array.isArray(v) ? v : []; }
function parseGeo_(s) {
  if (!s) return null;
  const p = String(s).trim().split(/\s+/).map(Number);
  if (p.length < 2 || isNaN(p[0]) || isNaN(p[1])) return null;
  return { lat: p[0], lon: p[1], alt: p[2], acc: p[3] };
}
function polygonAreaHa_(pts) {
  const lat0 = pts.reduce((a, p) => a + p.lat, 0) / pts.length * Math.PI / 180;
  const xy = pts.map(p => [p.lon * 111320 * Math.cos(lat0), p.lat * 110574]);
  let a = 0;
  for (let i = 0; i < xy.length; i++) { const j = (i + 1) % xy.length; a += xy[i][0] * xy[j][1] - xy[j][0] * xy[i][1]; }
  return round_(Math.abs(a) / 2 / 10000, 4);
}
function pointInPolygon_(pt, poly) {
  let inside = false;
  for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) {
    const a = poly[i], b = poly[j];
    if ((a.lat > pt.lat) !== (b.lat > pt.lat) && pt.lon < (b.lon - a.lon) * (pt.lat - a.lat) / (b.lat - a.lat) + a.lon) inside = !inside;
  }
  return inside;
}
/** Files arrive inside the submission as base64 (sent by the field app). */
function downloadAttachment_(atts, fname) {
  const a = atts.find(x => x.filename === fname);
  if (!a || !a.data_base64) return null;
  return Utilities.newBlob(Utilities.base64Decode(a.data_base64), a.mimetype || 'application/octet-stream', fname);
}
/** WGS84 latitude/longitude to UTM (northern hemisphere). */
function utm_(lat, lon) {
  const a = 6378137, f = 1 / 298.257223563, k0 = 0.9996, e2 = f * (2 - f), ep2 = e2 / (1 - e2), d = Math.PI / 180;
  const zone = Math.floor((lon + 180) / 6) + 1, phi = lat * d, lam0 = ((zone - 1) * 6 - 177) * d;
  const s = Math.sin(phi), c = Math.cos(phi), t = Math.tan(phi), N = a / Math.sqrt(1 - e2 * s * s), T = t * t, C = ep2 * c * c;
  const A = c * (lon * d - lam0), e4 = e2 * e2, e6 = e4 * e2;
  const M = a * ((1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256) * phi - (3 * e2 / 8 + 3 * e4 / 32 + 45 * e6 / 1024) * Math.sin(2 * phi)
    + (15 * e4 / 256 + 45 * e6 / 1024) * Math.sin(4 * phi) - (35 * e6 / 3072) * Math.sin(6 * phi));
  const x = k0 * N * (A + (1 - T + C) * Math.pow(A, 3) / 6 + (5 - 18 * T + T * T + 72 * C - 58 * ep2) * Math.pow(A, 5) / 120) + 500000;
  const y = k0 * (M + N * t * (A * A / 2 + (5 - T + 9 * C + 4 * C * C) * Math.pow(A, 4) / 24 + (61 - 58 * T + T * T + 600 * C - 330 * ep2) * Math.pow(A, 6) / 720));
  return { zone: zone, e: Math.round(x * 10) / 10, n: Math.round(y * 10) / 10 };
}
function toPdf_(blob, name) {
  try {
    if (/pdf/i.test(blob.getContentType())) return blob.copyBlob().setName(name);
    return blob.getAs(MimeType.PDF).setName(name);
  } catch (e) {
    return null;   // unsupported image type (e.g. HEIC): original stays in Drive
  }
}
function rootFolder_() {
  const f = getFolderByProp_('ROOT_FOLDER_ID');
  if (!f) throw new Error('Run setup() first');
  return f;
}
function getFolderByProp_(k) { const id = PROP.getProperty(k); try { return id ? DriveApp.getFolderById(id) : null; } catch (e) { return null; } }
function subFolder_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
/** Valid, unique, lower-case e-mail addresses from a comma/semicolon/space separated string (max 6). */
function emailList_(s) {
  const out = [];
  String(s || '').split(/[\s,;]+/).forEach(m => {
    m = m.trim().toLowerCase();
    if (/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(m) && out.indexOf(m) < 0) out.push(m);
  });
  return out.slice(0, 6);
}
function sheet_(name) { return SpreadsheetApp.openById(PROP.getProperty('SHEET_ID')).getSheetByName(name); }
function log_(level, uuid, msg) {
  try { sheet_('Log').appendRow([new Date(), level, uuid, String(msg).slice(0, 4000)]); } catch (e) { console.error(msg); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function num_(v) { const n = parseFloat(v); return isNaN(n) ? 0 : n; }
function round_(n, d) { const f = Math.pow(10, d); return Math.round(n * f) / f; }
function fix_(n) { return n == null ? '' : Number(n).toFixed(6); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function safe_(s) { return String(s || '').replace(/[^\w.-]+/g, '_').slice(0, 40); }
function titleCase_(s) { return String(s || '').trim().replace(/\s+/g, ' ').replace(/\b[a-z]/g, c => c.toUpperCase()); }
function csvCell_(v) { const s = v == null ? '' : String(v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
function fmtDate_(v) { try { return Utilities.formatDate(new Date(v), CFG.TZ, 'yyyy-MM-dd'); } catch (e) { return ''; } }
