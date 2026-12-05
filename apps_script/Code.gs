/**
 * Private Tree Registration – backend (Google Apps Script)
 * Runs inside the Google account cm.redd2026@gmail.com.
 *
 * Flow:
 *   KoboToolbox REST Service  --POST JSON-->  doPost()  -> saved to Queue folder (fast reply)
 *   time trigger (5 min)      --> processQueue() -> Tree IDs, Drive folders, Sheet rows,
 *                                                 CSV + GeoJSON dataset, PDF report, e-mail
 *   time trigger (hourly)     --> syncFromKobo()  -> catches anything the webhook missed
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
};

const HEADERS = {
  Submissions: ['Submission UUID', 'Kobo ID', 'Submitted at', 'Processed at', 'Login phone', 'Filled by', 'Role',
    'User e-mail', 'Owner name', 'Owner phone', 'Citizenship no.', 'Province', 'District', 'Municipality',
    'Municipality code', 'Ward', 'Tole', 'Kitta no.', 'Map sheet no.', 'Declared area', 'Area unit',
    'Declared area (ha)', 'GPS area (ha)', 'Boundary point count', 'Boundary points (lon lat)', 'Tree count',
    'Total volume (m3)', 'Consent', 'Consent time', 'E-mail sent to', 'E-mail status', 'Drive folder', 'Report PDF',
    'Dataset CSV', 'GeoJSON', 'Report language'],
  Trees: ['Tree ID', 'Submission UUID', 'Province', 'District', 'Municipality', 'Ward', 'Kitta no.', 'Species code',
    'Species (English)', 'Species (Nepali)', 'Scientific name', 'Size type', 'Size value', 'Size unit', 'DBH (cm)',
    'Height value', 'Height unit', 'Height (m)', 'Volume (m3)', 'Latitude', 'Longitude', 'GPS accuracy (m)',
    'Inside boundary', 'Photo', 'Boundary points (lon lat)'],
  Municipalities: ['District', 'Municipality key', 'Municipality', 'ID code', 'Last tree number'],
  Log: ['Time', 'Level', 'Submission UUID', 'Message'],
};

// ---------------------------------------------------------------- setup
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

  if (!PROP.getProperty('WEBHOOK_KEY')) PROP.setProperty('WEBHOOK_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (!PROP.getProperty('WEBFORM_KEY')) PROP.setProperty('WEBFORM_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  if (!PROP.getProperty('DASHBOARD_KEY')) PROP.setProperty('DASHBOARD_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  if (!PROP.getProperty('FORM_FACTOR')) PROP.setProperty('FORM_FACTOR', '0.5');
  ['KOBO_SERVER', 'KOBO_TOKEN', 'KOBO_ASSET_UID', 'ADMIN_EMAIL'].forEach(k => {
    if (!PROP.getProperty(k)) PROP.setProperty(k, '');
  });

  Logger.log('Root folder: ' + root.getUrl());
  Logger.log('Master sheet: ' + ss.getUrl());
  Logger.log('WEBHOOK_KEY: ' + PROP.getProperty('WEBHOOK_KEY'));
  Logger.log('DASHBOARD_KEY: ' + PROP.getProperty('DASHBOARD_KEY'));
  Logger.log('WEBFORM_KEY (for the GitHub Pages web form): ' + PROP.getProperty('WEBFORM_KEY'));
  Logger.log('Now fill KOBO_SERVER, KOBO_TOKEN, KOBO_ASSET_UID and ADMIN_EMAIL in Project Settings > Script properties.');
}

/** Run once after setup(). Processes the queue every 5 minutes and syncs with Kobo every hour. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('syncFromKobo').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('dailyHealthCheck').timeBased().atHour(8).everyDays(1).inTimezone(CFG.TZ).create();
  Logger.log('Triggers installed.');
}

// ---------------------------------------------------------------- web entry points
/** KoboToolbox REST Service posts each submission here: <web app URL>?key=WEBHOOK_KEY */
function doPost(e) {
  const k = e && e.parameter && e.parameter.key;
  if (!k || (k !== PROP.getProperty('WEBHOOK_KEY') && k !== PROP.getProperty('WEBFORM_KEY'))) {
    return json_({ ok: false, error: 'unauthorised' });
  }
  try {
    const body = JSON.parse(e.postData.contents);
    const uuid = String(body._uuid || body['meta/instanceID'] || Utilities.getUuid()).replace('uuid:', '');
    const queue = subFolder_(rootFolder_(), 'Queue');
    queue.createFile(uuid + '.json', e.postData.contents, MimeType.PLAIN_TEXT);
    return json_({ ok: true, queued: uuid });
  } catch (err) {
    log_('ERROR', '', 'doPost: ' + err);
    return json_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const okKey = p.key && p.key === PROP.getProperty('DASHBOARD_KEY');
  if (!okKey) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">Access key missing or wrong. / पहुँच कुञ्जी मिलेन।</p>')
      .setTitle('Tree Registry');
  }
  if (p.view === 'data') return json_(getDashboardData(p.key));
  if (p.view === 'geojson') return json_(buildMasterGeoJSON_());
  const t = HtmlService.createTemplateFromFile('Dashboard');
  t.accessKey = p.key;
  return t.evaluate().setTitle('Private Tree Registry – Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------- queue processing
function processQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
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

/** Pulls submissions from the Kobo API and queues any not yet processed (safety net). */
function syncFromKobo() {
  const server = (PROP.getProperty('KOBO_SERVER') || '').replace(/\/$/, '');
  const token = PROP.getProperty('KOBO_TOKEN'), asset = PROP.getProperty('KOBO_ASSET_UID');
  if (!server || !token || !asset) return;
  const known = new Set(sheet_('Submissions').getRange('A2:A').getValues().flat().filter(String));
  const root = rootFolder_(), queue = subFolder_(root, 'Queue');
  const queued = new Set();
  const it = queue.getFiles();
  while (it.hasNext()) queued.add(it.next().getName().replace('.json', ''));

  let url = server + '/api/v2/assets/' + asset + '/data/?format=json&limit=500';
  let added = 0;
  while (url) {
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Token ' + token }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) { log_('ERROR', '', 'syncFromKobo HTTP ' + res.getResponseCode()); return; }
    const data = JSON.parse(res.getContentText());
    (data.results || []).forEach(sub => {
      const uuid = String(sub._uuid || '').replace('uuid:', '');
      if (uuid && !known.has(uuid) && !queued.has(uuid)) {
        queue.createFile(uuid + '.json', JSON.stringify(sub), MimeType.PLAIN_TEXT);
        added++;
      }
    });
    url = data.next;
  }
  if (added) log_('INFO', '', 'syncFromKobo queued ' + added + ' missed submission(s)');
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
    koboId: sub._id || '',
    submittedAt: sub._submission_time || val_(sub, 'end') || '',
    phone: val_(sub, 'user_phone'), userName: val_(sub, 'user_name'), role: val_(sub, 'user_role'),
    userEmail: val_(sub, 'user_email'), lang: val_(sub, 'pref_lang') || 'en',
    owner: val_(sub, 'owner_name'), ownerPhone: val_(sub, 'owner_phone'), citizenship: val_(sub, 'citizenship_no'),
    province: val_(sub, 'province'), district: val_(sub, 'district'),
    municipality: titleCase_(val_(sub, 'municipality')), ward: val_(sub, 'ward'), tole: val_(sub, 'tole'),
    kitta: val_(sub, 'kitta_no'), mapSheet: val_(sub, 'map_sheet_no'),
    areaValue: num_(val_(sub, 'area_value')), areaUnit: val_(sub, 'area_unit'), areaHa: num_(val_(sub, 'area_ha')),
    consent: val_(sub, 'consent'), consentTime: val_(sub, 'consent_time') || sub._submission_time || '',
    email: val_(sub, 'final_email') || val_(sub, 'user_email'),
  };

  // boundary
  S.boundary = rep_(sub, 'boundary').map(r => parseGeo_(val_(r, 'bp_point'))).filter(Boolean);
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
    return {
      id: code + '-' + String(firstSeq + i).padStart(4, '0'),
      spCode: spCode,
      spEn: spCode === 'other' ? other : sp[0], spNe: spCode === 'other' ? other : sp[1], sci: spCode === 'other' ? '' : sp[2],
      sizeType: val_(r, 'size_type'), sizeValue: num_(val_(r, 'size_value')), sizeUnit: val_(r, 'size_unit'),
      dbh: dbh, heightValue: num_(val_(r, 'height_value')), heightUnit: val_(r, 'height_unit'), height: h,
      volume: round_(CFG.FORM_FACTOR * Math.PI / 4 * Math.pow(dbh / 100, 2) * h, 4),
      lat: pt.lat, lon: pt.lon, acc: pt.acc,
      inside: pt.lat != null ? (pointInPolygon_(pt, S.boundary) ? 'Yes' : 'No') : '',
      photo: val_(r, 'tree_photo'),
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
  [['doc_citizenship', 'Citizenship'], ['doc_citizenship_back', 'Citizenship_back'], ['doc_lalpurja', 'Lalpurja'],
   ['doc_other', 'Other_document']].forEach(([field, label]) => {
    const fname = val_(sub, field);
    if (!fname) return;
    const blob = downloadAttachment_(attachments, fname);
    if (!blob) { log_('WARN', uuid, 'Attachment not found: ' + fname); return; }
    blob.setName(label + '_' + fname);
    folder.createFile(blob);
    docs.push({ label: label, pdf: toPdf_(blob, label + '.pdf') });
  });
  // tree photos are stored in Drive (not e-mailed)
  const photoFolder = S.trees.some(t => t.photo) ? subFolder_(folder, 'Tree_photos') : null;
  S.trees.forEach(t => {
    if (!t.photo) return;
    const b = downloadAttachment_(attachments, t.photo);
    if (b) { b.setName(t.id + '_' + t.photo); t.photoUrl = photoFolder.createFile(b).getUrl(); }
  });

  // dataset files
  const csv = folder.createFile(Utilities.newBlob('﻿' + buildCsv_(S), 'text/csv', 'Dataset_' + code + '_kitta-' + safe_(S.kitta) + '.csv'));
  const geo = folder.createFile(Utilities.newBlob(JSON.stringify(buildGeoJSON_(S), null, 1), 'application/geo+json',
    'Map_' + code + '_kitta-' + safe_(S.kitta) + '.geojson'));
  const reportBlob = Utilities.newBlob(buildReportHtml_(S, docs), 'text/html', 'report.html')
    .getAs(MimeType.PDF).setName('Registration_Report_' + code + '_kitta-' + safe_(S.kitta) + '.pdf');
  const report = folder.createFile(reportBlob);
  docs.forEach(d => { if (d.pdf) folder.createFile(d.pdf.copyBlob().setName('PDF_' + d.pdf.getName())); });

  // e-mail
  let emailStatus = 'not sent';
  if (S.consent === 'agree' && S.email) {
    try {
      emailStatus = sendEmail_(S, [reportBlob].concat(docs.map(d => d.pdf).filter(Boolean)), csv, geo);
    } catch (err) {
      emailStatus = 'FAILED: ' + err;
      log_('ERROR', uuid, 'E-mail: ' + err);
    }
  }

  // write rows (only after everything above succeeded)
  subSheet.appendRow([uuid, S.koboId, S.submittedAt, new Date(), S.phone, S.userName, S.role, S.userEmail, S.owner,
    S.ownerPhone, "'" + S.citizenship, S.province, S.district, S.municipality, code, S.ward, S.tole, "'" + S.kitta,
    S.mapSheet, S.areaValue, S.areaUnit, S.areaHa, S.gpsAreaHa, S.boundary.length, S.boundaryText, S.trees.length,
    S.totalVolume, S.consent, S.consentTime, S.email, emailStatus, S.folderUrl, report.getUrl(), csv.getUrl(),
    geo.getUrl(), S.lang]);
  if (S.trees.length) {
    const rows = S.trees.map(t => [t.id, uuid, S.province, S.district, S.municipality, S.ward, "'" + S.kitta, t.spCode,
      t.spEn, t.spNe, t.sci, t.sizeType, t.sizeValue, t.sizeUnit, t.dbh, t.heightValue, t.heightUnit, t.height,
      t.volume, t.lat, t.lon, t.acc, t.inside, t.photoUrl || '', S.boundaryText]);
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
  const head = ['Tree ID', 'Species (English)', 'Species (Nepali)', 'Scientific name', 'Size type', 'Size value',
    'Size unit', 'DBH (cm)', 'Height value', 'Height unit', 'Height (m)', 'Volume (m3)', 'Latitude', 'Longitude',
    'GPS accuracy (m)', 'Inside boundary', 'District', 'Municipality', 'Ward', 'Kitta no.', 'Boundary points (lon lat)'];
  const lines = [head].concat(S.trees.map(t => [t.id, t.spEn, t.spNe, t.sci, t.sizeType, t.sizeValue, t.sizeUnit,
    t.dbh, t.heightValue, t.heightUnit, t.height, t.volume, t.lat, t.lon, t.acc, t.inside, S.district, S.municipality,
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
      properties: { feature: 'tree', tree_id: t.id, species: t.spEn, species_ne: t.spNe, scientific: t.sci,
        dbh_cm: t.dbh, height_m: t.height, volume_m3: t.volume, inside_boundary: t.inside } });
  });
  return { type: 'FeatureCollection', features: feats };
}

function buildReportHtml_(S, docs) {
  const L = (en, ne) => S.lang === 'ne' ? ne + ' / ' + en : en + ' / ' + ne;
  const row = (k, v) => '<tr><th>' + k + '</th><td>' + esc_(v) + '</td></tr>';
  const sp = {};
  S.trees.forEach(t => { const k = t.spEn || '-'; sp[k] = sp[k] || { n: 0, v: 0 }; sp[k].n++; sp[k].v += t.volume; });
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:"Noto Sans","Noto Sans Devanagari",Arial,sans-serif;font-size:10pt;color:#222}' +
    'h1{font-size:15pt;color:#2E6B3F;margin:0}h2{font-size:12pt;color:#2E6B3F;border-bottom:1px solid #2E6B3F;margin-top:16px}' +
    'table{border-collapse:collapse;width:100%}th,td{border:1px solid #bbb;padding:3px 5px;text-align:left;vertical-align:top}' +
    'th{background:#EEF4EF;width:34%}.t th{width:auto}.small{font-size:8pt;color:#555}</style></head><body>' +
    '<h1>' + L('Private Tree Registration Report', 'निजी रूख दर्ता प्रतिवेदन') + '</h1>' +
    '<p class="small">' + L('Submission', 'दर्ता') + ': ' + S.uuid + ' &nbsp;|&nbsp; ' + esc_(S.submittedAt) + '</p>' +
    '<h2>' + L('Owner and land', 'वनधनी र जग्गा') + '</h2><table>' +
    row(L('Owner name', 'वनधनीको नाम'), S.owner) + row(L('Citizenship no.', 'नागरिकता नं.'), S.citizenship) +
    row(L('Address', 'ठेगाना'), [S.tole, S.municipality + '-' + S.ward, S.district, S.province].filter(Boolean).join(', ')) +
    row(L('Kitta no.', 'कित्ता नं.'), S.kitta) + row(L('Map sheet no.', 'नक्सा सिट नं.'), S.mapSheet) +
    row(L('Declared area', 'उल्लेखित क्षेत्रफल'), S.areaValue + ' ' + S.areaUnit + ' (' + S.areaHa + ' ha)') +
    row(L('Area from GPS boundary', 'जीपीएस सिमानाअनुसार क्षेत्रफल'), S.gpsAreaHa + ' ha') +
    row(L('Filled by', 'फारम भर्ने'), S.userName + ' (' + S.phone + ', ' + S.role + ')') + '</table>' +
    '<h2>' + L('Boundary points (longitude latitude)', 'सिमाना बिन्दु (देशान्तर अक्षांश)') + '</h2><p class="small">' + esc_(S.boundaryText) + '</p>' +
    '<h2>' + L('Summary by species', 'प्रजातिगत सारांश') + '</h2><table class="t"><tr><th>' + L('Species', 'प्रजाति') +
    '</th><th>' + L('Trees', 'रूख') + '</th><th>' + L('Volume (m³)', 'आयतन (घ.मि.)') + '</th></tr>' +
    Object.keys(sp).map(k => '<tr><td>' + esc_(k) + '</td><td>' + sp[k].n + '</td><td>' + round_(sp[k].v, 3) + '</td></tr>').join('') +
    '<tr><th>' + L('Total', 'जम्मा') + '</th><th>' + S.trees.length + '</th><th>' + S.totalVolume + '</th></tr></table>' +
    '<h2>' + L('Tree list', 'रूखको सूची') + '</h2><table class="t"><tr><th>ID</th><th>' + L('Species', 'प्रजाति') +
    '</th><th>DBH (cm)</th><th>' + L('Height (m)', 'उचाइ (मि.)') + '</th><th>m³</th><th>Lat</th><th>Lon</th><th>' +
    L('Inside', 'भित्र') + '</th></tr>' +
    S.trees.map(t => '<tr><td>' + t.id + '</td><td>' + esc_(S.lang === 'ne' ? t.spNe : t.spEn) + '</td><td>' + t.dbh +
      '</td><td>' + t.height + '</td><td>' + t.volume + '</td><td>' + fix_(t.lat) + '</td><td>' + fix_(t.lon) +
      '</td><td>' + t.inside + '</td></tr>').join('') + '</table>' +
    '<h2>' + L('Consent', 'सहमति') + '</h2><p>' + L('Consent given electronically', 'विद्युतीय सहमति दिइएको') + ': ' +
    (S.consent === 'agree' ? 'YES / हो' : 'NO / होइन') + ' – ' + esc_(S.consentTime) + ' – ' + esc_(S.phone) + '</p>' +
    '<p class="small">' + L('Attached documents', 'संलग्न कागजात') + ': ' + (docs.map(d => d.label).join(', ') || '-') + '</p>' +
    '<p class="small">' + L('Volume = form factor ' + CFG.FORM_FACTOR + ' × basal area × height. Figures are estimates. ' +
      'This record does not prove land ownership or create carbon rights.',
      'आयतन = आकार गुणाङ्क ' + CFG.FORM_FACTOR + ' × आधार क्षेत्रफल × उचाइ। अङ्कहरू अनुमान मात्र हुन्। यो अभिलेखले जग्गाको स्वामित्व प्रमाणित गर्दैन र कार्बन अधिकार सिर्जना गर्दैन।') +
    '</p></body></html>';
}

function sendEmail_(S, pdfs, csvFile, geoFile) {
  const ne = S.lang === 'ne';
  const subject = ne ? 'निजी रूख दर्ता – कित्ता ' + S.kitta + ', ' + S.municipality
    : 'Private Tree Registration – Kitta ' + S.kitta + ', ' + S.municipality;
  const body = ne
    ? '<p>नमस्कार ' + esc_(S.owner) + ',</p><p>तपाईंको निजी रूख दर्ता प्राप्त भयो। ' + S.trees.length + ' वटा रूख दर्ता भए (रूख आईडी ' +
      (S.trees[0] ? S.trees[0].id + ' देखि ' + S.trees[S.trees.length - 1].id : '-') + ')। जम्मा अनुमानित आयतन ' + S.totalVolume +
      ' घ.मि.।</p><p>प्रतिवेदन र कागजात PDF मा संलग्न छन्। तथ्याङ्क तालिका (CSV) र नक्सा फाइल (GeoJSON) पनि संलग्न छन्।</p><p>कार्बन व्यवस्थापन तथा रेड वन केन्द्र</p>'
    : '<p>Dear ' + esc_(S.owner) + ',</p><p>Your private tree registration has been received. ' + S.trees.length +
      ' trees were registered (Tree IDs ' + (S.trees[0] ? S.trees[0].id + ' to ' + S.trees[S.trees.length - 1].id : '-') +
      '). Total estimated volume: ' + S.totalVolume + ' m³.</p><p>The report and documents are attached as PDF, with the dataset (CSV) and map file (GeoJSON).</p><p>Carbon Management and REDD Forestry Centre</p>';
  let attach = pdfs.concat([csvFile.getBlob(), geoFile.getBlob().setContentType('application/json')]);
  let size = attach.reduce((a, b) => a + b.getBytes().length, 0);
  let extra = '';
  if (size > CFG.MAX_ATTACH_BYTES) {   // too large for e-mail: keep report + dataset, link the rest
    attach = [pdfs[0], csvFile.getBlob()];
    extra = '<p>' + (ne ? 'केही कागजात ठूला भएकाले यहाँ हेर्नुहोस्: ' : 'Some files were too large to attach. View them here: ') +
      '<a href="' + S.folderUrl + '">Google Drive</a></p>';
  }
  const options = { htmlBody: body + extra, attachments: attach, name: 'Private Tree Registry' };
  const admin = PROP.getProperty('ADMIN_EMAIL');
  if (admin && admin !== S.email) options.bcc = admin;
  MailApp.sendEmail(S.email, subject, '', options);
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
  const to = toEmail || get('E-mail sent to');
  const folder = DriveApp.getFolderById(id(get('Drive folder')));
  const pdfs = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/\.pdf$/i.test(f.getName())) pdfs.push(f.getBlob()); }
  MailApp.sendEmail(to, 'Private Tree Registration – Kitta ' + get('Kitta no.'), 'Please find the registration files attached.',
    { attachments: pdfs.concat([DriveApp.getFileById(id(get('Dataset CSV'))).getBlob()]), name: 'Private Tree Registry' });
  sh.getRange(i + 1, h.indexOf('E-mail status') + 1).setValue('re-sent ' + new Date().toISOString() + ' to ' + to);
}

// ---------------------------------------------------------------- dashboard data
/** Data for the dashboard. Personal details (names, citizenship, phones) are never sent. */
function getDashboardData(key) {
  if (key !== PROP.getProperty('DASHBOARD_KEY')) throw new Error('Unauthorised');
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
      fmtDate_(r[si('Submitted at')])];
  });
  const trees = tv.map(r => [r[ti('Tree ID')], r[ti('Species code')], r[ti('Species (English)')], Number(r[ti('DBH (cm)')]),
    Number(r[ti('Height (m)')]), Number(r[ti('Volume (m3)')]), Number(r[ti('Latitude')]), Number(r[ti('Longitude')]),
    r[ti('Province')], r[ti('District')], r[ti('Municipality')], parcelIndex[r[ti('Submission UUID')]]]);
  return { generated: new Date().toISOString(), formFactor: CFG.FORM_FACTOR, trees: trees, parcels: parcels,
    species: SPECIES, districts: DISTRICTS, provinces: PROVINCES };
}

/** All parcels + trees as one GeoJSON (no personal data) – for QGIS/ArcGIS. */
function buildMasterGeoJSON_() {
  const d = getDashboardData(PROP.getProperty('DASHBOARD_KEY'));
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
      properties: { tree_id: t[0], species_code: t[1], species: t[2], dbh_cm: t[3], height_m: t[4], volume_m3: t[5],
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
    MailApp.sendEmail(admin, 'Tree Registry – ' + (stuck + errors.length) + ' issue(s) need attention',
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
function downloadAttachment_(atts, fname) {
  const a = atts.find(x => x.filename && (x.filename === fname || x.filename.split('/').pop() === fname ||
    x.filename.endsWith('/' + fname) || (x.media_file_basename && x.media_file_basename === fname)));
  if (!a) return null;
  if (a.data_base64) {   // files sent inline by the web field app
    return Utilities.newBlob(Utilities.base64Decode(a.data_base64), a.mimetype || 'application/octet-stream', fname);
  }
  const url = a.download_url || a.download_large_url;
  const token = PROP.getProperty('KOBO_TOKEN');
  const res = UrlFetchApp.fetch(url, { headers: token ? { Authorization: 'Token ' + token } : {}, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return null;
  return res.getBlob();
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
