// Minimal Google Apps Script mocks to exercise Code.gs end to end in Node.
const fs = require('fs'), vm = require('vm');
let uid = 0; const nid = () => 'id' + (++uid).toString().padStart(30, '0');
const props = {};
const PropertiesService = { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => props[k] = v }) };
function Blob(data, type, name) { this.data = data; this.type = type; this.name = name; }
Blob.prototype = { getAs(t) { return new Blob('PDF(' + String(this.data).slice(0, 40) + ')', t, this.name); }, setName(n) { this.name = n; return this; },
  getName() { return this.name; }, copyBlob() { return new Blob(this.data, this.type, this.name); }, getBytes() { return Buffer.from(String(this.data)); },
  getDataAsString() { return String(this.data); }, setContentType(t) { this.type = t; return this; }, getContentType() { return this.type; } };
const files = {}, folders = {};
function iter(a) { let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; }
function mkFile(blob, parent) { const f = { id: nid(), blob, parent, desc: '', getId() { return this.id; }, getName() { return this.blob.name; }, getUrl() { return 'https://drive/' + this.id; },
  getBlob() { return this.blob; }, moveTo(p) { this.parent = p.id; }, setDescription(d) { this.desc = d; }, getDescription() { return this.desc; } }; files[f.id] = f; return f; }
function mkFolder(name, parent) { const f = { id: nid(), name, parent, getId() { return this.id; }, getUrl() { return 'https://drive/' + this.id; },
  getFoldersByName(n) { return iter(Object.values(folders).filter(x => x.parent === this.id && x.name === n)); }, createFolder(n) { return mkFolder(n, this.id); },
  createFile(a, b, c) { const blob = typeof a === 'string' ? new Blob(b, c, a) : a; return mkFile(blob, this.id); },
  getFiles() { return iter(Object.values(files).filter(x => x.parent === this.id)); } }; folders[f.id] = f; return f; }
const DriveApp = { createFolder: n => mkFolder(n, 'root'), getFolderById: id => folders[id], getFileById: id => files[id] || { moveTo() {} } };
function mkSheet(name) { const rows = []; return { name, rows, getLastRow: () => rows.length, appendRow: r => rows.push(r.slice()),
  getRange(a, c, nr, nc) {
    if (typeof a === 'string') { const col = a.charCodeAt(0) - 65; return { getValues: () => rows.slice(1).map(r => [r[col] ?? '']), setFontWeight() { return this; }, setBackground() { return this; }, setFontColor() { return this; } }; }
    const r0 = a - 1, c0 = c - 1; nr = nr || 1; nc = nc || 1;
    return { getValues: () => { const out = []; for (let i = 0; i < nr; i++) { const r = rows[r0 + i] || []; out.push(Array.from({ length: nc }, (_, j) => r[c0 + j] ?? '')); } return out; },
      setValues: v => v.forEach((r, i) => { rows[r0 + i] = rows[r0 + i] || []; r.forEach((x, j) => rows[r0 + i][c0 + j] = x); }),
      setValue: v => { rows[r0] = rows[r0] || []; rows[r0][c0] = v; }, setFontWeight() { return this; }, setBackground() { return this; }, setFontColor() { return this; } };
  }, getDataRange() { return { getValues: () => rows.map(r => r.slice()) }; }, setFrozenRows() {} }; }
const sheets = {}; let ssId;
const SpreadsheetApp = { create: () => { ssId = nid(); return ss; }, openById: () => ss };
const ss = { getId: () => ssId, getUrl: () => 'https://sheet', getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = mkSheet(n)), getSheets: () => Object.values(sheets), deleteSheet() {} };
const mails = [];
const ctx = { PropertiesService, DriveApp, SpreadsheetApp, console,
  Utilities: { newBlob: (d, t, n) => new Blob(d, t, n), base64Decode: b => Buffer.from(b, 'base64'), getUuid: () => 'aaaaaaaa-bbbb-cccc-dddd-' + nid().slice(-12), formatDate: (d) => new Date(d).toISOString().slice(0, 10) },
  MimeType: { PDF: 'application/pdf', PLAIN_TEXT: 'text/plain' },
  UrlFetchApp: { fetch: (url) => ({ getResponseCode: () => 200, getBlob: () => new Blob('IMG ' + url, 'image/jpeg', url.split('/').pop()) }) },
  MailApp: { sendEmail: (to, subj, body, opt) => mails.push({ to, subj, opt }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  Logger: { log: () => {} },
  ContentService: { createTextOutput: s => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
  HtmlService: {}, ScriptApp: {},
};
vm.createContext(ctx);
for (const f of ['Reference.gs', 'Code.gs']) vm.runInContext(fs.readFileSync(__dirname + '/../apps_script/' + f, 'utf8'), ctx, { filename: f });
module.exports = { ctx, sheets, mails, props, files };
