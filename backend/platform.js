'use strict';
/**
 * Platform layer: replaces the Google services the original Apps Script used
 *   SpreadsheetApp  -> Database (tables persisted to data/db.json, same row/column layout)
 *   CacheService    -> in-memory cache with TTL (sessions live here)
 *   PropertiesService, LockService, Utilities -> small local equivalents
 *   MailApp         -> nodemailer (SMTP) or console log when SMTP is not configured
 *   DriveApp        -> files saved in data/uploads
 *
 * The API is intentionally shaped like the Google one so the business logic in
 * business.js (the original Code.gs) runs unchanged.
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
const DB_FILE = path.join(DATA_DIR, 'db.json');
const UPLOAD_DIR = path.join(DATA_DIR, 'uploads');
const TIME_ZONE = process.env.APP_TIMEZONE || 'Africa/Cairo';
fs.mkdirSync(UPLOAD_DIR, { recursive: true });

// ---------- value helpers ----------
const isDate = v => v && typeof v === 'object' && typeof v.getTime === 'function' && typeof v.toISOString === 'function';
const clean = v => (v === undefined || v === null) ? '' : (isDate(v) ? v.toISOString() : v);

// ---------- Database ----------
class Sheet {
  constructor(db, name, rows) { this.db = db; this.name = name; this.rows = rows || []; }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, r.length), 0); }
  appendRow(arr) { this.rows.push(arr.map(clean)); this.db.touch(); return this; }
  deleteRow(n) { if (n >= 1 && n <= this.rows.length) this.rows.splice(n - 1, 1); this.db.touch(); return this; }
  getDataRange() { return this.getRange(1, 1, Math.max(this.rows.length, 1), Math.max(this.getLastColumn(), 1)); }
  getRange(row, col, nRows = 1, nCols = 1) { return new Range(this, row, col, nRows, nCols); }
}

class Range {
  constructor(sheet, row, col, nRows, nCols) { Object.assign(this, { sheet, row, col, nRows, nCols }); }
  getValues() {
    const out = [];
    for (let r = 0; r < this.nRows; r++) {
      const src = this.sheet.rows[this.row - 1 + r] || [];
      const line = [];
      for (let c = 0; c < this.nCols; c++) { const v = src[this.col - 1 + c]; line.push(v === undefined ? '' : v); }
      out.push(line);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) {
    const rows = this.sheet.rows;
    for (let r = 0; r < vals.length; r++) {
      const ri = this.row - 1 + r;
      while (rows.length <= ri) rows.push([]);
      for (let c = 0; c < vals[r].length; c++) {
        const ci = this.col - 1 + c;
        while (rows[ri].length < ci) rows[ri].push('');
        rows[ri][ci] = clean(vals[r][c]);
      }
    }
    this.sheet.db.touch();
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  // cosmetic only (header styling in Google Sheets) - kept so the logic runs unchanged
  setFontWeight() { return this; }
  setBackground() { return this; }
  setFontColor() { return this; }
}

class Database {
  constructor(file) {
    this.file = file; this.timer = null;
    this.sheets = new Map(); this.props = {};
    if (fs.existsSync(file)) {
      const j = JSON.parse(fs.readFileSync(file, 'utf8'));
      this.props = j.props || {};
      Object.entries(j.sheets || {}).forEach(([n, rows]) => this.sheets.set(n, new Sheet(this, n, rows)));
    }
  }
  touch() { // debounced atomic write
    if (this.timer) return;
    this.timer = setTimeout(() => { this.timer = null; this.flush(); }, 250);
  }
  flush() {
    if (this.timer) { clearTimeout(this.timer); this.timer = null; }
    const sheets = {}; this.sheets.forEach((s, n) => { sheets[n] = s.rows; });
    const tmp = this.file + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify({ props: this.props, sheets }));
    fs.renameSync(tmp, this.file);
  }
  getSheetByName(n) { return this.sheets.get(n) || null; }
  getSheets() { return [...this.sheets.values()]; }
  insertSheet(n) { const s = new Sheet(this, n, []); this.sheets.set(n, s); this.touch(); return s; }
  deleteSheet(s) { this.sheets.delete(s.name); this.touch(); }
  getSpreadsheetTimeZone() { return TIME_ZONE; }
  addEditor() {}      // Google Sheet sharing: not applicable
  removeEditor() {}
}
const db = new Database(DB_FILE);

// ---------- Cache (sessions, short-lived API cache) ----------
class Cache {
  constructor() { this.m = new Map(); }
  get(k) { const e = this.m.get(k); if (!e) return null; if (e.exp < Date.now()) { this.m.delete(k); return null; } return e.v; }
  put(k, v, ttl = 600) { this.m.set(k, { v: String(v), exp: Date.now() + ttl * 1000 }); }
  remove(k) { this.m.delete(k); }
  removeAll(keys) { keys.forEach(k => this.m.delete(k)); }
}
const scriptCache = new Cache();

// ---------- Utilities.formatDate ----------
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function formatDate(date, tz, pattern) {
  const d = isDate(date) ? date : new Date(date);
  const parts = {};
  new Intl.DateTimeFormat('en-GB', { timeZone: tz || TIME_ZONE, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' })
    .formatToParts(d).forEach(p => { parts[p.type] = p.value; });
  const mi = parseInt(parts.month, 10) - 1;
  const map = { yyyy: parts.year, MMMM: MONTHS[mi], MMM: MONTHS[mi].slice(0, 3), MM: parts.month, dd: parts.day, HH: parts.hour, mm: parts.minute, ss: parts.second };
  return pattern.replace(/yyyy|MMMM|MMM|MM|dd|HH|mm|ss/g, t => map[t]);
}

// ---------- Mail ----------
let transporter = null;
if (process.env.SMTP_HOST) {
  transporter = require('nodemailer').createTransport({
    host: process.env.SMTP_HOST, port: +(process.env.SMTP_PORT || 587), secure: process.env.SMTP_SECURE === 'true',
    auth: process.env.SMTP_USER ? { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS } : undefined
  });
}
const MailApp = {
  sendEmail(msg) {
    const mail = { from: process.env.MAIL_FROM || process.env.SMTP_USER || 'no-reply@localhost', to: msg.to, subject: msg.subject, html: msg.htmlBody, text: msg.body };
    if (!transporter) { console.log(`[mail:not-sent, SMTP not configured] to=${msg.to} subject="${msg.subject}"`); return; }
    transporter.sendMail(mail).catch(e => console.error('[mail] failed:', e.message));
  }
};

// ---------- Drive -> local uploads ----------
const DriveApp = {
  Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' }, Permission: { VIEW: 'VIEW' },
  getFoldersByName() { return { hasNext: () => true, next: () => folder }; },
  createFolder() { return folder; },
  getFileById(id) { return { setTrashed() { const f = path.join(UPLOAD_DIR, path.basename(String(id))); if (fs.existsSync(f)) fs.unlinkSync(f); } }; }
};
const folder = {
  createFile(blob) {
    const ext = (path.extname(blob.name || '') || '.jpg').toLowerCase().replace(/[^.a-z0-9]/g, '');
    if (!/^\.(jpe?g|png|gif|webp|svg)$/.test(ext)) throw new Error('Unsupported image type');
    const id = crypto.randomUUID() + ext;
    fs.writeFileSync(path.join(UPLOAD_DIR, id), blob.bytes);
    return { getId: () => id, setSharing() {} };
  }
};

module.exports = {
  db, UPLOAD_DIR, TIME_ZONE, cache: scriptCache,
  globals: {
    SpreadsheetApp: { getActiveSpreadsheet: () => db },
    CacheService: { getScriptCache: () => scriptCache },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in db.props ? db.props[k] : null), setProperty: (k, v) => { db.props[k] = String(v); db.touch(); }, deleteProperty: k => { delete db.props[k]; db.touch(); } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) }, // requests run one at a time
    Utilities: {
      formatDate, getUuid: () => crypto.randomUUID(),
      base64Decode: s => Buffer.from(s, 'base64'),
      newBlob: (bytes, type, name) => ({ bytes, type, name })
    },
    MailApp, DriveApp, console
  }
};
