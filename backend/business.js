'use strict';
/**
 * Loads the business logic (src/Code.gs, kept as-is) into an isolated V8 context
 * whose Google services are provided by platform.js.
 * Exposes: callApi(token, fn, args, branch), runJob(name), setup().
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const platform = require('./platform');

const SOURCE = path.join(__dirname, '..', 'src', 'Code.gs');
const sandbox = Object.assign({}, platform.globals, {
  // only used by the Apps Script web entry points, which Express replaces
  HtmlService: {}, ContentService: {}
});
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(SOURCE, 'utf8'), sandbox, { filename: 'Code.gs' });

const run = code => vm.runInContext(code, sandbox);

/** One API call. Each call starts with clean per-request state, like a fresh Apps Script execution. */
function callApi(token, fn, args, branch) {
  run('CTX = null; _bizState = null;');
  const result = sandbox.api(token || '', String(fn), Array.isArray(args) ? args : [], branch);
  run('CTX = null;');
  return result;
}

/** Scheduled jobs that were time-driven triggers in Apps Script. */
function runJob(name) {
  if (!['sendDailySummary', 'checkLowStockAlerts'].includes(name)) throw new Error('Unknown job');
  run('CTX = null; _bizState = null;');
  return sandbox[name]();
}

/** Creates all tables with demo data (admin@demo.com / admin123). Wipes existing data. */
function setup() {
  platform.cache.m.clear();   // drop cached reads and sessions
  run('CTX = null; _bizState = null; CacheService.getScriptCache().remove("schema_v"); CacheService.getScriptCache().remove("rbac_roles");');
  sandbox.setupDemoData();
  platform.db.props = {};          // force ensureSchema_ to re-run against the fresh tables
  platform.db.flush();
}

const ADMIN_EMAIL = 'admin@demo.com';   // login is not case-sensitive: Admin@demo.com works too
const ADMIN_PASSWORD = process.env.ADMIN_INITIAL_PASSWORD || 'admin';
const KEEP = ['Users', 'App_Settings', 'Branches', 'Roles'];

/** Clean start: all tables, roles, Main Branch and default settings, but NO business data and ONE admin user. */
function setupClean() {
  setup();                                       // builds every table (with demo rows) ...
  for (const sh of platform.db.getSheets()) {    // ... then empties all business tables (keeps header row)
    if (!KEEP.includes(sh.getName())) sh.rows.length = Math.min(sh.rows.length, 1);
  }
  const users = platform.db.getSheetByName('Users');
  users.rows.length = 1;                         // header only
  const now = run('getCurrentTimestamp()'), main = run('MAIN_BRANCH');
  // cols: id, name, email, password, role, active, created, reset_otp, branch
  users.appendRow([1, 'Admin', ADMIN_EMAIL, ADMIN_PASSWORD, 'admin', 1, now, '', main]);
  platform.cache.m.clear();   // cached reads must not show the demo rows that were just removed
  platform.db.flush();
}

const isInitialised = () => !!platform.db.getSheetByName('Users');

module.exports = { callApi, runJob, setup, setupClean, isInitialised, db: platform.db, UPLOAD_DIR: platform.UPLOAD_DIR };
