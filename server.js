'use strict';
const path = require('path');
const fs = require('fs');
const express = require('express');
const biz = require('./backend/business');

const PORT = process.env.PORT || 3000;
const JOB_HOUR = parseInt(process.env.JOB_HOUR || '20', 10); // daily summary + low-stock alert hour (server time)

// first run: create tables and demo data
if (!biz.isInitialised()) {
  biz.setupClean();
  console.log('First run: empty database created. Sign in with admin@demo.com / admin (then change the password).');
}
if (!fs.existsSync(path.join(__dirname, 'public', 'index.html'))) {
  require('./scripts/build-frontend');
}

const app = express();
app.disable('x-powered-by');
app.set('trust proxy', 1);
app.use((req, res, next) => {
  res.set({ 'X-Content-Type-Options': 'nosniff', 'Referrer-Policy': 'same-origin', 'X-Frame-Options': 'SAMEORIGIN' });
  next();
});
app.use(express.json({ limit: '15mb' })); // product images arrive as base64

// ---- brute-force guard for login / password reset ----
const attempts = new Map(); // ip -> { n, reset }
const LIMITED = new Set(['login', 'sendResetOTP', 'verifyResetOTP', 'resetPassword']);
function limited(ip, fn) {
  if (!LIMITED.has(fn)) return false;
  const now = Date.now(), e = attempts.get(ip);
  if (!e || e.reset < now) { attempts.set(ip, { n: 1, reset: now + 60_000 }); return false; }
  return ++e.n > 15;
}
setInterval(() => { const now = Date.now(); attempts.forEach((v, k) => { if (v.reset < now) attempts.delete(k); }); }, 60_000).unref();

// ---- the single API door (same contract as the old google.script.run.api) ----
app.post('/api', (req, res) => {
  const b = req.body || {};
  // shim sends { call:'api', args:[token, fn, args, branch] }
  const [token, fn, args, branch] = b.call === 'api' && Array.isArray(b.args) ? b.args : [b.token, b.fn, b.args, b.br];
  if (typeof fn !== 'string') return res.status(400).json({ success: false, message: 'Bad request' });
  if (limited(req.ip, fn)) return res.status(429).json({ success: false, message: 'Too many attempts. Wait a minute and try again.' });
  try {
    res.json(biz.callApi(token, fn, args, branch));
  } catch (e) {
    console.error('API error:', e);
    res.status(500).json({ success: false, message: 'Something went wrong. Please try again.' });
  }
});

app.get('/healthz', (_req, res) => res.json({ ok: true }));
app.use('/uploads', express.static(biz.UPLOAD_DIR, { index: false, maxAge: '7d', fallthrough: true }));
app.use(express.static(path.join(__dirname, 'public'), {
  setHeaders: (res, f) => { if (/index\.html$|sw\.js$/.test(f)) res.set('Cache-Control', 'no-cache'); }
}));

// ---- scheduled jobs (were time-driven triggers) ----
let lastRun = '';
setInterval(() => {
  const d = new Date(), key = d.toISOString().slice(0, 10);
  if (d.getHours() === JOB_HOUR && lastRun !== key) {
    lastRun = key;
    ['sendDailySummary', 'checkLowStockAlerts'].forEach(j => { try { biz.runJob(j); } catch (e) { console.error(j, e); } });
  }
}, 60_000).unref();

const server = app.listen(PORT, () => console.log(`Billing & Inventory running on http://localhost:${PORT}`));
const shutdown = () => { biz.db.flush(); server.close(() => process.exit(0)); };
process.on('SIGINT', shutdown); process.on('SIGTERM', shutdown);
