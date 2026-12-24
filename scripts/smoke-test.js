'use strict';
// Runs against a fresh temp database, no server needed.
process.env.DATA_DIR = require('fs').mkdtempSync(require('os').tmpdir() + '/bi-');
const biz = require('../backend/business');
const assert = require('assert');
biz.setup();
const call = (t, fn, ...a) => biz.callApi(t, fn, a, 0);

let r = call('', 'login', 'admin@demo.com', 'wrong'); assert(!r.success);
r = call('', 'login', 'admin@demo.com', 'admin123'); assert(r.success, JSON.stringify(r));
const tok = r.data.token;
assert(!call('badtoken', 'getProducts').success);
assert.strictEqual(call('badtoken', 'getProducts').code, 'AUTH');
assert(!call(tok, 'nopeFn').success);

for (const fn of ['getMyContext','getProducts','getCategories','getSuppliers','getCustomers','getInvoices','getPayments','getPurchaseOrders','getExpenses','getReturns','getLedger','getBranches','getRoles','getUsers','getLogs','getSidebarCounts','getStockTransfers','getDmcRecords','getMoneyTransfers']) {
  const x = call(tok, fn); assert(x.success, fn + ': ' + JSON.stringify(x).slice(0, 200)); console.log('ok', fn);
}
const d = call(tok, 'getDashboardStats', 1, 'admin', '', ''); assert(d.success, JSON.stringify(d).slice(0, 200)); console.log('ok getDashboardStats');
const rep = call(tok, 'getReportData', 'sales', '2025-01-01', '2027-01-01'); console.log('report sales:', rep.success);

// create invoice, pay it, check stock + due
const prods = call(tok, 'getProducts').data, p = prods[0], before = +p.stock_qty;
const inv = call(tok, 'addInvoice', { customer_id: 1, date: '2026-12-17', status: 'sent', items: [{ product_id: p.id, qty: 2, unit_price: p.sale_price }], discount: 0, shipping: 0 });
console.log('addInvoice:', inv.success, inv.message);
assert(inv.success, JSON.stringify(inv));
const after = +call(tok, 'getProducts').data.find(x => x.id == p.id).stock_qty;
assert.strictEqual(before - 2, after, 'stock should drop by 2');
console.log('stock', before, '->', after);
const logout = biz.callApi(tok, 'getUsers', [], 0); assert(logout.success);
console.log('\nSMOKE TEST PASSED');

// clean start: one admin, no business data
biz.setupClean();
const c = biz.callApi('', 'login', ['Admin@demo.com', 'admin'], 0); assert(c.success, 'clean login: ' + JSON.stringify(c));
const ct = c.data.token;
assert.strictEqual(call(ct, 'getUsers').data.length, 1, 'exactly one user');
for (const fn of ['getProducts', 'getCustomers', 'getSuppliers', 'getInvoices', 'getPayments', 'getPurchaseOrders', 'getExpenses']) {
  const x = call(ct, fn); assert(x.success && x.data.length === 0, fn + ' should be empty');
}
const newCustomer = call(ct, 'addCustomer', { name: 'Test Customer', phone: '555-0101' }, 1, 'admin');
assert(newCustomer.success, 'customer should be added: ' + JSON.stringify(newCustomer));
const duplicateCustomer = call(ct, 'addCustomer', { name: 'Duplicate Customer', phone: '555 0101' }, 1, 'admin');
assert(!duplicateCustomer.success, 'duplicate customer number should be rejected');
assert.strictEqual(duplicateCustomer.message, 'Customer already exists');
const cats = call(ct, 'getCategories').data; assert(cats.length === 1 && cats[0].name === 'Service', 'only built-in Service category');
assert(!biz.callApi('', 'login', ['admin@demo.com', 'admin123'], 0).success, 'old demo password must not work');
console.log('CLEAN START OK: 1 admin user, no data');
process.exit(0);
