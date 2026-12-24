// ==================== CONFIG ====================

// Uses the active spreadsheet (the one this script is bound to)

const SHEETS = {
  USERS: 'Users',
  CATEGORIES: 'Categories',
  SUPPLIERS: 'Suppliers',
  PRODUCTS: 'Products',
  STOCK_ADJUSTMENTS: 'Stock_Adjustments',
  PURCHASE_ORDERS: 'Purchase_Orders',
  PO_ITEMS: 'PO_Items',
  CUSTOMERS: 'Customers',
  INVOICES: 'Invoices',
  INVOICE_ITEMS: 'Invoice_Items',
  PAYMENTS: 'Payments',
  LEDGER: 'Ledger',
  LOGS: 'Activity_Logs',
  SETTINGS: 'App_Settings',
  RETURNS: 'Returns',
  RETURN_ITEMS: 'Return_Items',
  EXPENSES: 'Expenses',
  BRANCHES: 'Branches',
  BRANCH_STOCK: 'Branch_Stock',
  TRANSFERS: 'Stock_Transfers',
  MONEY_TRANSFERS: 'Money_Transfers',
  MONEY_OPENING_BALANCES: 'Money_Opening_Balances',
  CUSTOMER_CREDITS: 'Customer_Credits',
  DMC_RECORDS: 'DMC_Records',
  ROLES: 'Roles'
};

// cols: 0=id, 1=ret_num, 2=inv_id, 3=cust_id, 4=date, 5=total, 6=reason, 7=created_by, 8=created, 9=subtotal, 10=tax_amt, 11=sgst_amt, 12=cgst_amt, 13=igst_amt, 14=branch
const RET_COLS = { ID: 0, RET_NUMBER: 1, INVOICE_ID: 2, CUSTOMER_ID: 3, DATE: 4, TOTAL_AMOUNT: 5, REASON: 6, CREATED_BY: 7, CREATED: 8, SUBTOTAL: 9, TAX_AMOUNT: 10, SGST_AMOUNT: 11, CGST_AMOUNT: 12, IGST_AMOUNT: 13, BRANCH_ID: 14 };
// cols: 0=id, 1=ret_id, 2=prod_id, 3=qty, 4=price, 5=total, 6=hsn, 7=tax_rate, 8=tax_amt, 9=sgst_rate, 10=sgst_amt, 11=cgst_rate, 12=cgst_amt, 13=igst_rate, 14=igst_amt, 15=unit, 16=unit_factor
const RET_ITEM_COLS = { ID: 0, RETURN_ID: 1, PRODUCT_ID: 2, QTY: 3, UNIT_PRICE: 4, TOTAL: 5, HSN_CODE: 6, TAX_RATE: 7, TAX_AMOUNT: 8, SGST_RATE: 9, SGST_AMT: 10, CGST_RATE: 11, CGST_AMT: 12, IGST_RATE: 13, IGST_AMT: 14, UNIT: 15, UNIT_FACTOR: 16 };
// cols: 0=id, 1=date, 2=category, 3=amt, 4=desc, 5=paid_to, 6=method, 7=created_by, 8=created, 9=branch
const EXP_COLS = { ID: 0, DATE: 1, CATEGORY: 2, AMOUNT: 3, DESCRIPTION: 4, PAID_TO: 5, METHOD: 6, CREATED_BY: 7, CREATED: 8, BRANCH_ID: 9 };
const EXPENSE_CATEGORIES = ['Rent', 'Utilities', 'Salary', 'Transport', 'Marketing', 'Maintenance', 'Office Supplies', 'Other'];

// cols: 0=id, 1=name, 2=email, 3=pwd, 4=role, 5=active, 6=created, 7=reset_otp, 8=branch
const USER_COLS = { ID: 0, NAME: 1, EMAIL: 2, PASSWORD: 3, ROLE: 4, IS_ACTIVE: 5, CREATED: 6, RESET_OTP: 7, BRANCH_ID: 8 };

// Column indexes for Categories sheet
// | A: ID | B: Name | C: Description | D: Is Active | E: Created At |
const CAT_COLS = { ID: 0, NAME: 1, DESCRIPTION: 2, IS_ACTIVE: 3, CREATED: 4 };

// cols: 0=id, 1=name, 2=phone, 3=email, 4=address, 5=opening_bal, 6=active, 7=created, 8=state, 9=linked_cust
const SUP_COLS = { ID: 0, NAME: 1, PHONE: 2, EMAIL: 3, ADDRESS: 4, OPENING_BALANCE: 5, IS_ACTIVE: 6, CREATED: 7, STATE: 8, CUSTOMER_ID: 9 };

// cols: 0=id, 1=name, 2=cat_id, 3=sup_id, 4=sku, 5=pur_price, 6=sale_price, 7=stock, 8=reorder, 9=unit, 10=active, 11=created, 12=desc, 13=img, 14=brand, 15=hsn, 16=tax_rate, 17=disc_pct, 18=min_price, 19=expiry, 20=location, 21=weight, 22=second_unit, 23=units_per_second, 24=second_price (stock = all-branch total)
const PROD_COLS = { ID: 0, NAME: 1, CATEGORY_ID: 2, SUPPLIER_ID: 3, SKU: 4, PURCHASE_PRICE: 5, SALE_PRICE: 6, STOCK_QTY: 7, REORDER_LEVEL: 8, UNIT: 9, IS_ACTIVE: 10, CREATED: 11, DESCRIPTION: 12, IMAGE: 13, BRAND: 14, HSN_CODE: 15, TAX_RATE: 16, DISCOUNT_PCT: 17, MIN_SALE_PRICE: 18, EXPIRY_DATE: 19, LOCATION: 20, WEIGHT: 21, SECOND_UNIT: 22, UNIT_FACTOR: 23, SECOND_PRICE: 24 };

// Column indexes for Stock Adjustments sheet
// | A: ID | B: Product ID | C: Type | D: Qty | E: Reason | F: Adjusted By | G: Created At | H: Branch ID |
const STOCK_ADJ_COLS = { ID: 0, PRODUCT_ID: 1, TYPE: 2, QTY: 3, REASON: 4, ADJUSTED_BY: 5, CREATED: 6, BRANCH_ID: 7 };

// cols: 0=id, 1=po_num, 2=sup_id, 3=date, 4=status, 5=total, 6=paid, 7=due, 8=notes, 9=created_by, 10=created, 11=subtotal, 12=tax_amt, 13=sgst_amt, 14=cgst_amt, 15=igst_amt, 16=branch
const PO_COLS = { ID: 0, PO_NUMBER: 1, SUPPLIER_ID: 2, DATE: 3, STATUS: 4, TOTAL_AMOUNT: 5, PAID_AMOUNT: 6, DUE_AMOUNT: 7, NOTES: 8, CREATED_BY: 9, CREATED: 10, SUBTOTAL: 11, TAX_AMOUNT: 12, SGST_AMOUNT: 13, CGST_AMOUNT: 14, IGST_AMOUNT: 15, BRANCH_ID: 16 };

// cols: 0=id, 1=po_id, 2=prod_id, 3=qty, 4=price, 5=total, 6=hsn, 7=tax_rate, 8=tax_amt, 9=sgst_rate, 10=sgst_amt, 11=cgst_rate, 12=cgst_amt, 13=igst_rate, 14=igst_amt, 15=unit, 16=unit_factor
const PO_ITEM_COLS = { ID: 0, PO_ID: 1, PRODUCT_ID: 2, QTY: 3, UNIT_PRICE: 4, TOTAL: 5, HSN_CODE: 6, TAX_RATE: 7, TAX_AMOUNT: 8, SGST_RATE: 9, SGST_AMT: 10, CGST_RATE: 11, CGST_AMT: 12, IGST_RATE: 13, IGST_AMT: 14, UNIT: 15, UNIT_FACTOR: 16 };

// cols: 0=id, 1=name, 2=phone, 3=email, 4=address, 5=opening_bal, 6=active, 7=created, 8=state, 9=linked_sup
const CUST_COLS = { ID: 0, NAME: 1, PHONE: 2, EMAIL: 3, ADDRESS: 4, OPENING_BALANCE: 5, IS_ACTIVE: 6, CREATED: 7, STATE: 8, SUPPLIER_ID: 9 };

// cols: 0=id, 1=inv_num, 2=cust_id, 3=date, 4=status, 5=subtotal, 6=discount, 7=total, 8=paid, 9=due, 10=notes, 11=created_by, 12=created_at, 13=due_date, 14=pay_terms, 15=tax_amt, 16=shipping, 17=reference, 18=inv_type, 19=bill_addr, 20=sgst_amt, 21=cgst_amt, 22=igst_amt, 23=branch
const INV_COLS = { ID: 0, INV_NUMBER: 1, CUSTOMER_ID: 2, DATE: 3, STATUS: 4, SUBTOTAL: 5, DISCOUNT: 6, TOTAL_AMOUNT: 7, PAID_AMOUNT: 8, DUE_AMOUNT: 9, NOTES: 10, CREATED_BY: 11, CREATED: 12, DUE_DATE: 13, PAYMENT_TERMS: 14, TAX_AMOUNT: 15, SHIPPING: 16, REFERENCE: 17, INV_TYPE: 18, BILLING_ADDRESS: 19, SGST_AMOUNT: 20, CGST_AMOUNT: 21, IGST_AMOUNT: 22, BRANCH_ID: 23 };

// cols: 0=id, 1=inv_id, 2=prod_id, 3=qty, 4=price, 5=discount, 6=total, 7=tax_rate, 8=tax_amt, 9=hsn, 10=sgst_rate, 11=sgst_amt, 12=cgst_rate, 13=cgst_amt, 14=igst_rate, 15=igst_amt, 16=unit, 17=unit_factor
const INV_ITEM_COLS = { ID: 0, INVOICE_ID: 1, PRODUCT_ID: 2, QTY: 3, UNIT_PRICE: 4, DISCOUNT: 5, TOTAL: 6, TAX_RATE: 7, TAX_AMOUNT: 8, HSN_CODE: 9, SGST_RATE: 10, SGST_AMT: 11, CGST_RATE: 12, CGST_AMT: 13, IGST_RATE: 14, IGST_AMT: 15, UNIT: 16, UNIT_FACTOR: 17 };

// Payment return details are optional and only apply to the overpayment portion.
const PAYMENT_COLS = { ID: 0, TYPE: 1, REFERENCE_ID: 2, REFERENCE_NUMBER: 3, AMOUNT: 4, METHOD: 5, DATE: 6, NOTES: 7, CREATED_BY: 8, CREATED: 9, RETURN_AMOUNT: 10, RETURN_REASON: 11, RETURN_METHOD: 12 };
const CUSTOMER_CREDIT_COLS = { ID: 0, INVOICE_ID: 1, CUSTOMER_ID: 2, AMOUNT: 3, DATE: 4, NOTES: 5, CREATED_BY: 6, CREATED: 7, BRANCH_ID: 8 };
// cols: 0=id, 1=dmc_number, 2=scope, 3=product_id, 4=dmc_qty, 5=exit_number, 6=measured_qty, 7=action, 8=customer_id, 9=invoice_id, 10=branch_id, 11=date, 12=notes, 13=created_by, 14=created
const DMC_COLS = { ID: 0, DMC_NUMBER: 1, SCOPE: 2, PRODUCT_ID: 3, DMC_QTY: 4, EXIT_NUMBER: 5, MEASURED_QTY: 6, ACTION: 7, CUSTOMER_ID: 8, INVOICE_ID: 9, BRANCH_ID: 10, DATE: 11, NOTES: 12, CREATED_BY: 13, CREATED: 14, EXIT_ROWS: 15 };

// Column indexes for Ledger sheet
// | A: ID | B: Date | C: Type | D: Reference ID | E: Reference Number | F: Party Name | G: Debit | H: Credit | I: Balance | J: Notes | K: Created At |
const LEDGER_COLS = { ID: 0, DATE: 1, TYPE: 2, REFERENCE_ID: 3, REFERENCE_NUMBER: 4, PARTY_NAME: 5, DEBIT: 6, CREDIT: 7, BALANCE: 8, NOTES: 9, CREATED: 10 };

// Indian states for GST
const INDIAN_STATES = ['Andhra Pradesh','Arunachal Pradesh','Assam','Bihar','Chhattisgarh','Goa','Gujarat','Haryana','Himachal Pradesh','Jharkhand','Karnataka','Kerala','Madhya Pradesh','Maharashtra','Manipur','Meghalaya','Mizoram','Nagaland','Odisha','Punjab','Rajasthan','Sikkim','Tamil Nadu','Telangana','Tripura','Uttar Pradesh','Uttarakhand','West Bengal','Andaman and Nicobar Islands','Chandigarh','Dadra and Nagar Haveli and Daman and Diu','Delhi','Jammu and Kashmir','Ladakh','Lakshadweep','Puducherry'];

// calc GST split based on intra/inter state
function calcGST(taxRate, lineTotal, partyState) {
  const rate = parseFloat(taxRate) || 0;
  const amt = lineTotal * rate / 100;
  const bizState = getBusinessState();
  const intra = bizState && partyState && bizState.toLowerCase().trim() === partyState.toLowerCase().trim();
  if (intra) {
    const half = rate / 2;
    const halfAmt = Math.round(amt / 2 * 100) / 100;
    return { taxRate: rate, taxAmt: amt, sgstRate: half, sgstAmt: halfAmt, cgstRate: half, cgstAmt: amt - halfAmt, igstRate: 0, igstAmt: 0 };
  }
  return { taxRate: rate, taxAmt: amt, sgstRate: 0, sgstAmt: 0, cgstRate: 0, cgstAmt: 0, igstRate: rate, igstAmt: amt };
}

// get business state from settings
// app name from settings (tab title, emails)
function appName_() {
  try { const r = getSheetData(SHEETS.SETTINGS).find(x => x[0] === 'app_name'); return (r && r[1]) || 'Billing & Inventory'; } catch(e) { return 'Billing & Inventory'; }
}

let _bizState = null; // read once per request
function getBusinessState() {
  if (_bizState !== null) return _bizState;
  try {
    const data = getSheetData(SHEETS.SETTINGS);
    const row = data.find(r => r[0] === 'business_state');
    return (_bizState = row ? (row[1] || '') : '');
  } catch(e) { return ''; }
}

function getIndianStates() { return INDIAN_STATES; }

// ==================== WEB APP ====================

function doGet(e) {
  if (e && e.parameter && e.parameter.manifest === '1') {
    const manifestIcon = 'data:image/svg+xml,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 192"><rect width="192" height="192" rx="32" fill="#001f3f"/><rect x="57" y="38" width="78" height="116" rx="8" fill="#fff"/><rect x="72" y="60" width="48" height="8" fill="#0074D9"/><rect x="72" y="82" width="48" height="8" fill="#0074D9"/><rect x="72" y="104" width="32" height="8" fill="#0074D9"/><rect x="72" y="130" width="48" height="10" fill="#001f3f"/></svg>');
    const manifest = {
      name: appName_(),
      short_name: appName_(),
      description: 'Billing and inventory management',
      start_url: '?source=pwa',
      scope: './',
      display: 'standalone',
      orientation: 'any',
      background_color: '#ffffff',
      theme_color: '#001f3f',
      icons: [
        { src: manifestIcon, sizes: 'any', type: 'image/svg+xml', purpose: 'any' },
        { src: manifestIcon, sizes: 'any', type: 'image/svg+xml', purpose: 'maskable' }
      ]
    };
    return ContentService.createTextOutput(JSON.stringify(manifest))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.sw === '1') {
    const sw = [
      "const CACHE='billing-inventory-pwa-v1';",
      "self.addEventListener('install',event=>{self.skipWaiting();});",
      "self.addEventListener('activate',event=>{event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k)))));self.clients.claim();});",
      "self.addEventListener('fetch',event=>{",
      "  if(event.request.method!=='GET')return;",
      "  if(event.request.mode==='navigate'){event.respondWith(fetch(event.request).then(response=>{if(response&&response.ok){const copy=response.clone();caches.open(CACHE).then(cache=>cache.put(event.request,copy));}return response;}).catch(()=>caches.match(event.request).then(r=>r||caches.match('./'))));return;}",
      "  event.respondWith(caches.match(event.request).then(cached=>cached||fetch(event.request).then(response=>{",
      "    if(response&&response.ok){const copy=response.clone();caches.open(CACHE).then(cache=>cache.put(event.request,copy));}",
      "    return response;",
      "  }).catch(()=>cached)));",
      "});"
    ].join('');
    return ContentService.createTextOutput(sw)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle(appName_())
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

// splice CSS / JavaScript into index
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

// ==================== ACCESS · ROLES · BRANCHES ====================

let CTX = null; // caller of the current api() request
const SESSION_TTL = 1800; // 30 min, renewed on every call
const MAIN_BRANCH = 1;
const SCHEMA_V = '9';

// cols: 0=id, 1=name, 2=code, 3=phone, 4=address, 5=gstin, 6=state, 7=active, 8=created
const BR_COLS = { ID: 0, NAME: 1, CODE: 2, PHONE: 3, ADDRESS: 4, GSTIN: 5, STATE: 6, IS_ACTIVE: 7, CREATED: 8 };
const MONEY_OPENING_COLS = { BRANCH_ID: 0, AMOUNTS: 1, RECORDED_BY: 2, RECORDED_AT: 3 };
// cols: 0=prod_id, 1=branch_id, 2=qty (base unit)
const BS_COLS = { PRODUCT_ID: 0, BRANCH_ID: 1, QTY: 2 };
// cols: 0=id, 1=tr_num, 2=date, 3=from, 4=to, 5=items json, 6=notes, 7=created_by, 8=created, 9=status, 10=received_by, 11=received_at
const TR_COLS = { ID: 0, TR_NUMBER: 1, DATE: 2, FROM_BRANCH: 3, TO_BRANCH: 4, ITEMS: 5, NOTES: 6, CREATED_BY: 7, CREATED: 8, STATUS: 9, RECEIVED_BY: 10, RECEIVED_AT: 11 };
// blank status = old transfer, stock already moved
const trStatus_ = r => String(r[TR_COLS.STATUS] || 'received');
// cols: 0=key, 1=label, 2=all_branches, 3=system, 4=perms json, 5=created
const ROLE_C = { KEY: 0, LABEL: 1, ALL_BRANCHES: 2, IS_SYSTEM: 3, PERMS: 4, CREATED: 5 };

// pages the role matrix governs (keys = sidebar menu ids). special rows use View only
const RBAC_PAGES = [
  { key: 'dashboard', label: 'Dashboard', group: 'General' },
  { key: 'invoices', label: 'Invoices', group: 'Sales' },
  { key: 'customers', label: 'Customers', group: 'Sales' },
  { key: 'payments', label: 'Payments', group: 'Sales' },
  { key: 'moneyTransfers', label: 'Transfer Money', group: 'Accounts' },
  { key: 'returns', label: 'Returns', group: 'Sales' },
  { key: 'products', label: 'Products', group: 'Inventory' },
  { key: 'categories', label: 'Categories', group: 'Inventory' },
  { key: 'stockAdjustments', label: 'Stock Adjustments', group: 'Inventory' },
  { key: 'dmc', label: 'Import', group: 'Inventory' },
  { key: 'transfers', label: 'Stock Transfers', group: 'Inventory' },
  { key: 'purchaseOrders', label: 'Purchase Orders', group: 'Purchases' },
  { key: 'suppliers', label: 'Suppliers', group: 'Purchases' },
  { key: 'expenses', label: 'Expenses', group: 'Accounts' },
  { key: 'ledger', label: 'Ledger', group: 'Accounts' },
  { key: 'paymentMethods', label: 'Payment Methods', group: 'Accounts' },
  { key: 'reports', label: 'Reports', group: 'Accounts' },
  { key: 'branches', label: 'Branches', group: 'System' },
  { key: 'users', label: 'Users', group: 'System' },
  { key: 'roles', label: 'Roles & Permissions', group: 'System' },
  { key: 'logs', label: 'Activity Logs', group: 'System' },
  { key: 'settings', label: 'Settings', group: 'System' },
  { key: 'cost', label: 'See Cost Price & Profit', group: 'Special', viewOnly: 1 },
  { key: 'discount', label: 'Give Discounts', group: 'Special', viewOnly: 1 },
  { key: 'allUsers', label: 'Edit Other Users\' Invoices', group: 'Special', viewOnly: 1 }
];
const PERM_CODES = ['v', 'a', 'e', 'd'];

// new columns on sheets that already exist: sheet | col | header
const SCHEMA_ADDS = [
  [SHEETS.PAYMENTS, PAYMENT_COLS.RETURN_AMOUNT, 'Return Amount'], [SHEETS.PAYMENTS, PAYMENT_COLS.RETURN_REASON, 'Return Reason'], [SHEETS.PAYMENTS, PAYMENT_COLS.RETURN_METHOD, 'Return Method'],
  [SHEETS.USERS, USER_COLS.BRANCH_ID, 'Branch ID'],
  [SHEETS.PRODUCTS, PROD_COLS.SECOND_UNIT, 'Second Unit'], [SHEETS.PRODUCTS, PROD_COLS.UNIT_FACTOR, 'Units In Second Unit'], [SHEETS.PRODUCTS, PROD_COLS.SECOND_PRICE, 'Second Unit Price'],
  [SHEETS.INVOICES, INV_COLS.BRANCH_ID, 'Branch ID'], [SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.UNIT, 'Unit'], [SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.UNIT_FACTOR, 'Unit Factor'],
  [SHEETS.PURCHASE_ORDERS, PO_COLS.BRANCH_ID, 'Branch ID'], [SHEETS.PO_ITEMS, PO_ITEM_COLS.UNIT, 'Unit'], [SHEETS.PO_ITEMS, PO_ITEM_COLS.UNIT_FACTOR, 'Unit Factor'],
  [SHEETS.RETURNS, RET_COLS.BRANCH_ID, 'Branch ID'], [SHEETS.RETURN_ITEMS, RET_ITEM_COLS.UNIT, 'Unit'], [SHEETS.RETURN_ITEMS, RET_ITEM_COLS.UNIT_FACTOR, 'Unit Factor'],
  [SHEETS.EXPENSES, EXP_COLS.BRANCH_ID, 'Branch ID'], [SHEETS.STOCK_ADJUSTMENTS, STOCK_ADJ_COLS.BRANCH_ID, 'Branch ID'],
  [SHEETS.CUSTOMERS, CUST_COLS.SUPPLIER_ID, 'Linked Supplier ID'], [SHEETS.SUPPLIERS, SUP_COLS.CUSTOMER_ID, 'Linked Customer ID'],
  [SHEETS.TRANSFERS, TR_COLS.STATUS, 'Status'], [SHEETS.TRANSFERS, TR_COLS.RECEIVED_BY, 'Received By'], [SHEETS.TRANSFERS, TR_COLS.RECEIVED_AT, 'Received At'],
  [SHEETS.DMC_RECORDS, DMC_COLS.EXIT_ROWS, 'Exit Rows JSON']
];

// fn -> 'public' | 'any' | [page or [pages], 'v' | 'a|e' ...]
const PROD_LOOKUP = ['products', 'invoices', 'purchaseOrders', 'returns', 'stockAdjustments', 'dmc', 'transfers', 'dashboard'];
const GATES = {
  login: 'public', sendResetOTP: 'public', verifyResetOTP: 'public', resetPassword: 'public', getSettings: 'public',
  getMyContext: 'any', getProfile: 'any', updateProfile: 'any', changePassword: 'any', getBranches: 'any', getRoles: 'any', getSidebarCounts: 'any',
  getDashboardStats: ['dashboard', 'v'],
  getUsers: ['users', 'v'], addUser: ['users', 'a'], updateUser: ['users', 'e'], deleteUser: ['users', 'd'],
  toggleRbac: ['roles', 'e'], saveRole: ['roles', 'a|e'], deleteRole: ['roles', 'd'],
  addBranch: ['branches', 'a'], updateBranch: ['branches', 'e'], deleteBranch: ['branches', 'd'],
  getCategories: [['categories', 'products'], 'v'], addCategory: ['categories', 'a'], updateCategory: ['categories', 'e'], deleteCategory: ['categories', 'd'],
  getSuppliers: [['suppliers', 'products', 'purchaseOrders', 'payments', 'customers'], 'v'], addSupplier: ['suppliers', 'a'], updateSupplier: ['suppliers', 'e'], deleteSupplier: ['suppliers', 'd'], getSupplierHistory: ['suppliers', 'v'],
  getProducts: [PROD_LOOKUP, 'v'], addProduct: ['products', 'a'], updateProduct: ['products', 'e'], deleteProduct: ['products', 'd'],
  uploadProductImage: ['products', 'a|e'], deleteProductImage: ['products', 'e|d'],
  getStockAdjustments: ['stockAdjustments', 'v'], addStockAdjustment: ['stockAdjustments', 'a'], quickStockAdjust: ['stockAdjustments', 'a'], changeProductStock: ['stockAdjustments', 'a'],
  getDmcRecords: ['dmc', 'v'], addDmcRecord: ['dmc', 'a'], addDmcExit: ['dmc', 'a'],
  getStockTransfers: ['transfers', 'v'], addStockTransfer: ['transfers', 'a'], deleteStockTransfer: ['transfers', 'd'], receiveStockTransfer: ['transfers', 'a|e'],
  getPartyBalance: [['invoices', 'purchaseOrders', 'payments'], 'v'], getPaymentReceipt: ['payments', 'v'],
  getPurchaseOrders: ['purchaseOrders', 'v'], getPurchaseOrderItems: ['purchaseOrders', 'v'], addPurchaseOrder: ['purchaseOrders', 'a'], updatePurchaseOrder: ['purchaseOrders', 'e'],
  updatePurchaseOrderStatus: ['purchaseOrders', 'e'], deletePurchaseOrder: ['purchaseOrders', 'd'], emailPurchaseOrder: ['purchaseOrders', 'v'],
  getCustomers: [['customers', 'invoices', 'returns', 'payments', 'reports', 'dmc'], 'v'], addCustomer: [['customers', 'invoices', 'dmc'], 'a'], updateCustomer: ['customers', 'e'], deleteCustomer: ['customers', 'd'],
  getCustomerInvoices: ['customers', 'v'], getCustomerLedger: ['customers', 'v'], getCustomerReturns: ['customers', 'v'], getCustomerStatement: ['customers', 'v'], emailCustomerStatement: ['customers', 'v'],
  getInvoices: [['invoices', 'payments', 'returns'], 'v'], getInvoiceItems: [['invoices', 'returns'], 'v'], getCustomerBillData: ['invoices', 'v'],
  addInvoice: ['invoices', 'a'], updateInvoice: ['invoices', 'e'], deleteInvoice: ['invoices', 'd'], duplicateInvoice: ['invoices', 'a'], updateInvoiceStatus: ['invoices', 'e'],
  emailInvoice: ['invoices', 'v'], getOverdueInvoices: ['invoices', 'v'], sendOverdueReminders: ['invoices', 'e'],
  getPayments: ['payments', 'v'], addPayment: ['payments', 'a'], addCustomerCredit: ['payments', 'a'], updatePayment: ['payments', 'e'], deletePayment: ['payments', 'd'], emailPaymentReceipt: ['payments', 'v'],
  getLedger: ['ledger', 'v'],
  getExpenses: ['expenses', 'v'], addExpense: ['expenses', 'a'], updateExpense: ['expenses', 'e'], deleteExpense: ['expenses', 'd'],
  getReturns: ['returns', 'v'], getReturnItems: ['returns', 'v'], addReturn: ['returns', 'a'], updateReturn: ['returns', 'e'], deleteReturn: ['returns', 'd'],
  getReportData: ['reports', 'v'], getLogs: ['logs', 'v'], updateSettings: ['settings', 'e'],
  savePaymentMethods: ['paymentMethods', 'e'],
  getMoneyTransfers: ['moneyTransfers', 'v'],
  setMoneyOpeningBalances: ['moneyTransfers', 'v'],
  addMoneyTransfer: ['moneyTransfers', 'a'],
  deleteMoneyTransfer: ['moneyTransfers', 'd']
};

const iso_ = v => v instanceof Date ? v.toISOString() : (v || '');
const sheetTimeZone_ = () => SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
function dateOnly_(v) {
  if (v === '' || v == null) return '';
  if (v instanceof Date) return Utilities.formatDate(v, sheetTimeZone_(), 'yyyy-MM-dd');
  const text = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
  const date = new Date(text);
  return Number.isNaN(date.getTime()) ? text : Utilities.formatDate(date, sheetTimeZone_(), 'yyyy-MM-dd');
}
const deny_ = () => ({ success: false, message: 'You do not have permission for this action. Ask the admin to update your role.' });
const brOf_ = v => parseInt(v) || MAIN_BRANCH;
// row belongs to the branch in view (br 0 = all)
const inBr_ = v => !CTX || !CTX.br || brOf_(v) === CTX.br;
// branch a new record goes to: own branch, or the picked / viewed one for all-branch roles
const wBr_ = v => !CTX ? MAIN_BRANCH : !CTX.all ? CTX.home : (parseInt(v) || CTX.br || CTX.home);
const baseQty_ = (q, f) => (parseFloat(q) || 0) * (parseFloat(f) || 1);

// one door for every client call: token -> caller -> permission gate -> handler
function api(tok, fn, args, br) {
  const g = GATES[fn];
  if (!g || typeof globalThis[fn + '_'] !== 'function') return { success: false, message: 'Unknown action' };
  try {
    ensureSchema_();
    if (g !== 'public') {
      const c = CacheService.getScriptCache(), uid = tok ? c.get('tok_' + tok) : null;
      CTX = uid ? ctxOf_(uid, br) : null;
      if (!CTX) return { success: false, code: 'AUTH', message: 'Your session has ended. Please log in again.' };
      if (g !== 'any' && ![].concat(g[0]).some(p => can_(p, g[1]))) return deny_();
      c.put('tok_' + tok, String(CTX.id), SESSION_TTL);
    }
    const cacheableReads = ['getSettings', 'getBranches', 'getSidebarCounts', 'getMyContext'];
    if (cacheableReads.indexOf(fn) >= 0) {
      const c = CacheService.getScriptCache();
      const owner = CTX ? String(CTX.id) : 'public';
      const cacheKey = 'api_' + fn + '_' + owner + '_' + (parseInt(br) || 0);
      const hit = c.get(cacheKey);
      if (hit) {
        try { return JSON.parse(hit); } catch (e) {}
      }
      const result = globalThis[fn + '_'].apply(null, args || []);
      if (result && result.success) c.put(cacheKey, JSON.stringify(result), 15);
      return result;
    }
    const result = globalThis[fn + '_'].apply(null, args || []);
    if (/^(add|update|delete|toggle|save|set|change|receive|quick)/.test(fn) && result && result.success) {
      const c = CacheService.getScriptCache();
      c.removeAll(['api_getSettings_public_0', 'api_getBranches_' + (CTX ? CTX.id : '') + '_' + (parseInt(br) || 0)]);
    }
    return result;
  } catch (e) {
    console.error(fn + ': ' + (e && e.stack || e));
    return { success: false, message: 'Something went wrong. Please try again.' };
  }
}

function ctxOf_(uid, br) {
  const u = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(uid));
  if (!u || u.data[USER_COLS.IS_ACTIVE] != 1) return null;
  const role = String(u.data[USER_COLS.ROLE] || 'user'), isAdmin = role === 'admin';
  const r = rolesCached_().find(x => x.key === role);
  const all = isAdmin || !!(r && r.all_branches), home = brOf_(u.data[USER_COLS.BRANCH_ID]);
  return {
    id: parseInt(u.data[USER_COLS.ID]), name: u.data[USER_COLS.NAME], email: u.data[USER_COLS.EMAIL], role,
    label: isAdmin ? 'Admin' : (r ? r.label : role), isAdmin, all, home, br: all ? (parseInt(br) || 0) : home,
    perms: isAdmin ? rbacDefaultPerms_('admin') : ((r && r.perms) || {})
  };
}

function can_(page, perm) {
  if (!CTX) return false;
  if (CTX.isAdmin) return true;
  const c = CTX.perms[page];
  return !!c && String(perm || 'v').split('|').some(p => +c[p] === 1);
}

// what the client keeps about the signed-in user
function userPayload_() {
  const b = branchMap_()[CTX.home];
  return { id: CTX.id, name: CTX.name, email: CTX.email, role: CTX.role, role_label: CTX.label, branch_id: CTX.home,
    branch_name: b ? b.name : 'Main Branch', all_branches: CTX.all ? 1 : 0, is_admin: CTX.isAdmin ? 1 : 0, permissions: CTX.perms };
}
function getMyContext_() { return { success: true, data: userPayload_() }; }

// starting grants; admin = everything (locked)
function rbacDefaultPerms_(key) {
  const p = {}, set = (ks, s) => ks.forEach(k => { p[k] = { v: +s.includes('v'), a: +s.includes('a'), e: +s.includes('e'), d: +s.includes('d') }; });
  set(RBAC_PAGES.map(x => x.key), key === 'admin' ? 'vaed' : '');
  if (key === 'user') { set(['dashboard', 'products'], 'v'); set(['invoices'], 'vae'); set(['customers', 'payments'], 'va'); }
  return p;
}

function readRoles_() {
  if (!getSheet(SHEETS.ROLES)) return [];
  return getSheetData(SHEETS.ROLES).filter(r => r[ROLE_C.KEY] !== '').map(r => {
    let perms = {}; try { perms = JSON.parse(r[ROLE_C.PERMS] || '{}'); } catch (e) {}
    return { key: String(r[ROLE_C.KEY]), label: r[ROLE_C.LABEL] || String(r[ROLE_C.KEY]), all_branches: +r[ROLE_C.ALL_BRANCHES] ? 1 : 0, is_system: +r[ROLE_C.IS_SYSTEM] ? 1 : 0, perms };
  });
}
function rolesCached_() {
  const c = CacheService.getScriptCache(), hit = c.get('rbac_roles');
  if (hit) return JSON.parse(hit);
  const roles = readRoles_();
  c.put('rbac_roles', JSON.stringify(roles), 600);
  return roles;
}
const rolesDirty_ = () => CacheService.getScriptCache().remove('rbac_roles');

function getRoles_() {
  const full = can_('roles', 'v'), uc = {};
  getSheetData(SHEETS.USERS).forEach(u => { const k = String(u[USER_COLS.ROLE] || 'user'); uc[k] = (uc[k] || 0) + 1; });
  return { success: true, pages: full ? RBAC_PAGES : [], data: readRoles_().map(r => ({
    key: r.key, label: r.label, all_branches: r.key === 'admin' ? 1 : r.all_branches, is_system: r.is_system, users: uc[r.key] || 0,
    perms: full ? (r.key === 'admin' ? rbacDefaultPerms_('admin') : r.perms) : undefined })) };
}

// flip one V/A/E/D cell; view off clears the rest, any other on turns view on
function toggleRbac_(key, page, perm, value) {
  if (PERM_CODES.indexOf(perm) < 0 || !RBAC_PAGES.some(p => p.key === page)) return { success: false, message: 'Unknown permission' };
  if (key === 'admin') return { success: false, message: 'Admin always has full access' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const hit = findRowByValue(SHEETS.ROLES, ROLE_C.KEY, key);
    if (!hit) return { success: false, message: 'Role not found' };
    let p = {}; try { p = JSON.parse(hit.data[ROLE_C.PERMS] || '{}'); } catch (e) {}
    const c = p[page] || (p[page] = { v: 0, a: 0, e: 0, d: 0 });
    c[perm] = value ? 1 : 0;
    if (perm === 'v' && !value) c.a = c.e = c.d = 0;
    if (perm !== 'v' && value) c.v = 1;
    getSheet(SHEETS.ROLES).getRange(hit.row, ROLE_C.PERMS + 1).setValue(JSON.stringify(p));
    rolesDirty_();
    logActivity(CTX.id, 'UPDATE', 'Roles', key);
    return { success: true, perms: p };
  } finally { lock.releaseLock(); }
}

// new role (copies another role's ticks) or rename / all-branch switch
function saveRole_(d) {
  const label = String(d.label || '').trim();
  if (!label) return { success: false, message: 'Role name is required' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const roles = readRoles_(), sh = getSheet(SHEETS.ROLES), lc = label.toLowerCase();
    if (d.key) {
      if (!can_('roles', 'e')) return deny_();
      if (d.key === 'admin') return { success: false, message: 'The Admin role cannot be changed' };
      const hit = findRowByValue(SHEETS.ROLES, ROLE_C.KEY, d.key);
      if (!hit) return { success: false, message: 'Role not found' };
      if (roles.some(r => r.key !== d.key && r.label.toLowerCase() === lc)) return { success: false, message: 'A role with this name already exists' };
      sh.getRange(hit.row, ROLE_C.LABEL + 1, 1, 2).setValues([[label, d.all_branches ? 1 : 0]]);
    } else {
      if (!can_('roles', 'a')) return deny_();
      const key = lc.replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'role';
      if (roles.some(r => r.key === key || r.label.toLowerCase() === lc)) return { success: false, message: 'A role with this name already exists' };
      const src = roles.find(r => r.key === d.copy_from);
      const perms = src ? (src.key === 'admin' ? rbacDefaultPerms_('admin') : src.perms) : { dashboard: { v: 1, a: 0, e: 0, d: 0 } };
      sh.appendRow([key, label, d.all_branches ? 1 : 0, 0, JSON.stringify(perms), getCurrentTimestamp()]);
    }
    rolesDirty_();
    logActivity(CTX.id, d.key ? 'UPDATE' : 'CREATE', 'Roles', d.key || label);
    return { success: true, message: 'Role saved' };
  } finally { lock.releaseLock(); }
}

function deleteRole_(key) {
  const hit = findRowByValue(SHEETS.ROLES, ROLE_C.KEY, key);
  if (!hit) return { success: false, message: 'Role not found' };
  if (+hit.data[ROLE_C.IS_SYSTEM]) return { success: false, message: 'Built-in roles cannot be deleted' };
  const n = getSheetData(SHEETS.USERS).filter(u => String(u[USER_COLS.ROLE]) === key).length;
  if (n) return { success: false, message: n + ' user(s) still have this role. Give them another role first.' };
  getSheet(SHEETS.ROLES).deleteRow(hit.row);
  rolesDirty_();
  logActivity(CTX.id, 'DELETE', 'Roles', key);
  return { success: true, message: 'Role deleted' };
}

// ==================== BRANCHES ====================

function branchMap_() {
  const m = {};
  getSheetData(SHEETS.BRANCHES).forEach(r => {
    if (r[BR_COLS.ID] === '') return;
    m[r[BR_COLS.ID]] = { id: r[BR_COLS.ID], name: r[BR_COLS.NAME], code: r[BR_COLS.CODE] || '', phone: r[BR_COLS.PHONE] || '', address: r[BR_COLS.ADDRESS] || '',
      gstin: r[BR_COLS.GSTIN] || '', state: r[BR_COLS.STATE] || '', is_active: r[BR_COLS.IS_ACTIVE] };
  });
  return m;
}
const brName_ = (m, v) => (m[brOf_(v)] || {}).name || 'Main Branch';

function getBranches_() {
  const uc = {};
  getSheetData(SHEETS.USERS).forEach(u => { const b = brOf_(u[USER_COLS.BRANCH_ID]); uc[b] = (uc[b] || 0) + 1; });
  const data = getSheetData(SHEETS.BRANCHES).filter(r => r[BR_COLS.ID] !== '').map(r => ({
    id: r[BR_COLS.ID], name: r[BR_COLS.NAME], code: r[BR_COLS.CODE] || '', phone: r[BR_COLS.PHONE] || '', address: r[BR_COLS.ADDRESS] || '',
    gstin: r[BR_COLS.GSTIN] || '', state: r[BR_COLS.STATE] || '', is_active: r[BR_COLS.IS_ACTIVE], users: uc[r[BR_COLS.ID]] || 0, created_at: iso_(r[BR_COLS.CREATED])
  }));
  return { success: true, data };
}

function addBranch_(d) {
  const name = String(d.name || '').trim();
  if (!name) return { success: false, message: 'Branch name is required' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (getSheetData(SHEETS.BRANCHES).some(r => String(r[BR_COLS.NAME]).toLowerCase() === name.toLowerCase())) return { success: false, message: 'A branch with this name already exists' };
    const id = getNextId(SHEETS.BRANCHES);
    getSheet(SHEETS.BRANCHES).appendRow([id, name, String(d.code || '').trim().toUpperCase(), d.phone || '', d.address || '', d.gstin || '', d.state || '', 1, getCurrentTimestamp()]);
    logActivity(CTX.id, 'CREATE', 'Branches', id);
    return { success: true, message: 'Branch added' };
  } finally { lock.releaseLock(); }
}

function updateBranch_(d) {
  const name = String(d.name || '').trim();
  if (!name) return { success: false, message: 'Branch name is required' };
  const hit = findRowByValue(SHEETS.BRANCHES, BR_COLS.ID, parseInt(d.id));
  if (!hit) return { success: false, message: 'Branch not found' };
  if (getSheetData(SHEETS.BRANCHES).some(r => r[BR_COLS.ID] != parseInt(d.id) && String(r[BR_COLS.NAME]).toLowerCase() === name.toLowerCase())) return { success: false, message: 'A branch with this name already exists' };
  const active = brOf_(d.id) === MAIN_BRANCH ? 1 : (parseInt(d.is_active) ? 1 : 0);
  const row = hit.data.slice();
  [row[BR_COLS.NAME], row[BR_COLS.CODE], row[BR_COLS.PHONE], row[BR_COLS.ADDRESS], row[BR_COLS.GSTIN], row[BR_COLS.STATE], row[BR_COLS.IS_ACTIVE]] =
    [name, String(d.code || '').trim().toUpperCase(), d.phone || '', d.address || '', d.gstin || '', d.state || '', active];
  getSheet(SHEETS.BRANCHES).getRange(hit.row, 1, 1, row.length).setValues([row]);
  logActivity(CTX.id, 'UPDATE', 'Branches', parseInt(d.id));
  return { success: true, message: 'Branch updated' };
}

function deleteBranch_(id) {
  const bid = brOf_(id);
  if (bid === MAIN_BRANCH) return { success: false, message: 'Main Branch cannot be deleted' };
  const hit = findRowByValue(SHEETS.BRANCHES, BR_COLS.ID, bid);
  if (!hit) return { success: false, message: 'Branch not found' };
  const used = (sheet, col) => getSheetData(sheet).some(r => r[col] !== '' && brOf_(r[col]) === bid);
  const busy = getSheetData(SHEETS.USERS).some(r => brOf_(r[USER_COLS.BRANCH_ID]) === bid) ? 'users' :
    getSheetData(SHEETS.BRANCH_STOCK).some(r => brOf_(r[BS_COLS.BRANCH_ID]) === bid && (parseFloat(r[BS_COLS.QTY]) || 0) > 0) ? 'stock' :
    (used(SHEETS.INVOICES, INV_COLS.BRANCH_ID) || used(SHEETS.PURCHASE_ORDERS, PO_COLS.BRANCH_ID) || used(SHEETS.EXPENSES, EXP_COLS.BRANCH_ID) ||
     used(SHEETS.TRANSFERS, TR_COLS.FROM_BRANCH) || used(SHEETS.TRANSFERS, TR_COLS.TO_BRANCH)) ? 'records' : '';
  if (busy) return { success: false, message: 'This branch still has ' + busy + '. Set it to Inactive instead of deleting it.' };
  getSheet(SHEETS.BRANCHES).deleteRow(hit.row);
  logActivity(CTX.id, 'DELETE', 'Branches', bid);
  return { success: true, message: 'Branch deleted' };
}

// ==================== BRANCH STOCK ====================

const bsKey_ = (p, b) => Number(p) + '|' + brOf_(b);
function bsRead_() {
  const sh = getSheet(SHEETS.BRANCH_STOCK), n = sh.getLastRow() - 1;
  const vals = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [], m = new Map();
  vals.forEach((r, i) => { if (r[BS_COLS.PRODUCT_ID] !== '') m.set(bsKey_(r[BS_COLS.PRODUCT_ID], r[BS_COLS.BRANCH_ID]), { i, q: parseFloat(r[BS_COLS.QTY]) || 0 }); });
  return { sh, vals, m };
}
const branchQty_ = (bs, p, b) => { const e = bs.m.get(bsKey_(p, b)); return e ? e.q : 0; };
// stock a product row shows: branch in view, or all-branch total
const viewQty_ = (bs, row) => CTX && CTX.br ? branchQty_(bs, row[PROD_COLS.ID], CTX.br) : (parseFloat(row[PROD_COLS.STOCK_QTY]) || 0);

// signed base-unit moves [{pid, bid, qty}] -> Branch_Stock + product totals, one write per sheet
function moveStock_(moves, bs) {
  moves = moves.filter(x => x.pid && x.qty);
  if (!moves.length) return;
  bs = bs || bsRead_();
  const add = [], touched = new Set();
  moves.forEach(x => {
    const k = bsKey_(x.pid, x.bid);
    let e = bs.m.get(k);
    if (!e) { e = { i: -1, q: 0, row: [Number(x.pid), brOf_(x.bid), 0] }; bs.m.set(k, e); add.push(e); }
    e.q = Math.max(0, e.q + x.qty);
    if (e.i >= 0) bs.vals[e.i][BS_COLS.QTY] = e.q; else e.row[BS_COLS.QTY] = e.q;
    touched.add(Number(x.pid));
  });
  if (bs.vals.length) bs.sh.getRange(2, BS_COLS.QTY + 1, bs.vals.length, 1).setValues(bs.vals.map(r => [r[BS_COLS.QTY]]));
  if (add.length) bs.sh.getRange(bs.sh.getLastRow() + 1, 1, add.length, 3).setValues(add.map(e => e.row));
  add.forEach(e => { e.i = bs.vals.length; bs.vals.push(e.row); }); // keep bs reusable
  const tot = new Map();
  bs.m.forEach((e, k) => { const p = Number(k.split('|')[0]); if (touched.has(p)) tot.set(p, (tot.get(p) || 0) + e.q); });
  const ps = getSheet(SHEETS.PRODUCTS), n = ps.getLastRow() - 1;
  if (n < 1) return;
  const ids = ps.getRange(2, PROD_COLS.ID + 1, n, 1).getValues(), st = ps.getRange(2, PROD_COLS.STOCK_QTY + 1, n, 1).getValues();
  ids.forEach((r, i) => { if (tot.has(Number(r[0]))) st[i][0] = tot.get(Number(r[0])); });
  ps.getRange(2, PROD_COLS.STOCK_QTY + 1, n, 1).setValues(st);
}

// first shortfall for lines at branch bid ('' = ok); back = qty given back first (old lines on edit)
function stockShort_(lines, bid, bs, back) {
  const need = new Map();
  lines.forEach(i => { const p = Number(i.product_id); need.set(p, (need.get(p) || 0) + baseQty_(i.qty, i.unit_factor)); });
  for (const [p, q] of need) {
    const have = branchQty_(bs, p, bid) + ((back && back.get(p)) || 0);
    if (q > have + 1e-9) return 'Insufficient stock for ' + getProductNameById(p) + ' at this branch (Available: ' + have + ', Needed: ' + q + ')';
  }
  return '';
}
// base qty per product from stored item rows
function qtyByProd_(rows, pc, qc, fc) {
  const m = new Map();
  rows.forEach(r => { const p = Number(r[pc]); m.set(p, (m.get(p) || 0) + baseQty_(r[qc], r[fc])); });
  return m;
}
const movesOf_ = (m, bid, sign) => Array.from(m, ([pid, q]) => ({ pid, bid, qty: sign * q }));

function prodMap_() {
  const m = new Map();
  getSheetData(SHEETS.PRODUCTS).forEach(r => { if (r[PROD_COLS.ID] !== '') m.set(Number(r[PROD_COLS.ID]), r); });
  return m;
}
// chosen unit -> base-unit factor (decided by the product, never by the client)
function lineUnit_(p, unit) {
  const su = String(p[PROD_COLS.SECOND_UNIT] || '').trim(), f = parseFloat(p[PROD_COLS.UNIT_FACTOR]) || 0;
  return su && f > 0 && String(unit || '').trim().toLowerCase() === su.toLowerCase() ? { unit: su, factor: f } : { unit: p[PROD_COLS.UNIT] || 'pcs', factor: 1 };
}
// client lines -> lines with server unit + factor; null when a product is missing
function normLines_(items, pm) {
  const out = (items || []).map(i => {
    const p = pm.get(Number(i.product_id));
    if (!p) return null;
    const u = lineUnit_(p, i.unit);
    return Object.assign({}, i, { product_id: Number(i.product_id), unit: u.unit, unit_factor: u.factor, prod: p });
  });
  return out.some(x => !x) ? null : out;
}

function validLineQuantities_(items) {
  return Array.isArray(items) && items.every(i => {
    const qty = Number(i && i.qty);
    return Number.isFinite(qty) && qty > 0;
  });
}

const asLines_ = q => Array.from(q, ([product_id, qty]) => ({ product_id, qty }));

// invoice item rows + totals; line discount only with the discount right
function invLines_(lines, invId, custState) {
  const t = { subtotal: 0, tax: 0, sgst: 0, cgst: 0, igst: 0, rows: [] }, disc = can_('discount', 'v');
  let itemId = getNextId(SHEETS.INVOICE_ITEMS);
  lines.forEach(i => {
    const qty = parseFloat(i.qty) || 0, price = parseFloat(i.unit_price) || 0, p = i.prod;
    const itemDisc = disc ? (parseFloat(i.discount) || 0) : 0, lineTotal = (qty * price) - itemDisc;
    const gst = calcGST(parseFloat(p[PROD_COLS.TAX_RATE]) || 0, lineTotal, custState);
    t.subtotal += lineTotal; t.tax += gst.taxAmt; t.sgst += gst.sgstAmt; t.cgst += gst.cgstAmt; t.igst += gst.igstAmt;
    t.rows.push([itemId++, invId, i.product_id, qty, price, itemDisc, lineTotal, gst.taxRate, gst.taxAmt, p[PROD_COLS.HSN_CODE] || '',
      gst.sgstRate, gst.sgstAmt, gst.cgstRate, gst.cgstAmt, gst.igstRate, gst.igstAmt, i.unit, i.unit_factor]);
  });
  return t;
}

// PO / return item rows + totals (both sheets share one col layout)
function docLines_(lines, parentId, state, sheetName) {
  const t = { subtotal: 0, tax: 0, sgst: 0, cgst: 0, igst: 0, rows: [] };
  let itemId = getNextId(sheetName);
  lines.forEach(i => {
    const qty = parseFloat(i.qty) || 0, price = parseFloat(i.unit_price) || 0, lineTotal = qty * price, p = i.prod;
    const gst = calcGST(parseFloat(p[PROD_COLS.TAX_RATE]) || 0, lineTotal, state);
    t.subtotal += lineTotal; t.tax += gst.taxAmt; t.sgst += gst.sgstAmt; t.cgst += gst.cgstAmt; t.igst += gst.igstAmt;
    t.rows.push([itemId++, parentId, i.product_id, qty, price, lineTotal, p[PROD_COLS.HSN_CODE] || '', gst.taxRate, gst.taxAmt,
      gst.sgstRate, gst.sgstAmt, gst.cgstRate, gst.cgstAmt, gst.igstRate, gst.igstAmt, i.unit, i.unit_factor]);
  });
  return t;
}

// branch of every money doc, for rows that only point at a doc (ledger, payments)
function docBranches_() {
  const m = { invoice: {}, purchase: {}, return: {}, expense: {}, payment_in: {}, payment_out: {}, payment_refund_out: {}, payment_refund_in: {} };
  getSheetData(SHEETS.INVOICES).forEach(r => { m.invoice[r[INV_COLS.ID]] = brOf_(r[INV_COLS.BRANCH_ID]); });
  getSheetData(SHEETS.PURCHASE_ORDERS).forEach(r => { m.purchase[r[PO_COLS.ID]] = brOf_(r[PO_COLS.BRANCH_ID]); });
  getSheetData(SHEETS.RETURNS).forEach(r => { m.return[r[RET_COLS.ID]] = brOf_(r[RET_COLS.BRANCH_ID]); });
  getSheetData(SHEETS.EXPENSES).forEach(r => { m.expense[r[EXP_COLS.ID]] = brOf_(r[EXP_COLS.BRANCH_ID]); });
  getSheetData(SHEETS.PAYMENTS).forEach(r => {
    const cust = r[PAYMENT_COLS.TYPE] === 'customer';
    const branch = (cust ? m.invoice : m.purchase)[r[PAYMENT_COLS.REFERENCE_ID]] || MAIN_BRANCH;
    (cust ? m.payment_in : m.payment_out)[r[PAYMENT_COLS.ID]] = branch;
    (cust ? m.payment_refund_out : m.payment_refund_in)[r[PAYMENT_COLS.ID]] = branch;
  });
  return m;
}

// ==================== CUSTOMER = SUPPLIER LINK ====================

function setCell_(sheetName, idCol, id, col, val) {
  const hit = findRowByValue(sheetName, idCol, parseInt(id));
  if (hit) getSheet(sheetName).getRange(hit.row, col + 1).setValue(val);
}
// copy contact fields to the linked party (customer + supplier sheets share these cols)
function syncParty_(sheetName, cols, id, src) {
  const hit = findRowByValue(sheetName, cols.ID, parseInt(id));
  if (!hit) return;
  const row = hit.data.slice();
  ['NAME', 'PHONE', 'EMAIL', 'ADDRESS', 'STATE'].forEach(k => { row[cols[k]] = src[cols[k]]; });
  getSheet(sheetName).getRange(hit.row, 1, 1, row.length).setValues([row]);
}
// customer that is also a supplier: create / pick / keep in step, or unlink. returns '' or a problem
function linkSupplier_(custId, d, row) {
  const cid = parseInt(custId), cur = parseInt(row[CUST_COLS.SUPPLIER_ID]) || 0, want = d.also_supplier === true || d.also_supplier == 1;
  const setCust = v => setCell_(SHEETS.CUSTOMERS, CUST_COLS.ID, cid, CUST_COLS.SUPPLIER_ID, v);
  const setSup = (sid, v) => setCell_(SHEETS.SUPPLIERS, SUP_COLS.ID, sid, SUP_COLS.CUSTOMER_ID, v);
  if (!want) { if (cur) { setSup(cur, ''); setCust(''); } return ''; }
  const pick = parseInt(d.link_supplier_id) || cur;
  if (pick) {
    const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, pick);
    if (!sup) return 'Linked supplier not found';
    const owner = parseInt(sup.data[SUP_COLS.CUSTOMER_ID]) || 0;
    if (owner && owner !== cid) return 'That supplier is already linked to another customer';
    if (cur && cur !== pick) setSup(cur, '');
    if (pick === cur) syncParty_(SHEETS.SUPPLIERS, SUP_COLS, pick, row);
    setSup(pick, cid); setCust(pick);
    return '';
  }
  if (!can_('suppliers', 'a')) return 'You need the Suppliers > Add right to make this customer a supplier';
  const sid = getNextId(SHEETS.SUPPLIERS);
  getSheet(SHEETS.SUPPLIERS).appendRow([sid, row[CUST_COLS.NAME], row[CUST_COLS.PHONE] || '', row[CUST_COLS.EMAIL] || '', row[CUST_COLS.ADDRESS] || '', 0, 1, getCurrentTimestamp(), row[CUST_COLS.STATE] || '', cid]);
  setCust(sid);
  logActivity(CTX.id, 'CREATE', 'Suppliers', sid);
  return '';
}

// ==================== STOCK TRANSFERS ====================

function getStockTransfers_() {
  const bm = branchMap_(), un = {}, pn = {};
  getSheetData(SHEETS.USERS).forEach(r => { un[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
  getSheetData(SHEETS.PRODUCTS).forEach(r => { pn[r[PROD_COLS.ID]] = r[PROD_COLS.NAME]; });
  const data = getSheetData(SHEETS.TRANSFERS).filter(r => r[TR_COLS.ID] !== '' && (inBr_(r[TR_COLS.FROM_BRANCH]) || inBr_(r[TR_COLS.TO_BRANCH]))).map(r => {
    let items = []; try { items = JSON.parse(r[TR_COLS.ITEMS] || '[]'); } catch (e) {}
    items.forEach(i => { i.product_name = pn[i.product_id] || 'Unknown'; });
    return { id: r[TR_COLS.ID], tr_number: r[TR_COLS.TR_NUMBER], date: dateOnly_(r[TR_COLS.DATE]),
      from_branch_id: brOf_(r[TR_COLS.FROM_BRANCH]), from_branch: brName_(bm, r[TR_COLS.FROM_BRANCH]),
      to_branch_id: brOf_(r[TR_COLS.TO_BRANCH]), to_branch: brName_(bm, r[TR_COLS.TO_BRANCH]),
      items, item_count: items.length, notes: r[TR_COLS.NOTES] || '', created_by_name: un[r[TR_COLS.CREATED_BY]] || 'Unknown', created_at: iso_(r[TR_COLS.CREATED]),
      status: trStatus_(r), received_by_name: un[r[TR_COLS.RECEIVED_BY]] || '', received_at: iso_(r[TR_COLS.RECEIVED_AT]) };
  });
  return { success: true, data: data.reverse() };
}

function addStockTransfer_(d) {
  const from = CTX.all ? parseInt(d.from_branch_id) : CTX.home, to = parseInt(d.to_branch_id), bm = branchMap_();
  if (!from || !to || from === to) return { success: false, message: 'Pick two different branches' };
  if (!bm[from] || !bm[to] || bm[to].is_active != 1) return { success: false, message: 'The receiving branch is not active' };
  const lines = normLines_((d.items || []).filter(i => i.product_id && parseFloat(i.qty) > 0), prodMap_());
  if (!lines || !lines.length) return { success: false, message: 'Add at least one item' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const bs = bsRead_(), short = stockShort_(lines, from, bs);
    if (short) return { success: false, message: short };
    const id = getNextId(SHEETS.TRANSFERS), no = getNextAutoNumber(SHEETS.TRANSFERS, TR_COLS.TR_NUMBER, 'TRF');
    const items = lines.map(i => ({ product_id: i.product_id, qty: parseFloat(i.qty), unit: i.unit, unit_factor: i.unit_factor }));
    getSheet(SHEETS.TRANSFERS).appendRow([id, no, d.date || getCurrentTimestamp(), from, to, JSON.stringify(items), d.notes || '', CTX.id, getCurrentTimestamp(), 'in_transit', '', '']);
    // leaves the sender now, lands at the receiver on confirm
    moveStock_(movesOf_(trQty_(items), from, -1), bs);
    logActivity(CTX.id, 'CREATE', 'Stock_Transfers', id);
    return { success: true, message: 'Transfer ' + no + ' sent. ' + bm[to].name + ' must confirm receipt before the stock shows there.' };
  } finally { lock.releaseLock(); }
}
const trQty_ = items => qtyByProd_(items.map(i => [i.product_id, i.qty, i.unit_factor]), 0, 1, 2);

// receiving branch confirms (stock in) or rejects (stock back to sender)
function receiveStockTransfer_(id, accept) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const hit = findRowByValue(SHEETS.TRANSFERS, TR_COLS.ID, parseInt(id));
    if (!hit) return { success: false, message: 'Transfer not found' };
    if (trStatus_(hit.data) !== 'in_transit') return { success: false, message: 'This transfer is already ' + trStatus_(hit.data).replace('_', ' ') };
    const from = brOf_(hit.data[TR_COLS.FROM_BRANCH]), to = brOf_(hit.data[TR_COLS.TO_BRANCH]);
    if (!CTX.all && CTX.home !== to) return { success: false, message: 'Only the receiving branch can confirm this transfer' };
    let items = []; try { items = JSON.parse(hit.data[TR_COLS.ITEMS] || '[]'); } catch (e) {}
    moveStock_(movesOf_(trQty_(items), accept ? to : from, 1));
    const now = getCurrentTimestamp();
    getSheet(SHEETS.TRANSFERS).getRange(hit.row, TR_COLS.STATUS + 1, 1, 3).setValues([[accept ? 'received' : 'rejected', CTX.id, now]]);
    logActivity(CTX.id, accept ? 'RECEIVE' : 'REJECT', 'Stock_Transfers', parseInt(id));
    return { success: true, message: accept ? 'Receipt confirmed. Stock added to ' + branchMap_()[to].name + '.' : 'Transfer rejected. Stock went back to ' + branchMap_()[from].name + '.' };
  } finally { lock.releaseLock(); }
}

// undo a transfer: stock goes back to the sending branch
function deleteStockTransfer_(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const hit = findRowByValue(SHEETS.TRANSFERS, TR_COLS.ID, parseInt(id));
    if (!hit) return { success: false, message: 'Transfer not found' };
    let items = []; try { items = JSON.parse(hit.data[TR_COLS.ITEMS] || '[]'); } catch (e) {}
    const from = brOf_(hit.data[TR_COLS.FROM_BRANCH]), to = brOf_(hit.data[TR_COLS.TO_BRANCH]), bs = bsRead_(), st = trStatus_(hit.data);
    const short = st === 'received' ? stockShort_(items, to, bs) : '';
    if (short) return { success: false, message: 'Cannot undo: ' + short.charAt(0).toLowerCase() + short.slice(1) };
    const q = trQty_(items);
    // rejected = stock already back home
    if (st !== 'rejected') moveStock_((st === 'received' ? movesOf_(q, to, -1) : []).concat(movesOf_(q, from, 1)), bs);
    getSheet(SHEETS.TRANSFERS).deleteRow(hit.row);
    logActivity(CTX.id, 'DELETE', 'Stock_Transfers', parseInt(id));
    return { success: true, message: 'Transfer undone. Stock is back at the sending branch.' };
  } finally { lock.releaseLock(); }
}

// ==================== SCHEMA UPGRADE (additive, runs once) ====================

function ensureSchema_() {
  const c = CacheService.getScriptCache();
  if (c.get('schema_v') === SCHEMA_V) return;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHEMA_V') === SCHEMA_V) { c.put('schema_v', SCHEMA_V, 21600); return; }
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (props.getProperty('SCHEMA_V') === SCHEMA_V) return;
    const ss = SpreadsheetApp.getActiveSpreadsheet(), now = getCurrentTimestamp();
    const head = rng => rng.setFontWeight('bold').setBackground('#001f3f').setFontColor('white');
    SCHEMA_ADDS.forEach(([name, col, label]) => {
      const sh = ss.getSheetByName(name);
      if (sh && !sh.getRange(1, col + 1).getValue()) head(sh.getRange(1, col + 1).setValue(label));
    });
    const mk = (name, headers) => {
      if (ss.getSheetByName(name)) return null;
      const sh = ss.insertSheet(name);
      head(sh.getRange(1, 1, 1, headers.length).setValues([headers]));
      return sh;
    };
    const set = {};
    getSheetData(SHEETS.SETTINGS).forEach(r => { set[r[0]] = r[1]; });
    const br = mk(SHEETS.BRANCHES, ['ID', 'Name', 'Code', 'Phone', 'Address', 'GSTIN', 'State', 'Is Active', 'Created At']);
    if (br) br.appendRow([MAIN_BRANCH, 'Main Branch', 'MAIN', set.business_phone || '', set.business_address || '', set.gstin || '', set.business_state || '', 1, now]);
    const bs = mk(SHEETS.BRANCH_STOCK, ['Product ID', 'Branch ID', 'Qty']);
    if (bs) { // today's stock all starts in Main Branch
      const rows = getSheetData(SHEETS.PRODUCTS).filter(r => r[PROD_COLS.ID] !== '' && (parseFloat(r[PROD_COLS.STOCK_QTY]) || 0) > 0)
        .map(r => [r[PROD_COLS.ID], MAIN_BRANCH, parseFloat(r[PROD_COLS.STOCK_QTY]) || 0]);
      if (rows.length) bs.getRange(2, 1, rows.length, 3).setValues(rows);
    }
    mk(SHEETS.TRANSFERS, ['ID', 'Transfer Number', 'Date', 'From Branch', 'To Branch', 'Items', 'Notes', 'Created By', 'Created At', 'Status', 'Received By', 'Received At']);
    mk(SHEETS.MONEY_TRANSFERS, ['ID', 'Transfer Number', 'Date', 'Branch ID', 'From Method', 'To Method', 'Amount', 'Notes', 'Created By', 'Created At']);
    mk(SHEETS.MONEY_OPENING_BALANCES, ['Branch ID', 'Amounts JSON', 'Recorded By', 'Recorded At']);
    mk(SHEETS.CUSTOMER_CREDITS, ['ID', 'Invoice ID', 'Customer ID', 'Credit Amount', 'Date', 'Notes', 'Approved By', 'Created At', 'Branch ID']);
    mk(SHEETS.DMC_RECORDS, ['ID', 'Import Number', 'Scope', 'Product ID', 'Import Qty', 'Exit Number', 'Measured Qty', 'Action', 'Customer ID', 'Invoice ID', 'Branch ID', 'Date', 'Notes', 'Created By', 'Created At', 'Exit Rows JSON']);
    const rl = mk(SHEETS.ROLES, ['Role Key', 'Label', 'All Branches', 'System', 'Permissions', 'Created At']);
    if (rl) rl.getRange(2, 1, 2, 6).setValues([
      ['admin', 'Admin', 1, 1, JSON.stringify(rbacDefaultPerms_('admin')), now],
      ['user', 'User', 0, 1, JSON.stringify(rbacDefaultPerms_('user')), now]]);
    const us = ss.getSheetByName(SHEETS.USERS), n = us ? us.getLastRow() - 1 : 0;
    if (n > 0) { // users without a branch -> Main Branch
      const ids = us.getRange(2, 1, n, 1).getValues(), rng = us.getRange(2, USER_COLS.BRANCH_ID + 1, n, 1);
      rng.setValues(rng.getValues().map((r, i) => [ids[i][0] !== '' && !r[0] ? MAIN_BRANCH : r[0]]));
    }
    props.setProperty('SCHEMA_V', SCHEMA_V);
    c.put('schema_v', SCHEMA_V, 21600);
    rolesDirty_();
  } finally { lock.releaseLock(); }
}

// ==================== HELPER FUNCTIONS ====================

function getSheet(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(sheetName);
}

function getSheetData(sheetName) {
  const sheet = getSheet(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  // read all data using getDataRange to capture full width
  const all = sheet.getDataRange().getValues();
  return all.slice(1); // skip header row
}

function getNextId(sheetName) {
  const sheet = getSheet(sheetName);
  if (sheet.getLastRow() < 2) return 1;
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat().filter(id => id !== '');
  return ids.length > 0 ? Math.max(...ids) + 1 : 1;
}

function sanitizeHtml(str) {
  if (!str) return '';
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function findRowByValue(sheetName, colIndex, value) {
  const data = getSheetData(sheetName);
  for (let i = 0; i < data.length; i++) {
    if (data[i][colIndex] == value) {
      return { row: i + 2, data: data[i] };
    }
  }
  return null;
}

function normalizeAccountEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalizeAccountEmail_(email));
}

function grantSheetAccess_(email) {
  const normalizedEmail = normalizeAccountEmail_(email);
  if (!isValidEmail_(normalizedEmail)) return { success: false, message: 'A valid email address is required for Sheet access' };
  try {
    SpreadsheetApp.getActiveSpreadsheet().addEditor(normalizedEmail);
    return { success: true };
  } catch (error) {
    console.error('Grant Sheet access error:', error);
    return { success: false, message: 'Could not grant Google Sheet access. Check the spreadsheet sharing permissions.' };
  }
}

function revokeSheetAccess_(email) {
  const normalizedEmail = normalizeAccountEmail_(email);
  if (!isValidEmail_(normalizedEmail)) return;
  try {
    SpreadsheetApp.getActiveSpreadsheet().removeEditor(normalizedEmail);
  } catch (error) {
    console.error('Revoke Sheet access error:', error);
  }
}

function getCurrentTimestamp() {
  return new Date().toISOString();
}


function getNextAutoNumber(sheetName, colIndex, prefix) {
  const data = getSheetData(sheetName);
  if (data.length === 0) return prefix + '-0001';
  const numbers = data.map(r => {
    const val = String(r[colIndex]);
    const num = parseInt(val.replace(prefix + '-', ''));
    return isNaN(num) ? 0 : num;
  });
  const max = Math.max(...numbers);
  return prefix + '-' + String(max + 1).padStart(4, '0');
}

function findAllRowsByValue(sheetName, colIndex, value) {
  const data = getSheetData(sheetName);
  const results = [];
  for (let i = 0; i < data.length; i++) {
    if (data[i][colIndex] == value) {
      results.push({ row: i + 2, data: data[i] });
    }
  }
  return results;
}

const SERVICE_CATEGORY_NAME_ = 'service';
function serviceCategoryIds_() {
  return new Set(getSheetData(SHEETS.CATEGORIES)
    .filter(r => String(r[CAT_COLS.NAME] || '').trim().toLowerCase() === SERVICE_CATEGORY_NAME_)
    .map(r => String(r[CAT_COLS.ID])));
}

function ensureServiceCategory_() {
  const sheet = getSheet(SHEETS.CATEGORIES);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = getSheetData(SHEETS.CATEGORIES);
    const existing = data.find(r => String(r[CAT_COLS.NAME] || '').trim().toLowerCase() === SERVICE_CATEGORY_NAME_);
    if (existing) {
      if (existing[CAT_COLS.NAME] !== 'Service' || existing[CAT_COLS.IS_ACTIVE] != 1) {
        const row = data.indexOf(existing) + 2;
        sheet.getRange(row, CAT_COLS.NAME + 1).setValue('Service');
        sheet.getRange(row, CAT_COLS.IS_ACTIVE + 1).setValue(1);
      }
      return;
    }
    sheet.appendRow([getNextId(SHEETS.CATEGORIES), 'Service', 'Non-stock services', 1, getCurrentTimestamp()]);
  } finally {
    lock.releaseLock();
  }
}

function isServiceProductRow_(productRow, serviceCategoryIds) {
  return !!productRow && serviceCategoryIds.has(String(productRow[PROD_COLS.CATEGORY_ID]));
}

function stockableInvoiceLines_(lines, serviceCategoryIds) {
  return lines.filter(line => !isServiceProductRow_(line.prod, serviceCategoryIds));
}

function invoiceQtyByProd_(rows, serviceCategoryIds) {
  const products = prodMap_(), quantities = new Map();
  rows.forEach(row => {
    const productId = Number(row[INV_ITEM_COLS.PRODUCT_ID]);
    const product = products.get(productId);
    if (product && isServiceProductRow_(product, serviceCategoryIds)) return;
    quantities.set(productId, (quantities.get(productId) || 0) + baseQty_(row[INV_ITEM_COLS.QTY], row[INV_ITEM_COLS.UNIT_FACTOR]));
  });
  return quantities;
}

// single move in base units at one branch
function updateProductStock(productId, qty, type, branchId) {
  moveStock_([{ pid: parseInt(productId), bid: brOf_(branchId), qty: (type === 'add' ? 1 : -1) * (parseFloat(qty) || 0) }]);
}

function createLedgerEntry(type, refId, refNumber, partyName, debit, credit, notes) {
  const sheet = getSheet(SHEETS.LEDGER);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = getSheetData(SHEETS.LEDGER);
    const lastBalance = data.length > 0 ? (parseFloat(data[data.length - 1][LEDGER_COLS.BALANCE]) || 0) : 0;
    const newBalance = lastBalance + (parseFloat(debit) || 0) - (parseFloat(credit) || 0);
    const newId = getNextId(SHEETS.LEDGER);
    sheet.appendRow([
      newId,
      getCurrentTimestamp(),
      type,
      refId,
      refNumber,
      partyName,
      parseFloat(debit) || 0,
      parseFloat(credit) || 0,
      newBalance,
      notes || '',
      getCurrentTimestamp()
    ]);
  } finally {
    lock.releaseLock();
  }
}

function paymentReturnDetails_(payData, amount, availableExtra, oldMethod, paymentMethod) {
  const rawAmount = payData.return_amount;
  const returnAmount = rawAmount === undefined || rawAmount === null || String(rawAmount).trim() === ''
    ? 0 : Number(rawAmount);
  if (!Number.isFinite(returnAmount) || returnAmount < 0) {
    return { success: false, message: 'Return amount must be zero or greater' };
  }
  const roundedAmount = Math.round(returnAmount * 100) / 100;
  if (roundedAmount > Math.round(availableExtra * 100) / 100 + 0.001) {
    return { success: false, message: 'Return amount cannot exceed the overpayment (' + availableExtra.toFixed(2) + ')' };
  }
  if (!roundedAmount) return { success: true, data: { amount: 0, reason: '', method: '' } };
  if (String(paymentMethod || payData.method || '').trim().toLowerCase() === 'advance') {
    return { success: false, message: 'Advance payments cannot include a cash return' };
  }
  const rawMethod = String(payData.return_method || '').trim();
  const method = methodOf_(rawMethod) || (oldMethod && rawMethod.toLowerCase() === String(oldMethod).trim().toLowerCase() ? String(oldMethod).trim() : '');
  if (!method || method === 'Advance') return { success: false, message: 'Pick a valid return payment method' };
  const reason = String(payData.return_reason || '').trim().replace(/^[=+@]/, '').slice(0, 500);
  if (!reason) return { success: false, message: 'Enter a reason for the return' };
  return { success: true, data: { amount: roundedAmount, reason, method } };
}

function deletePaymentLedgerEntries_(paymentId) {
  const types = new Set(['payment_in', 'payment_out', 'payment_refund_out', 'payment_refund_in']);
  const ledgerData = getSheetData(SHEETS.LEDGER), ledgerSheet = getSheet(SHEETS.LEDGER);
  ledgerData.map((row, i) => ({ row, sheetRow: i + 2 }))
    .filter(x => types.has(x.row[LEDGER_COLS.TYPE]) && x.row[LEDGER_COLS.REFERENCE_ID] == parseInt(paymentId))
    .sort((a, b) => b.sheetRow - a.sheetRow)
    .forEach(x => ledgerSheet.deleteRow(x.sheetRow));
  const remaining = getSheetData(SHEETS.LEDGER);
  let balance = 0;
  const balances = remaining.map(row => {
    balance += (parseFloat(row[LEDGER_COLS.DEBIT]) || 0) - (parseFloat(row[LEDGER_COLS.CREDIT]) || 0);
    return [balance];
  });
  if (balances.length) ledgerSheet.getRange(2, LEDGER_COLS.BALANCE + 1, balances.length, 1).setValues(balances);
}

function writePaymentLedgerEntries_(paymentRow, partyName, note) {
  const customer = paymentRow[PAYMENT_COLS.TYPE] === 'customer';
  const id = parseInt(paymentRow[PAYMENT_COLS.ID]), ref = paymentRow[PAYMENT_COLS.REFERENCE_NUMBER];
  const amount = parseFloat(paymentRow[PAYMENT_COLS.AMOUNT]) || 0;
  if (!isAdv_(paymentRow)) {
    createLedgerEntry(customer ? 'payment_in' : 'payment_out', id, ref, partyName,
      customer ? 0 : amount, customer ? amount : 0, note);
  }
  const returned = parseFloat(paymentRow[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
  if (returned > 0) {
    const reason = String(paymentRow[PAYMENT_COLS.RETURN_REASON] || '').trim();
    const method = String(paymentRow[PAYMENT_COLS.RETURN_METHOD] || '').trim();
    createLedgerEntry(customer ? 'payment_refund_out' : 'payment_refund_in', id, ref, partyName,
      customer ? returned : 0, customer ? 0 : returned,
      'Overpayment return via ' + method + ': ' + reason);
  }
}

function updateInvoiceDueAmount(invoiceId) {
  const result = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(invoiceId));
  if (!result) return;
  const payments = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(invoiceId))
    .filter(p => p.data[PAYMENT_COLS.TYPE] === 'customer');
  const totalPaid = payments.reduce((sum, p) => sum + (parseFloat(p.data[PAYMENT_COLS.AMOUNT]) || 0), 0);
  const totalAmount = parseFloat(result.data[INV_COLS.TOTAL_AMOUNT]) || 0;
  const due = totalAmount - totalPaid;
  const sheet = getSheet(SHEETS.INVOICES);
  const row = result.data.slice();
  while (row.length < 20) row.push('');
  row[INV_COLS.PAID_AMOUNT] = Math.min(totalPaid, totalAmount); // extra = advance
  row[INV_COLS.DUE_AMOUNT] = Math.max(0, due);
  row[INV_COLS.STATUS] = due <= 0 ? 'paid' : (totalPaid > 0 ? 'partial' : 'pending');
  sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
}

function overdueInvoiceDeadline_(invoiceRow, today) {
  const dueDate = dateOnly_(invoiceRow[INV_COLS.DUE_DATE]);
  if (dueDate) return dueDate < today ? dueDate : '';
  const invoiceDate = dateOnly_(invoiceRow[INV_COLS.DATE]);
  if (!invoiceDate) return '';
  const deadline = new Date(Date.parse(invoiceDate + 'T00:00:00Z') + 30 * 24 * 60 * 60 * 1000).toISOString().slice(0, 10);
  return deadline < today ? deadline : '';
}

function removeAutoOverpaymentAllocations_(paymentId) {
  const sheet = getSheet(SHEETS.PAYMENTS);
  const allocations = getSheetData(SHEETS.PAYMENTS).map((row, i) => ({
    row,
    sheetRow: i + 2,
    sourceId: autoOverpaymentSourceId_(row)
  })).filter(x => x.sourceId === parseInt(paymentId));
  const invoiceIds = new Set(allocations.map(x => String(x.row[PAYMENT_COLS.REFERENCE_ID])));
  allocations.sort((a, b) => b.sheetRow - a.sheetRow).forEach(x => sheet.deleteRow(x.sheetRow));
  invoiceIds.forEach(invoiceId => updateInvoiceDueAmount(invoiceId));
}

function syncAutoOverpaymentInvoiceStatuses_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const paymentRows = getSheetData(SHEETS.PAYMENTS);
    const invoiceIds = new Set(), allocatedSources = new Set();
    paymentRows.forEach(row => {
      if (!isAutoOverpaymentAllocation_(row)) return;
      invoiceIds.add(String(row[PAYMENT_COLS.REFERENCE_ID]));
      allocatedSources.add(autoOverpaymentSourceId_(row));
    });
    invoiceIds.forEach(invoiceId => updateInvoiceDueAmount(invoiceId));

    const invoices = getSheetData(SHEETS.INVOICES);
    const invoiceById = new Map(invoices.map(row => [String(row[INV_COLS.ID]), row]));
    const paymentsByInvoice = new Map();
    paymentRows.forEach(row => {
      if (row[PAYMENT_COLS.TYPE] !== 'customer') return;
      const key = String(row[PAYMENT_COLS.REFERENCE_ID]);
      if (!paymentsByInvoice.has(key)) paymentsByInvoice.set(key, []);
      paymentsByInvoice.get(key).push(row);
    });

    let changed = false;
    for (const [invoiceId, entries] of paymentsByInvoice) {
      const invoice = invoiceById.get(invoiceId);
      if (!invoice) continue;
      const total = parseFloat(invoice[INV_COLS.TOTAL_AMOUNT]) || 0;
      if (total <= 0) continue;
      let paidBefore = 0;
      for (const payment of entries) {
        const amount = parseFloat(payment[PAYMENT_COLS.AMOUNT]) || 0;
        const beforeExtra = Math.max(0, paidBefore - total);
        paidBefore += amount;
        const afterExtra = Math.max(0, paidBefore - total);
        if (isAdv_(payment) || isAutoOverpaymentAllocation_(payment)) continue;
        const sourceId = parseInt(payment[PAYMENT_COLS.ID]);
        if (!sourceId || allocatedSources.has(sourceId)) continue;
        const earnedExtra = Math.max(0, Math.round((afterExtra - beforeExtra) * 100) / 100);
        const available = Math.max(0, earnedExtra - (parseFloat(payment[PAYMENT_COLS.RETURN_AMOUNT]) || 0));
        if (!available) continue;
        const applied = applyCustomerOverpaymentToOverdue_(
          payment, invoice[INV_COLS.CUSTOMER_ID], invoiceId, available
        );
        if (applied > 0) {
          allocatedSources.add(sourceId);
          changed = true;
        }
      }
    }
    if (changed) {
      const allPayments = getSheetData(SHEETS.PAYMENTS);
      allPayments.forEach(row => {
        if (isAutoOverpaymentAllocation_(row)) invoiceIds.add(String(row[PAYMENT_COLS.REFERENCE_ID]));
      });
      invoiceIds.forEach(invoiceId => updateInvoiceDueAmount(invoiceId));
    }
  } finally {
    lock.releaseLock();
  }
}

function applyCustomerOverpaymentToOverdue_(paymentRow, customerId, excludedInvoiceId, availableAmount) {
  let remaining = Math.round(Math.max(0, availableAmount) * 100) / 100;
  if (!remaining) return 0;
  const sourceInvoice = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(excludedInvoiceId));
  if (!sourceInvoice) return 0;
  const sourceBranch = brOf_(sourceInvoice.data[INV_COLS.BRANCH_ID]);
  const today = dateOnly_(paymentRow[PAYMENT_COLS.DATE]) || dateOnly_(new Date());
  const invoices = getSheetData(SHEETS.INVOICES).map((row, index) => ({
    row,
    sheetRow: index + 2,
    deadline: overdueInvoiceDeadline_(row, today)
  })).filter(x => x.deadline && x.row[INV_COLS.CUSTOMER_ID] == customerId &&
    String(x.row[INV_COLS.ID]) !== String(excludedInvoiceId) &&
    x.row[INV_COLS.STATUS] !== 'cancelled' &&
    brOf_(x.row[INV_COLS.BRANCH_ID]) === sourceBranch &&
    (parseFloat(x.row[INV_COLS.DUE_AMOUNT]) || 0) > 0)
    .sort((a, b) => a.deadline.localeCompare(b.deadline) || a.sheetRow - b.sheetRow);
  const sheet = getSheet(SHEETS.PAYMENTS), sourceId = paymentRow[PAYMENT_COLS.ID];
  let applied = 0;
  invoices.forEach(x => {
    if (remaining <= 0) return;
    const due = Math.round((parseFloat(x.row[INV_COLS.DUE_AMOUNT]) || 0) * 100) / 100;
    const amount = Math.min(remaining, due);
    if (amount <= 0) return;
    const id = getNextId(SHEETS.PAYMENTS);
    sheet.appendRow([
      id, 'customer', parseInt(x.row[INV_COLS.ID]), x.row[INV_COLS.INV_NUMBER],
      amount, 'Advance', paymentRow[PAYMENT_COLS.DATE], autoOverpaymentMarker_(sourceId),
      paymentRow[PAYMENT_COLS.CREATED_BY], getCurrentTimestamp(), 0, '', ''
    ]);
    updateInvoiceDueAmount(x.row[INV_COLS.ID]);
    remaining = Math.round((remaining - amount) * 100) / 100;
    applied += amount;
  });
  return applied;
}

function updatePODueAmount(poId) {
  const result = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(poId));
  if (!result) return;
  const payments = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(poId))
    .filter(p => p.data[PAYMENT_COLS.TYPE] === 'supplier');
  const totalPaid = payments.reduce((sum, p) => sum + (parseFloat(p.data[PAYMENT_COLS.AMOUNT]) || 0), 0);
  const totalAmount = parseFloat(result.data[PO_COLS.TOTAL_AMOUNT]) || 0;
  const due = totalAmount - totalPaid;
  const sheet = getSheet(SHEETS.PURCHASE_ORDERS);
  const row = result.data.slice();
  row[PO_COLS.PAID_AMOUNT] = Math.min(totalPaid, totalAmount);
  row[PO_COLS.DUE_AMOUNT] = Math.max(0, due);
  sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
}

function customerCreditTotal_(dateFrom, dateTo) {
  const from = dateFrom ? dateOnly_(dateFrom) : '', to = dateTo ? dateOnly_(dateTo) : '';
  return getSheetData(SHEETS.CUSTOMER_CREDITS)
    .filter(row => inBr_(row[CUSTOMER_CREDIT_COLS.BRANCH_ID]))
    .filter(row => {
      const date = dateOnly_(row[CUSTOMER_CREDIT_COLS.DATE]);
      return !!date && (!from || date >= from) && (!to || date <= to);
    })
    .reduce((sum, row) => sum + (parseFloat(row[CUSTOMER_CREDIT_COLS.AMOUNT]) || 0), 0);
}

function addCustomerCredit_(creditData, _u, _r) {
  try {
    const invoiceId = parseInt(creditData.invoice_id), amount = Number(creditData.amount);
    if (!invoiceId || !Number.isFinite(amount) || amount <= 0) {
      return { success: false, message: 'Invoice and a credit amount greater than 0 are required' };
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const invoice = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, invoiceId);
      if (!invoice) return { success: false, message: 'Invoice not found' };
      if (!inBr_(invoice.data[INV_COLS.BRANCH_ID])) return deny_();
      if (invoice.data[INV_COLS.STATUS] === 'cancelled' || (invoice.data[INV_COLS.INV_TYPE] || 'invoice') !== 'invoice') {
        return { success: false, message: 'Credit can only be approved for an active customer invoice' };
      }
      const due = Math.round((parseFloat(invoice.data[INV_COLS.DUE_AMOUNT]) || 0) * 100) / 100;
      const alreadyApproved = getSheetData(SHEETS.CUSTOMER_CREDITS)
        .filter(row => String(row[CUSTOMER_CREDIT_COLS.INVOICE_ID]) === String(invoiceId))
        .reduce((sum, row) => sum + (parseFloat(row[CUSTOMER_CREDIT_COLS.AMOUNT]) || 0), 0);
      const available = Math.max(0, Math.round((due - alreadyApproved) * 100) / 100);
      if (amount > available + 0.001) {
        return { success: false, message: 'Credit approval cannot exceed the remaining unapproved invoice due (' + available.toFixed(2) + ')' };
      }
      const id = getNextId(SHEETS.CUSTOMER_CREDITS);
      const date = dateOnly_(creditData.date) || dateOnly_(new Date());
      const notes = String(creditData.notes || '').trim().replace(/^[=+@]/, '').slice(0, 500);
      getSheet(SHEETS.CUSTOMER_CREDITS).appendRow([
        id, invoiceId, invoice.data[INV_COLS.CUSTOMER_ID], Math.round(amount * 100) / 100,
        date, notes, CTX.id, getCurrentTimestamp(), brOf_(invoice.data[INV_COLS.BRANCH_ID])
      ]);
      logActivity(CTX.id, 'CREATE', 'Customer_Credits', id);
      return { success: true, message: 'Customer credit approved. Invoice remains unpaid until payment is recorded.' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to approve customer credit' };
  }
}

function getProductNameById(id) {
  const result = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, parseInt(id));
  return result ? result.data[PROD_COLS.NAME] : 'Unknown';
}

function getCustomerNameById(id) {
  const result = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(id));
  return result ? result.data[CUST_COLS.NAME] : 'Unknown';
}

function getSupplierNameById(id) {
  const result = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(id));
  return result ? result.data[SUP_COLS.NAME] : 'Unknown';
}

// ==================== IMAGE UPLOAD ====================

function getOrCreateAssetsFolder() {
  const it = DriveApp.getFoldersByName('ASSETS');
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder('ASSETS');
}

function uploadProductImage_(base64Data, fileName, mimeType) {
  try {
    if (!base64Data || !fileName) return { success: false, message: 'No file data' };
    const folder = getOrCreateAssetsFolder();
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'image/jpeg', fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { success: true, fileId: file.getId() };
  } catch (error) {
    console.error('uploadProductImage error:', error);
    return { success: false, message: 'Upload failed' };
  }
}

function deleteProductImage_(fileId) {
  try {
    if (!fileId) return { success: true };
    DriveApp.getFileById(fileId).setTrashed(true);
    return { success: true };
  } catch (e) { return { success: true }; }
}

// ==================== AUTHENTICATION ====================

function login_(email, password) {
  try {
    if (!email || !password) {
      return { success: false, message: 'Email and password are required' };
    }

    const result = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, email.trim().toLowerCase());
    if (!result) {
      return { success: false, message: 'Invalid email or password' };
    }

    const user = result.data;

    if (user[USER_COLS.IS_ACTIVE] != 1) {
      return { success: false, message: 'Your account is inactive. Contact admin.' };
    }

    if (String(password) !== String(user[USER_COLS.PASSWORD])) {
      return { success: false, message: 'Invalid email or password' };
    }

    logActivity(user[USER_COLS.ID], 'LOGIN', 'Users', user[USER_COLS.ID]);

    CTX = ctxOf_(user[USER_COLS.ID], 0);
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put('tok_' + token, String(CTX.id), SESSION_TTL);
    return { success: true, message: 'Login successful', data: Object.assign(userPayload_(), { token }) };
  } catch (error) {
    console.error('Login error:', error);
    return { success: false, message: 'Login failed. Please try again.' };
  }
}

// ==================== USER MANAGEMENT ====================

function getUsers_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.USERS), bm = branchMap_(), rl = {};
    readRoles_().forEach(r => { rl[r.key] = r.label; });
    const users = data.map(row => ({
      id: row[USER_COLS.ID],
      name: row[USER_COLS.NAME],
      email: row[USER_COLS.EMAIL],
      role: row[USER_COLS.ROLE],
      role_label: rl[row[USER_COLS.ROLE]] || row[USER_COLS.ROLE],
      branch_id: brOf_(row[USER_COLS.BRANCH_ID]),
      branch_name: brName_(bm, row[USER_COLS.BRANCH_ID]),
      is_active: row[USER_COLS.IS_ACTIVE],
      created_at: row[USER_COLS.CREATED] instanceof Date ? row[USER_COLS.CREATED].toISOString() : row[USER_COLS.CREATED]
    }));

    return { success: true, data: users.filter(u => inBr_(u.branch_id)).reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load users' };
  }
}

function addUser_(userData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { name, email, password, userRole, branch_id } = userData;
    const roleKey = userRole || 'user';
    if (!readRoles_().some(r => r.key === roleKey)) return { success: false, message: 'Pick a valid role' };
    if (roleKey === 'admin' && !CTX.isAdmin) return deny_();
    if (!name || !email || !password) {
      return { success: false, message: 'Name, Email, and Password are required' };
    }
    if (!isValidEmail_(email)) {
      return { success: false, message: 'A valid email address is required for Sheet access' };
    }
    const normalizedEmail = normalizeAccountEmail_(email);
    if (password.length < 6) {
      return { success: false, message: 'Password must be at least 6 characters' };
    }

    const existing = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, normalizedEmail);
    if (existing) return { success: false, message: 'Email already exists' };

    const sheetAccess = grantSheetAccess_(normalizedEmail);
    if (!sheetAccess.success) return sheetAccess;

    const sheet = getSheet(SHEETS.USERS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.USERS);
      sheet.appendRow([
        newId,
        name.trim(),
        normalizedEmail,
        password,
        roleKey,
        1,
        getCurrentTimestamp(),
        '',
        wBr_(branch_id)
      ]);
      logActivity(userId, 'CREATE', 'Users', newId);
      // welcome email
      try {
        const welcomeHtml = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
          '<div style="background:#001f3f;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Welcome!</h1></div>' +
          '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
          '<p style="font-size:14px;color:#333">Hi <strong>' + sanitizeHtml(name.trim()) + '</strong>,</p>' +
          '<p style="font-size:14px;color:#555">Your account has been created. Here are your login credentials:</p>' +
          '<div style="background:#f5f5f5;padding:15px;border-radius:3px;margin:15px 0;border-left:3px solid #001f3f">' +
          '<p style="margin:4px 0"><strong>Email:</strong> ' + sanitizeHtml(normalizedEmail) + '</p>' +
          '<p style="margin:4px 0"><strong>Password:</strong> ' + sanitizeHtml(password) + '</p>' +
          '<p style="margin:4px 0"><strong>Role:</strong> ' + sanitizeHtml(roleKey) + '</p></div>' +
          '<p style="font-size:13px;color:#888">Please change your password after first login.</p></div></div>';
        MailApp.sendEmail({ to: normalizedEmail, subject: 'Your Account Has Been Created', htmlBody: welcomeHtml });
      } catch(e) { /* email fail shouldn't block user creation */ }
      return { success: true, message: 'User added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add user' };
  }
}

function updateUser_(userData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, name, email, password, userRole, is_active, branch_id } = userData;
    if (!name || !email) return { success: false, message: 'Name and Email are required' };
    if (!isValidEmail_(email)) return { success: false, message: 'A valid email address is required for Sheet access' };
    const normalizedEmail = normalizeAccountEmail_(email);

    const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'User not found' };

    const emailCheck = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, normalizedEmail);
    if (emailCheck && emailCheck.data[USER_COLS.ID] != parseInt(id)) {
      return { success: false, message: 'Email already exists' };
    }

    const roleKey = userRole || 'user', oldRole = String(result.data[USER_COLS.ROLE] || 'user'), self = parseInt(id) === CTX.id;
    if (!readRoles_().some(r => r.key === roleKey)) return { success: false, message: 'Pick a valid role' };
    if ((roleKey === 'admin' || oldRole === 'admin') && !CTX.isAdmin) return deny_();
    if (!inBr_(result.data[USER_COLS.BRANCH_ID])) return deny_();
    if (self && (roleKey !== oldRole || parseInt(is_active) !== 1)) return { success: false, message: 'You cannot change your own role or deactivate yourself' };

    const oldEmail = normalizeAccountEmail_(result.data[USER_COLS.EMAIL]);
    if (oldEmail !== normalizedEmail) {
      const sheetAccess = grantSheetAccess_(normalizedEmail);
      if (!sheetAccess.success) return sheetAccess;
    }

    const sheet = getSheet(SHEETS.USERS);
    const row = result.data.slice();
    while (row.length <= USER_COLS.BRANCH_ID) row.push('');
    row[USER_COLS.NAME] = name.trim();
    row[USER_COLS.EMAIL] = normalizedEmail;
    row[USER_COLS.ROLE] = roleKey;
    row[USER_COLS.IS_ACTIVE] = parseInt(is_active);
    row[USER_COLS.BRANCH_ID] = branch_id ? wBr_(branch_id) : brOf_(row[USER_COLS.BRANCH_ID]);
    if (password && password.length >= 6) {
      row[USER_COLS.PASSWORD] = password;
    }
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    if (oldEmail !== normalizedEmail) {
      revokeSheetAccess_(oldEmail);
    }

    logActivity(userId, 'UPDATE', 'Users', parseInt(id));
    return { success: true, message: 'User updated successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to update user' };
  }
}

function deleteUser_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    if (parseInt(id) === parseInt(userId)) {
      return { success: false, message: 'You cannot delete your own account' };
    }

    const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'User not found' };
    if ((String(result.data[USER_COLS.ROLE]) === 'admin' && !CTX.isAdmin) || !inBr_(result.data[USER_COLS.BRANCH_ID])) return deny_();
    const accountEmail = normalizeAccountEmail_(result.data[USER_COLS.EMAIL]);

    const sheet = getSheet(SHEETS.USERS);
    sheet.deleteRow(result.row);
    revokeSheetAccess_(accountEmail);

    logActivity(userId, 'DELETE', 'Users', parseInt(id));
    return { success: true, message: 'User deleted successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to delete user' };
  }
}

// ==================== OWN PROFILE ====================

function getProfile_(_u) { const userId = CTX.id;
  try {
    const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(userId));
    if (!result) return { success: false, message: 'User not found' };

    const user = result.data;
    return {
      success: true,
      data: {
        id: user[USER_COLS.ID],
        name: user[USER_COLS.NAME],
        email: user[USER_COLS.EMAIL],
        role: user[USER_COLS.ROLE],
        created_at: user[USER_COLS.CREATED] instanceof Date ? user[USER_COLS.CREATED].toISOString() : user[USER_COLS.CREATED]
      }
    };
  } catch (error) {
    return { success: false, message: 'Failed to load profile' };
  }
}

function updateProfile_(profileData, _u) { const userId = CTX.id;
  try {
    const { name, email } = profileData;
    if (!name || !email) return { success: false, message: 'Name and Email are required' };
    if (!isValidEmail_(email)) return { success: false, message: 'A valid email address is required for Sheet access' };
    const normalizedEmail = normalizeAccountEmail_(email);

    const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(userId));
    if (!result) return { success: false, message: 'User not found' };

    const emailCheck = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, normalizedEmail);
    if (emailCheck && emailCheck.data[USER_COLS.ID] != parseInt(userId)) {
      return { success: false, message: 'Email already exists' };
    }

    const oldEmail = normalizeAccountEmail_(result.data[USER_COLS.EMAIL]);
    if (oldEmail !== normalizedEmail) {
      const sheetAccess = grantSheetAccess_(normalizedEmail);
      if (!sheetAccess.success) return sheetAccess;
    }

    const sheet = getSheet(SHEETS.USERS);
    const row = result.data.slice();
    row[USER_COLS.NAME] = name.trim();
    row[USER_COLS.EMAIL] = normalizedEmail;
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
    if (oldEmail !== normalizedEmail) revokeSheetAccess_(oldEmail);

    logActivity(userId, 'UPDATE', 'Users', parseInt(userId));
    return {
      success: true,
      message: 'Profile updated successfully',
      data: { name: name.trim(), email: normalizedEmail }
    };
  } catch (error) {
    return { success: false, message: 'Failed to update profile' };
  }
}

function changePassword_(_u, currentPassword, newPassword) { const userId = CTX.id;
  try {
    if (!newPassword || newPassword.length < 6) {
      return { success: false, message: 'New password must be at least 6 characters' };
    }

    const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(userId));
    if (!result) return { success: false, message: 'User not found' };

    if (currentPassword !== result.data[USER_COLS.PASSWORD]) {
      return { success: false, message: 'Current password is incorrect' };
    }

    const sheet = getSheet(SHEETS.USERS);
    sheet.getRange(result.row, USER_COLS.PASSWORD + 1).setValue(newPassword);

    logActivity(userId, 'UPDATE', 'Users', parseInt(userId));
    return { success: true, message: 'Password changed successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to change password' };
  }
}

// ==================== FORGOT PASSWORD ====================

function sendResetOTP_(email) {
  try {
    if (!email) return { success: false, message: 'Email is required' };
    const result = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, email.trim().toLowerCase());
    if (!result) return { success: false, message: 'No account found with this email' };
    if (result.data[USER_COLS.IS_ACTIVE] != 1) return { success: false, message: 'Account is inactive. Contact admin.' };

    const otp = String(Math.floor(100000 + Math.random() * 900000));
    const otpData = otp + '|' + Date.now();

    // save otp to sheet
    const sheet = getSheet(SHEETS.USERS);
    sheet.getRange(result.row, USER_COLS.RESET_OTP + 1).setValue(otpData);

    // send email
    const userName = result.data[USER_COLS.NAME];
    const emailHtml = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto">' +
      '<div style="background:#001f3f;padding:25px;text-align:center;border-radius:4px 4px 0 0">' +
      '<h1 style="color:white;margin:0;font-size:22px">' + sanitizeHtml(appName_()) + '</h1>' +
      '<p style="color:rgba(255,255,255,0.8);margin:5px 0 0;font-size:13px">Password Reset</p></div>' +
      '<div style="background:white;padding:30px;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="color:#333;font-size:15px;margin:0 0 10px">Hi <strong>' + sanitizeHtml(userName) + '</strong>,</p>' +
      '<p style="color:#555;font-size:14px;margin:0 0 25px">Use the code below to reset your password. This code expires in <strong>10 minutes</strong>.</p>' +
      '<div style="background:#f5f7fa;border:2px dashed #001f3f;border-radius:8px;padding:20px;text-align:center;margin:0 0 25px">' +
      '<div style="font-size:36px;font-weight:700;letter-spacing:8px;color:#001f3f">' + otp + '</div></div>' +
      '<p style="color:#999;font-size:12px;margin:0">If you didn\'t request this, ignore this email.</p></div>' +
      '<div style="text-align:center;padding:15px;color:#999;font-size:11px">' +
      '<p style="margin:0">' + sanitizeHtml(appName_()) + '</p></div></div>';

    MailApp.sendEmail({
      to: email.trim().toLowerCase(),
      subject: 'Password Reset OTP - ' + appName_(),
      htmlBody: emailHtml
    });

    logActivity(result.data[USER_COLS.ID], 'OTP_SENT', 'Users', result.data[USER_COLS.ID]);
    return { success: true, message: 'OTP sent to your email' };
  } catch (error) {
    console.error('sendResetOTP error:', error);
    return { success: false, message: 'Failed to send OTP. Try again.' };
  }
}

function verifyResetOTP_(email, otp) {
  try {
    if (!email || !otp) return { success: false, message: 'Email and OTP are required' };
    const result = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, email.trim().toLowerCase());
    if (!result) return { success: false, message: 'Invalid request' };

    const stored = String(result.data[USER_COLS.RESET_OTP] || '');
    if (!stored) return { success: false, message: 'No OTP found. Request a new one.' };

    const parts = stored.split('|');
    if (parts.length < 2) return { success: false, message: 'Invalid OTP data. Request a new one.' };

    // 10 min expiry
    if (Date.now() - parseInt(parts[1]) > 10 * 60 * 1000) {
      getSheet(SHEETS.USERS).getRange(result.row, USER_COLS.RESET_OTP + 1).setValue('');
      return { success: false, message: 'OTP expired. Request a new one.' };
    }

    if (String(otp).trim() !== parts[0]) return { success: false, message: 'Invalid OTP code' };

    return { success: true, message: 'OTP verified' };
  } catch (error) {
    console.error('verifyResetOTP error:', error);
    return { success: false, message: 'Verification failed' };
  }
}

function resetPassword_(email, otp, newPassword) {
  try {
    if (!email || !otp || !newPassword) return { success: false, message: 'All fields are required' };
    if (newPassword.length < 6) return { success: false, message: 'Password must be at least 6 characters' };

    const result = findRowByValue(SHEETS.USERS, USER_COLS.EMAIL, email.trim().toLowerCase());
    if (!result) return { success: false, message: 'Invalid request' };

    const stored = String(result.data[USER_COLS.RESET_OTP] || '');
    if (!stored) return { success: false, message: 'No OTP found. Request a new one.' };

    const parts = stored.split('|');
    if (parts.length < 2) return { success: false, message: 'Invalid OTP data' };

    // 10 min expiry
    if (Date.now() - parseInt(parts[1]) > 10 * 60 * 1000) {
      getSheet(SHEETS.USERS).getRange(result.row, USER_COLS.RESET_OTP + 1).setValue('');
      return { success: false, message: 'OTP expired. Request a new one.' };
    }

    if (String(otp).trim() !== parts[0]) return { success: false, message: 'Invalid OTP code' };

    // reset pwd + clear otp
    const sheet = getSheet(SHEETS.USERS);
    sheet.getRange(result.row, USER_COLS.PASSWORD + 1).setValue(newPassword);
    sheet.getRange(result.row, USER_COLS.RESET_OTP + 1).setValue('');

    logActivity(result.data[USER_COLS.ID], 'PASSWORD_RESET', 'Users', result.data[USER_COLS.ID]);
    return { success: true, message: 'Password reset successfully. You can now login.' };
  } catch (error) {
    console.error('resetPassword error:', error);
    return { success: false, message: 'Failed to reset password' };
  }
}

// ==================== CATEGORIES CRUD ====================

function getCategories_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    ensureServiceCategory_();
    const data = getSheetData(SHEETS.CATEGORIES);
    const categories = data.map(row => ({
      id: row[CAT_COLS.ID],
      name: row[CAT_COLS.NAME],
      description: row[CAT_COLS.DESCRIPTION],
      is_active: row[CAT_COLS.IS_ACTIVE],
      created_at: row[CAT_COLS.CREATED] instanceof Date ? row[CAT_COLS.CREATED].toISOString() : row[CAT_COLS.CREATED]
    }));

    return { success: true, data: categories.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load categories' };
  }
}

function addCategory_(catData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { name, description } = catData;
    if (!name) return { success: false, message: 'Category name is required' };
    if (String(name).trim().toLowerCase() === SERVICE_CATEGORY_NAME_) return { success: false, message: 'Service is a built-in category and cannot be changed' };

    const existing = findRowByValue(SHEETS.CATEGORIES, CAT_COLS.NAME, name.trim());
    if (existing) return { success: false, message: 'Category name already exists' };

    const sheet = getSheet(SHEETS.CATEGORIES);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.CATEGORIES);
      sheet.appendRow([
        newId,
        name.trim(),
        description || '',
        1,
        getCurrentTimestamp()
      ]);
      logActivity(userId, 'CREATE', 'Categories', newId);
      return { success: true, message: 'Category added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add category' };
  }
}

function updateCategory_(catData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, name, description, is_active } = catData;
    if (!name) return { success: false, message: 'Category name is required' };

    const result = findRowByValue(SHEETS.CATEGORIES, CAT_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Category not found' };
    if (String(result.data[CAT_COLS.NAME] || '').trim().toLowerCase() === SERVICE_CATEGORY_NAME_ ||
        String(name).trim().toLowerCase() === SERVICE_CATEGORY_NAME_) {
      return { success: false, message: 'Service is a built-in category and cannot be changed' };
    }

    const nameCheck = findRowByValue(SHEETS.CATEGORIES, CAT_COLS.NAME, name.trim());
    if (nameCheck && nameCheck.data[CAT_COLS.ID] != parseInt(id)) {
      return { success: false, message: 'Category name already exists' };
    }

    const sheet = getSheet(SHEETS.CATEGORIES);
    const row = result.data.slice();
    row[CAT_COLS.NAME] = name.trim();
    row[CAT_COLS.DESCRIPTION] = description || '';
    row[CAT_COLS.IS_ACTIVE] = parseInt(is_active);
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    logActivity(userId, 'UPDATE', 'Categories', parseInt(id));
    return { success: true, message: 'Category updated successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to update category' };
  }
}

function deleteCategory_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.CATEGORIES, CAT_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Category not found' };
    if (String(result.data[CAT_COLS.NAME] || '').trim().toLowerCase() === SERVICE_CATEGORY_NAME_) {
      return { success: false, message: 'Service is a built-in category and cannot be deleted' };
    }

    const prods = getSheetData(SHEETS.PRODUCTS);
    if (prods.some(r => r[PROD_COLS.CATEGORY_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: category is used by products' };

    const sheet = getSheet(SHEETS.CATEGORIES);
    sheet.deleteRow(result.row);

    logActivity(userId, 'DELETE', 'Categories', parseInt(id));
    return { success: true, message: 'Category deleted successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to delete category' };
  }
}

// ==================== SUPPLIERS CRUD ====================

function getSuppliers_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.SUPPLIERS), cn = {};
    getSheetData(SHEETS.CUSTOMERS).forEach(r => { cn[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
    const suppliers = data.map(row => ({
      id: row[SUP_COLS.ID],
      name: row[SUP_COLS.NAME],
      phone: row[SUP_COLS.PHONE],
      email: row[SUP_COLS.EMAIL],
      address: row[SUP_COLS.ADDRESS],
      opening_balance: row[SUP_COLS.OPENING_BALANCE],
      is_active: row[SUP_COLS.IS_ACTIVE],
      created_at: row[SUP_COLS.CREATED] instanceof Date ? row[SUP_COLS.CREATED].toISOString() : row[SUP_COLS.CREATED],
      state: row[SUP_COLS.STATE] || '',
      customer_id: row[SUP_COLS.CUSTOMER_ID] || '',
      customer_name: cn[row[SUP_COLS.CUSTOMER_ID]] || ''
    }));

    return { success: true, data: suppliers.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load suppliers' };
  }
}

function addSupplier_(supData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { name, phone, email, address, opening_balance, state } = supData;
    if (!name) return { success: false, message: 'Supplier name is required' };

    const sheet = getSheet(SHEETS.SUPPLIERS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.SUPPLIERS);
      sheet.appendRow([
        newId,
        name.trim(),
        phone || '',
        email ? email.trim() : '',
        address || '',
        parseFloat(opening_balance) || 0,
        1,
        getCurrentTimestamp(),
        state || ''
      ]);
      logActivity(userId, 'CREATE', 'Suppliers', newId);
      return { success: true, message: 'Supplier added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add supplier' };
  }
}

function updateSupplier_(supData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, name, phone, email, address, opening_balance, is_active, state } = supData;
    if (!name) return { success: false, message: 'Supplier name is required' };

    const result = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Supplier not found' };

    const sheet = getSheet(SHEETS.SUPPLIERS);
    const row = result.data.slice();
    while (row.length < 9) row.push('');
    row[SUP_COLS.NAME] = name.trim();
    row[SUP_COLS.PHONE] = phone || '';
    row[SUP_COLS.EMAIL] = email ? email.trim() : '';
    row[SUP_COLS.ADDRESS] = address || '';
    row[SUP_COLS.OPENING_BALANCE] = parseFloat(opening_balance) || 0;
    row[SUP_COLS.IS_ACTIVE] = parseInt(is_active);
    row[SUP_COLS.STATE] = state || '';
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
    if (parseInt(row[SUP_COLS.CUSTOMER_ID])) syncParty_(SHEETS.CUSTOMERS, CUST_COLS, row[SUP_COLS.CUSTOMER_ID], row); // keep linked customer in step

    logActivity(userId, 'UPDATE', 'Suppliers', parseInt(id));
    return { success: true, message: 'Supplier updated successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to update supplier' };
  }
}

function deleteSupplier_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const prods = getSheetData(SHEETS.PRODUCTS);
    if (prods.some(r => r[PROD_COLS.SUPPLIER_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: supplier is linked to products' };
    const pos = getSheetData(SHEETS.PURCHASE_ORDERS);
    if (pos.some(r => r[PO_COLS.SUPPLIER_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: supplier has purchase orders' };

    const result = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Supplier not found' };
    if (parseInt(result.data[SUP_COLS.CUSTOMER_ID])) setCell_(SHEETS.CUSTOMERS, CUST_COLS.ID, result.data[SUP_COLS.CUSTOMER_ID], CUST_COLS.SUPPLIER_ID, '');

    const sheet = getSheet(SHEETS.SUPPLIERS);
    sheet.deleteRow(result.row);

    logActivity(userId, 'DELETE', 'Suppliers', parseInt(id));
    return { success: true, message: 'Supplier deleted successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to delete supplier' };
  }
}

// ==================== PRODUCTS CRUD ====================

function getProducts_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.PRODUCTS);
    const categories = getSheetData(SHEETS.CATEGORIES);
    const suppliers = getSheetData(SHEETS.SUPPLIERS);

    const catMap = {};
    categories.forEach(r => { catMap[r[CAT_COLS.ID]] = r[CAT_COLS.NAME]; });
    const supMap = {};
    suppliers.forEach(r => { supMap[r[SUP_COLS.ID]] = r[SUP_COLS.NAME]; });

    const bs = bsRead_(), bm = CTX && CTX.all ? branchMap_() : null;
    const products = data.filter(row => row[PROD_COLS.ID] !== '').map(row => {
      const factor = parseFloat(row[PROD_COLS.UNIT_FACTOR]) || 0, second = String(row[PROD_COLS.SECOND_UNIT] || '').trim();
      const product = {
        id: row[PROD_COLS.ID],
        name: row[PROD_COLS.NAME],
        category_id: row[PROD_COLS.CATEGORY_ID],
        category_name: catMap[row[PROD_COLS.CATEGORY_ID]] || 'N/A',
        supplier_id: row[PROD_COLS.SUPPLIER_ID],
        supplier_name: supMap[row[PROD_COLS.SUPPLIER_ID]] || 'N/A',
        sku: row[PROD_COLS.SKU],
        sale_price: row[PROD_COLS.SALE_PRICE],
        stock_qty: viewQty_(bs, row),
        total_stock: parseFloat(row[PROD_COLS.STOCK_QTY]) || 0,
        reorder_level: row[PROD_COLS.REORDER_LEVEL],
        unit: row[PROD_COLS.UNIT],
        is_active: row[PROD_COLS.IS_ACTIVE],
        created_at: row[PROD_COLS.CREATED] instanceof Date ? row[PROD_COLS.CREATED].toISOString() : row[PROD_COLS.CREATED],
        description: row[PROD_COLS.DESCRIPTION] || '',
        image: row[PROD_COLS.IMAGE] || '',
        brand: row[PROD_COLS.BRAND] || '',
        hsn_code: row[PROD_COLS.HSN_CODE] || '',
        tax_rate: row[PROD_COLS.TAX_RATE] || 0,
        discount_pct: row[PROD_COLS.DISCOUNT_PCT] || 0,
        min_sale_price: row[PROD_COLS.MIN_SALE_PRICE] || 0,
        expiry_date: dateOnly_(row[PROD_COLS.EXPIRY_DATE]),
        location: row[PROD_COLS.LOCATION] || '',
        weight: row[PROD_COLS.WEIGHT] || '',
        second_unit: second && factor > 0 ? second : '',
        unit_factor: second && factor > 0 ? factor : '',
        second_price: second && factor > 0 ? (parseFloat(row[PROD_COLS.SECOND_PRICE]) || (parseFloat(row[PROD_COLS.SALE_PRICE]) || 0) * factor) : ''
      };
      if (bm) { product.branch_stock = {}; Object.keys(bm).forEach(b => { product.branch_stock[b] = branchQty_(bs, row[PROD_COLS.ID], b); }); }
      if (can_('cost', 'v')) product.purchase_price = row[PROD_COLS.PURCHASE_PRICE];
      return product;
    });

    return { success: true, data: products.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load products' };
  }
}

function addProduct_(prodData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { name, category_id, supplier_id, sku, purchase_price, sale_price, stock_qty, reorder_level, unit, description, image, brand, hsn_code, tax_rate, discount_pct, min_sale_price, expiry_date, location, weight, branch_id } = prodData;
    if (!name) return { success: false, message: 'Product name is required' };
    const su = secondUnitOf_(prodData);
    if (su.error) return { success: false, message: su.error };

    if (sku) {
      const existing = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.SKU, sku.trim());
      if (existing) return { success: false, message: 'SKU already exists' };
    }

    const sheet = getSheet(SHEETS.PRODUCTS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.PRODUCTS);
      sheet.appendRow([
        newId,
        name.trim(),
        parseInt(category_id) || '',
        parseInt(supplier_id) || '',
        sku ? sku.trim() : '',
        parseFloat(purchase_price) || 0,
        parseFloat(sale_price) || 0,
        0,
        parseFloat(reorder_level) || 0,
        unit || 'pcs',
        1,
        getCurrentTimestamp(),
        description || '',
        image || '',
        brand ? brand.trim() : '',
        hsn_code || '',
        parseFloat(tax_rate) || 0,
        parseFloat(discount_pct) || 0,
        parseFloat(min_sale_price) || 0,
        expiry_date || '',
        location || '',
        weight || '',
        su.unit, su.factor, su.price
      ]);
      if (parseFloat(stock_qty) > 0) moveStock_([{ pid: newId, bid: wBr_(branch_id), qty: parseFloat(stock_qty) }]); // opening stock
      logActivity(userId, 'CREATE', 'Products', newId);
      return { success: true, message: 'Product added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add product' };
  }
}

function updateProduct_(prodData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, name, category_id, supplier_id, sku, purchase_price, sale_price, stock_qty, reorder_level, unit, is_active, description, image, brand, hsn_code, tax_rate, discount_pct, min_sale_price, expiry_date, location, weight } = prodData;
    if (!name) return { success: false, message: 'Product name is required' };
    const su = secondUnitOf_(prodData);
    if (su.error) return { success: false, message: su.error };

    const result = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Product not found' };

    if (sku) {
      const skuCheck = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.SKU, sku.trim());
      if (skuCheck && skuCheck.data[PROD_COLS.ID] != parseInt(id)) {
        return { success: false, message: 'SKU already exists' };
      }
    }

    const sheet = getSheet(SHEETS.PRODUCTS);
    const row = result.data.slice();
    while (row.length <= PROD_COLS.SECOND_PRICE) row.push('');
    row[PROD_COLS.NAME] = name.trim();
    row[PROD_COLS.CATEGORY_ID] = parseInt(category_id) || '';
    row[PROD_COLS.SUPPLIER_ID] = parseInt(supplier_id) || '';
    row[PROD_COLS.SKU] = sku ? sku.trim() : '';
    if (can_('cost', 'v')) row[PROD_COLS.PURCHASE_PRICE] = parseFloat(purchase_price) || 0; // hidden cost stays as is
    row[PROD_COLS.SALE_PRICE] = parseFloat(sale_price) || 0;
    row[PROD_COLS.REORDER_LEVEL] = parseFloat(reorder_level) || 0;
    row[PROD_COLS.UNIT] = unit || 'pcs';
    row[PROD_COLS.IS_ACTIVE] = parseInt(is_active);
    row[PROD_COLS.DESCRIPTION] = description || '';
    row[PROD_COLS.IMAGE] = image || '';
    row[PROD_COLS.BRAND] = brand ? brand.trim() : '';
    row[PROD_COLS.HSN_CODE] = hsn_code || '';
    row[PROD_COLS.TAX_RATE] = parseFloat(tax_rate) || 0;
    row[PROD_COLS.DISCOUNT_PCT] = parseFloat(discount_pct) || 0;
    row[PROD_COLS.MIN_SALE_PRICE] = parseFloat(min_sale_price) || 0;
    row[PROD_COLS.EXPIRY_DATE] = expiry_date || '';
    row[PROD_COLS.LOCATION] = location || '';
    row[PROD_COLS.WEIGHT] = weight || '';
    [row[PROD_COLS.SECOND_UNIT], row[PROD_COLS.UNIT_FACTOR], row[PROD_COLS.SECOND_PRICE]] = [su.unit, su.factor, su.price];
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    // the stock box sets the stock of the branch in view (all-branch view = read only)
    const sb = CTX.all ? CTX.br : CTX.home;
    if (sb && stock_qty !== undefined && stock_qty !== '') {
      const lock = LockService.getScriptLock(); lock.waitLock(10000);
      try {
        const bs = bsRead_(), diff = (parseFloat(stock_qty) || 0) - branchQty_(bs, id, sb);
        if (diff) moveStock_([{ pid: parseInt(id), bid: sb, qty: diff }], bs);
      } finally { lock.releaseLock(); }
    }

    logActivity(userId, 'UPDATE', 'Products', parseInt(id));
    return { success: true, message: 'Product updated successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to update product' };
  }
}

function deleteProduct_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const poItems = getSheetData(SHEETS.PO_ITEMS);
    if (poItems.some(r => r[PO_ITEM_COLS.PRODUCT_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: product is in purchase orders' };
    const invItems = getSheetData(SHEETS.INVOICE_ITEMS);
    if (invItems.some(r => r[INV_ITEM_COLS.PRODUCT_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: product is in invoices' };

    const result = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Product not found' };

    const sheet = getSheet(SHEETS.PRODUCTS);
    sheet.deleteRow(result.row);
    const bsh = getSheet(SHEETS.BRANCH_STOCK); // drop its branch stock rows
    bsRead_().vals.map((r, i) => Number(r[BS_COLS.PRODUCT_ID]) === parseInt(id) ? i : -1).filter(i => i >= 0).reverse().forEach(i => bsh.deleteRow(i + 2));

    logActivity(userId, 'DELETE', 'Products', parseInt(id));
    return { success: true, message: 'Product deleted successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to delete product' };
  }
}

// second unit (box / bag): name + how many base units + its price (default sale price x units)
function secondUnitOf_(d) {
  const unit = String(d.second_unit || '').trim();
  if (!unit) return { unit: '', factor: '', price: '' };
  const factor = parseFloat(d.unit_factor) || 0;
  if (factor <= 0) return { error: 'Enter how many ' + (d.unit || 'pcs') + ' are in one ' + unit };
  if (unit.toLowerCase() === String(d.unit || 'pcs').trim().toLowerCase()) return { error: 'The second unit must be different from the main unit' };
  return { unit, factor, price: parseFloat(d.second_price) || Math.round((parseFloat(d.sale_price) || 0) * factor * 100) / 100 };
}

// ==================== STOCK ADJUSTMENTS CRUD ====================

function getStockAdjustments_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.STOCK_ADJUSTMENTS);
    const products = getSheetData(SHEETS.PRODUCTS);
    const users = getSheetData(SHEETS.USERS);
    const prodMap = {}, userMap = {};
    products.forEach(r => { prodMap[r[PROD_COLS.ID]] = r[PROD_COLS.NAME]; });
    users.forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });

    const bm = branchMap_();
    const adjustments = data.filter(row => inBr_(row[STOCK_ADJ_COLS.BRANCH_ID])).map(row => ({
      id: row[STOCK_ADJ_COLS.ID],
      product_id: row[STOCK_ADJ_COLS.PRODUCT_ID],
      product_name: prodMap[row[STOCK_ADJ_COLS.PRODUCT_ID]] || 'Unknown',
      type: row[STOCK_ADJ_COLS.TYPE],
      qty: row[STOCK_ADJ_COLS.QTY],
      reason: row[STOCK_ADJ_COLS.REASON],
      adjusted_by: row[STOCK_ADJ_COLS.ADJUSTED_BY],
      adjusted_by_name: userMap[row[STOCK_ADJ_COLS.ADJUSTED_BY]] || 'Unknown',
      branch_id: brOf_(row[STOCK_ADJ_COLS.BRANCH_ID]),
      branch_name: brName_(bm, row[STOCK_ADJ_COLS.BRANCH_ID]),
      created_at: row[STOCK_ADJ_COLS.CREATED] instanceof Date ? row[STOCK_ADJ_COLS.CREATED].toISOString() : row[STOCK_ADJ_COLS.CREATED]
    }));

    return { success: true, data: adjustments.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load stock adjustments' };
  }
}

function addStockAdjustment_(adjData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { product_id, type, qty, reason, branch_id } = adjData;
    const bid = CTX.all ? (parseInt(branch_id) || CTX.br) : CTX.home;
    if (!bid) return { success: false, message: 'Pick the branch whose stock you are adjusting' };
    if (!product_id || !type || !qty) return { success: false, message: 'Product, type, and quantity are required' };
    if (parseFloat(qty) <= 0) return { success: false, message: 'Quantity must be greater than 0' };

    const sheet = getSheet(SHEETS.STOCK_ADJUSTMENTS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.STOCK_ADJUSTMENTS);
      sheet.appendRow([
        newId,
        parseInt(product_id),
        type,
        parseFloat(qty),
        reason || '',
        parseInt(userId),
        getCurrentTimestamp(),
        bid
      ]);
      updateProductStock(product_id, qty, type, bid);
      logActivity(userId, 'CREATE', 'Stock_Adjustments', newId);
      return { success: true, message: 'Stock adjustment added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add stock adjustment' };
  }
}

function changeProductStock_(changeData) {
  const userId = CTX.id;
  const d = changeData || {};
  const mode = d.mode;
  const bid = CTX.all ? (parseInt(d.branch_id) || CTX.br) : CTX.home;
  const targetId = Number(d.target_product_id);
  const outputQty = mode === 'convert' ? Number(d.source_qty) : Number(d.output_qty);
  if (mode !== 'convert' && mode !== 'mixture') return { success: false, message: 'Select a valid product change type' };
  if (!bid) return { success: false, message: 'Select a branch for this product change' };
  if (!Number.isInteger(targetId) || targetId <= 0) return { success: false, message: 'Select an output product' };
  if (!Number.isFinite(outputQty) || outputQty <= 0) return { success: false, message: 'Output quantity must be greater than 0' };

  const activeBranch = getSheetData(SHEETS.BRANCHES).some(r => brOf_(r[BR_COLS.ID]) === bid && r[BR_COLS.IS_ACTIVE] == 1);
  if (!activeBranch) return { success: false, message: 'Select an active branch' };

  const serviceCategories = serviceCategoryIds_();
  const productRows = getSheetData(SHEETS.PRODUCTS);
  const productMap = new Map(productRows.map(r => [Number(r[PROD_COLS.ID]), r]));
  const target = productMap.get(targetId);
  if (!target || target[PROD_COLS.IS_ACTIVE] != 1 || isServiceProductRow_(target, serviceCategories)) {
    return { success: false, message: 'Select an active stock product as the output' };
  }

  let consumed = [];
  if (mode === 'convert') {
    const sourceId = Number(d.source_product_id);
    if (!Number.isInteger(sourceId) || sourceId <= 0 || sourceId === targetId) {
      return { success: false, message: 'Select different source and output products' };
    }
    consumed = [{ product_id: sourceId, qty: outputQty, unit_factor: 1 }];
  } else {
    if (!Array.isArray(d.components)) return { success: false, message: 'Add at least two mixture components' };
    const componentTotals = new Map();
    for (const component of d.components) {
      if (!component || typeof component !== 'object') return { success: false, message: 'Each mixture component needs a product and quantity greater than 0' };
      const productId = Number(component.product_id);
      const qty = Number(component.qty);
      const price = Number(component.price);
      if (!Number.isInteger(productId) || productId <= 0 || !Number.isFinite(qty) || qty <= 0 ||
          !Number.isFinite(price) || price < 0) {
        return { success: false, message: 'Each mixture component needs a product, quantity, and cost price' };
      }
      const existing = componentTotals.get(productId) || { qty: 0, cost: 0 };
      existing.qty += qty;
      existing.cost += qty * price;
      componentTotals.set(productId, existing);
    }
    if (componentTotals.size < 2) return { success: false, message: 'A mixture needs at least two different source products' };
    if (componentTotals.has(targetId)) return { success: false, message: 'The output product cannot also be a mixture component' };
    consumed = Array.from(componentTotals, ([product_id, item]) => ({
      product_id,
      qty: item.qty,
      unit_factor: 1,
      price: item.qty > 0 ? item.cost / item.qty : 0,
      cost: item.cost
    }));
  }

  for (const component of consumed) {
    const product = productMap.get(component.product_id);
    if (!product || product[PROD_COLS.IS_ACTIVE] != 1 || isServiceProductRow_(product, serviceCategories)) {
      return { success: false, message: 'Select active stock products for all source components' };
    }
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const bs = bsRead_();
    const short = stockShort_(consumed, bid, bs);
    if (short) return { success: false, message: short };

    const firstId = getNextId(SHEETS.STOCK_ADJUSTMENTS);
    const ref = 'PC-' + String(firstId).padStart(6, '0');
    const timestamp = getCurrentTimestamp();
    const rows = consumed.map((component, index) => [
      firstId + index, component.product_id, 'deduct', component.qty,
      'Product Change ' + ref + ' - source', parseInt(userId), timestamp, bid
    ]);
    rows.push([
      firstId + rows.length, targetId, 'add', outputQty,
      'Product Change ' + ref + ' - output', parseInt(userId), timestamp, bid
    ]);

    moveStock_(consumed.map(component => ({ pid: component.product_id, bid: bid, qty: -component.qty }))
      .concat([{ pid: targetId, bid: bid, qty: outputQty }]), bs);
    const sheet = getSheet(SHEETS.STOCK_ADJUSTMENTS);
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    if (mode === 'mixture') {
      const calculatedPurchasePrice = consumed.reduce((sum, component) => sum + ((Number(component.cost) || 0)), 0) / outputQty;
      const submittedPurchasePrice = d.output_purchase_price === '' || d.output_purchase_price == null
        ? NaN
        : Number(d.output_purchase_price);
      const submittedSalePrice = d.output_sale_price === '' || d.output_sale_price == null
        ? NaN
        : Number(d.output_sale_price);
      const purchasePrice = Number.isFinite(submittedPurchasePrice) && submittedPurchasePrice >= 0
        ? submittedPurchasePrice
        : calculatedPurchasePrice;
      const targetRow = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, targetId);
      if (targetRow) {
        const productSheet = getSheet(SHEETS.PRODUCTS);
        productSheet.getRange(targetRow.row, PROD_COLS.PURCHASE_PRICE + 1).setValue(Math.round(purchasePrice * 100) / 100);
        if (Number.isFinite(submittedSalePrice) && submittedSalePrice >= 0) {
          productSheet.getRange(targetRow.row, PROD_COLS.SALE_PRICE + 1).setValue(Math.round(submittedSalePrice * 100) / 100);
          if (target[PROD_COLS.SECOND_UNIT]) {
            const unitFactor = parseFloat(target[PROD_COLS.UNIT_FACTOR]) || 0;
            if (unitFactor > 0) {
              productSheet.getRange(targetRow.row, PROD_COLS.SECOND_PRICE + 1)
                .setValue(Math.round(submittedSalePrice * unitFactor * 100) / 100);
            }
          }
        }
      }
    }

    logActivity(userId, 'CREATE', 'Stock_Adjustments', firstId);
    return {
      success: true,
      message: mode === 'convert'
        ? 'Product changed successfully (' + ref + ')'
        : 'Mixture saved as ' + target[PROD_COLS.NAME] + ' (' + ref + ')'
    };
  } catch (error) {
    return { success: false, message: 'Failed to change product stock' };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function getDmcRecords_(_u, _r) {
  try {
    const pm = {}, cm = {}, um = {}, bm = branchMap_();
    getSheetData(SHEETS.PRODUCTS).forEach(r => { pm[r[PROD_COLS.ID]] = r[PROD_COLS.NAME]; });
    getSheetData(SHEETS.CUSTOMERS).forEach(r => { cm[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
    getSheetData(SHEETS.USERS).forEach(r => { um[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
    const data = getSheetData(SHEETS.DMC_RECORDS).filter(r => r[DMC_COLS.ID] !== '' && inBr_(r[DMC_COLS.BRANCH_ID])).map(r => {
      let exits = [];
      try { exits = JSON.parse(r[DMC_COLS.EXIT_ROWS] || '[]'); } catch (e) { exits = []; }
      if (!exits.length && r[DMC_COLS.EXIT_NUMBER]) exits = [{
        exit_number: r[DMC_COLS.EXIT_NUMBER], qty: r[DMC_COLS.MEASURED_QTY],
        customer_id: r[DMC_COLS.CUSTOMER_ID], invoice_id: r[DMC_COLS.INVOICE_ID], price: 0
      }];
      exits = exits.map(x => Object.assign({}, x, {
        customer_name: cm[x.customer_id] || '-',
        invoice_number: x.invoice_number || ''
      }));
      const dmcQty = Number(r[DMC_COLS.DMC_QTY]) || 0;
      const exitedQty = exits.reduce((sum, exit) => sum + (Number(exit.qty) || 0), 0);
      return {
        id: r[DMC_COLS.ID],
        dmc_number: r[DMC_COLS.DMC_NUMBER],
        scope: r[DMC_COLS.SCOPE],
        product_id: r[DMC_COLS.PRODUCT_ID],
        product_name: pm[r[DMC_COLS.PRODUCT_ID]] || 'Unknown',
        dmc_qty: dmcQty,
        remaining_qty: Math.max(0, dmcQty - exitedQty),
        measured_qty: r[DMC_COLS.MEASURED_QTY],
        exits: exits,
        branch_id: r[DMC_COLS.BRANCH_ID],
        branch_name: brName_(bm, r[DMC_COLS.BRANCH_ID]),
        date: dateOnly_(r[DMC_COLS.DATE]),
        notes: r[DMC_COLS.NOTES],
        created_by_name: um[r[DMC_COLS.CREATED_BY]] || 'Unknown',
        created_at: iso_(r[DMC_COLS.CREATED])
      };
    });
    return { success: true, data: data.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load import records' };
  }
}

function addDmcRecord_(d, _u, _r) {
  const userId = CTX.id;
  try {
    const productId = parseInt(d.product_id);
    const dmcQty = parseFloat(d.dmc_qty);
    const measuredQty = parseFloat(d.measured_qty);
    const scope = d.scope === 'global' ? 'global' : 'single';
    const dmcNumber = String(d.dmc_number || '').trim();
    const exits = Array.isArray(d.exits) ? d.exits : [];
    if (!productId || !dmcNumber || !Number.isFinite(dmcQty) || dmcQty <= 0 || !Number.isFinite(measuredQty) || measuredQty <= 0 || exits.length !== 1) {
      return { success: false, message: 'Product, import number, quantities, and exactly one initial exit are required' };
    }
    const product = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, productId);
    if (!product) return { success: false, message: 'Product not found' };
    if (product.data[PROD_COLS.IS_ACTIVE] != 1) return { success: false, message: 'Select an active product' };
    const bid = wBr_(d.branch_id);
    if (!bid) return { success: false, message: 'Select a branch for this import record' };
    if (!getSheetData(SHEETS.BRANCHES).some(r => brOf_(r[BR_COLS.ID]) === bid && r[BR_COLS.IS_ACTIVE] == 1)) {
      return { success: false, message: 'Select an active branch for this import record' };
    }
    const customers = new Map(getSheetData(SHEETS.CUSTOMERS).map(r => [String(r[CUST_COLS.ID]), r]));
    let totalExitQty = 0;
    const normalizedExits = [];
    for (const exit of exits) {
      const exitNumber = String(exit.exit_number || '').trim();
      const qty = Number(exit.qty);
      const customerId = parseInt(exit.customer_id) || 0;
      if (!exitNumber || !Number.isFinite(qty) || qty <= 0) {
        return { success: false, message: 'Every exit needs an exit number and quantity greater than 0' };
      }
      const customer = customerId ? customers.get(String(customerId)) : null;
      if (customerId && !customer) return { success: false, message: 'A selected customer was not found' };
      if (customerId && customer[CUST_COLS.IS_ACTIVE] != 1) return { success: false, message: 'Select an active customer' };
      const price = customerId ? Number(exit.price) : 0;
      if (customerId && (!String(exit.price || '').trim() || !Number.isFinite(price) || price <= 0)) {
        return { success: false, message: 'Enter a price greater than 0 for every customer exit' };
      }
      totalExitQty += qty;
      normalizedExits.push({
        exit_number: exitNumber, qty: qty, measured_qty: measuredQty,
        customer_id: customerId, price: price, invoice_id: 0, invoice_number: ''
      });
    }
    if (totalExitQty > dmcQty + 1e-9 || (scope === 'single' && Math.abs(totalExitQty - dmcQty) > 1e-9)) {
      return { success: false, message: scope === 'single' ? 'Single-scope Exit Qty must equal Import Qty' : 'Exit Qty cannot exceed Import Qty' };
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (getSheetData(SHEETS.DMC_RECORDS).some(r => String(r[DMC_COLS.DMC_NUMBER]).trim().toLowerCase() === dmcNumber.toLowerCase())) {
        return { success: false, message: 'This import number has already been recorded' };
      }
      const bs = bsRead_();

      const invSheet = getSheet(SHEETS.INVOICES), itemSheet = getSheet(SHEETS.INVOICE_ITEMS);
      const invoiceRows = [], invoiceItemRows = [];
      let nextInvoiceId = getNextId(SHEETS.INVOICES);
      let nextInvoiceNumber = parseInt(getNextAutoNumber(SHEETS.INVOICES, INV_COLS.INV_NUMBER, 'INV').replace('INV-', ''), 10);
      let nextInvoiceItemId = getNextId(SHEETS.INVOICE_ITEMS);
      normalizedExits.forEach(exit => {
        if (!exit.customer_id) return;
        const customer = customers.get(String(exit.customer_id));
        const invoiceId = nextInvoiceId++;
        const invoiceNumber = 'INV-' + String(nextInvoiceNumber++).padStart(4, '0');
        const lines = normLines_([{
          product_id: productId, qty: exit.qty, unit: product.data[PROD_COLS.UNIT] || 'pcs',
          unit_price: exit.price, discount: 0
        }], prodMap_());
        if (!lines) throw new Error('Product not found');
        const totals = invLines_(lines, invoiceId, customer[CUST_COLS.STATE] || '');
        totals.rows.forEach(row => { row[INV_ITEM_COLS.ID] = nextInvoiceItemId++; });
        invoiceRows.push([
          invoiceId, invoiceNumber, exit.customer_id, d.date || dateOnly_(new Date()), 'pending',
          totals.subtotal, 0, totals.subtotal + totals.tax, 0, totals.subtotal + totals.tax,
          'Import ' + dmcNumber + ' - ' + String(d.notes || '').trim(), parseInt(userId), getCurrentTimestamp(),
          '', '', totals.tax, 0, 'Import ' + dmcNumber + ' / Exit ' + exit.exit_number, 'invoice', customer[CUST_COLS.ADDRESS] || '',
          totals.sgst, totals.cgst, totals.igst, bid
        ]);
        invoiceItemRows.push.apply(invoiceItemRows, totals.rows);
        exit.invoice_id = invoiceId;
        exit.invoice_number = invoiceNumber;
      });

      moveStock_([{ pid: productId, bid: bid, qty: measuredQty }], bs);
      if (invoiceRows.length) {
        invSheet.getRange(invSheet.getLastRow() + 1, 1, invoiceRows.length, invoiceRows[0].length).setValues(invoiceRows);
        itemSheet.getRange(itemSheet.getLastRow() + 1, 1, invoiceItemRows.length, invoiceItemRows[0].length).setValues(invoiceItemRows);
        normalizedExits.filter(x => x.customer_id).forEach(exit => {
          const invoice = invoiceRows.find(r => String(r[INV_COLS.ID]) === String(exit.invoice_id));
          createLedgerEntry('invoice', exit.invoice_id, exit.invoice_number, getCustomerNameById(exit.customer_id), 0, invoice[INV_COLS.TOTAL_AMOUNT], 'Invoice created from import ' + dmcNumber);
        });
      }

      const dmcSheet = getSheet(SHEETS.DMC_RECORDS);
      const dmcId = getNextId(SHEETS.DMC_RECORDS);
      dmcSheet.appendRow([
        dmcId, dmcNumber, scope, productId, dmcQty, normalizedExits[0].exit_number,
        measuredQty, 'recorded', normalizedExits[0].customer_id, normalizedExits[0].invoice_id,
        bid, d.date || dateOnly_(new Date()), String(d.notes || '').trim(),
        parseInt(userId), getCurrentTimestamp(), JSON.stringify(normalizedExits)
      ]);
      logActivity(userId, 'CREATE', 'DMC_Records', dmcId);
      return { success: true, message: 'Import recorded with ' + normalizedExits.length + ' exit(s)' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to record import' };
  }
}

function addDmcExit_(d, _u, _r) {
  const userId = CTX.id;
  const lock = LockService.getScriptLock();
  try {
    const dmcId = parseInt(d.dmc_id);
    const exitNumber = String(d.exit_number || '').trim();
    const qty = Number(d.qty);
    const measuredQty = Number(d.measured_qty);
    const customerId = parseInt(d.customer_id) || 0;
    const price = customerId ? Number(d.price) : 0;
    if (!dmcId || !exitNumber || !Number.isFinite(qty) || qty <= 0 || !Number.isFinite(measuredQty) || measuredQty <= 0) {
      return { success: false, message: 'Exit number, exit quantity, and measured quantity greater than 0 are required' };
    }
    if (customerId && (!String(d.price || '').trim() || !Number.isFinite(price) || price <= 0)) {
      return { success: false, message: 'Enter a price greater than 0 for a customer sale' };
    }

    lock.waitLock(15000);
    try {
      const hit = findRowByValue(SHEETS.DMC_RECORDS, DMC_COLS.ID, dmcId);
      if (!hit) return { success: false, message: 'Import record not found' };
      if (!inBr_(hit.data[DMC_COLS.BRANCH_ID])) return deny_();

      const row = hit.data;
      const bid = brOf_(row[DMC_COLS.BRANCH_ID]);
      const productId = parseInt(row[DMC_COLS.PRODUCT_ID]);
      const product = findRowByValue(SHEETS.PRODUCTS, PROD_COLS.ID, productId);
      if (!product || product.data[PROD_COLS.IS_ACTIVE] != 1) return { success: false, message: 'Import product is unavailable' };

      let exits = [];
      try { exits = JSON.parse(row[DMC_COLS.EXIT_ROWS] || '[]'); } catch (e) { exits = []; }
      if (!exits.length && row[DMC_COLS.EXIT_NUMBER]) exits = [{
        exit_number: row[DMC_COLS.EXIT_NUMBER], qty: row[DMC_COLS.MEASURED_QTY],
        customer_id: row[DMC_COLS.CUSTOMER_ID], invoice_id: row[DMC_COLS.INVOICE_ID], price: 0
      }];
      if (exits.some(x => String(x.exit_number || '').trim().toLowerCase() === exitNumber.toLowerCase())) {
        return { success: false, message: 'Exit number must be different from the other exits in this import' };
      }

      const dmcQty = Number(row[DMC_COLS.DMC_QTY]) || 0;
      const exitedQty = exits.reduce((sum, exit) => sum + (Number(exit.qty) || 0), 0);
      const remainingQty = Math.max(0, dmcQty - exitedQty);
      if (qty > remainingQty + 1e-9) {
        return { success: false, message: 'Exit Qty cannot exceed the remaining Import Qty (' + remainingQty + ')' };
      }

      let customer = null;
      if (customerId) {
        const foundCustomer = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, customerId);
        if (!foundCustomer || foundCustomer.data[CUST_COLS.IS_ACTIVE] != 1) return { success: false, message: 'Select an active registered customer' };
        customer = foundCustomer.data;
      }

      let invoiceId = 0, invoiceNumber = '';
      if (customer) {
        invoiceId = getNextId(SHEETS.INVOICES);
        invoiceNumber = getNextAutoNumber(SHEETS.INVOICES, INV_COLS.INV_NUMBER, 'INV');
        const lines = normLines_([{
          product_id: productId, qty: qty, unit: product.data[PROD_COLS.UNIT] || 'pcs',
          unit_price: price, discount: 0
        }], prodMap_());
        if (!lines) return { success: false, message: 'Product not found' };
        const totals = invLines_(lines, invoiceId, customer[CUST_COLS.STATE] || '');
        const invoice = [
          invoiceId, invoiceNumber, customerId, dateOnly_(row[DMC_COLS.DATE]) || dateOnly_(new Date()), 'pending',
          totals.subtotal, 0, totals.subtotal + totals.tax, 0, totals.subtotal + totals.tax,
          'Import ' + row[DMC_COLS.DMC_NUMBER], parseInt(userId), getCurrentTimestamp(),
          '', '', totals.tax, 0, 'Import ' + row[DMC_COLS.DMC_NUMBER] + ' / Exit ' + exitNumber, 'invoice', customer[CUST_COLS.ADDRESS] || '',
          totals.sgst, totals.cgst, totals.igst, bid
        ];
        getSheet(SHEETS.INVOICES).appendRow(invoice);
        getSheet(SHEETS.INVOICE_ITEMS).getRange(getSheet(SHEETS.INVOICE_ITEMS).getLastRow() + 1, 1, totals.rows.length, totals.rows[0].length).setValues(totals.rows);
        createLedgerEntry('invoice', invoiceId, invoiceNumber, getCustomerNameById(customerId), 0, invoice[INV_COLS.TOTAL_AMOUNT], 'Invoice created from import ' + row[DMC_COLS.DMC_NUMBER]);
      }

      moveStock_([{ pid: productId, bid: bid, qty: measuredQty }]);
      exits.push({
        exit_number: exitNumber, qty: qty, measured_qty: measuredQty,
        customer_id: customerId, price: price,
        invoice_id: invoiceId, invoice_number: invoiceNumber
      });
      getSheet(SHEETS.DMC_RECORDS).getRange(hit.row, DMC_COLS.EXIT_ROWS + 1).setValue(JSON.stringify(exits));
      logActivity(userId, 'UPDATE', 'DMC_Records', dmcId);
      const message = customer
        ? 'Exit recorded, measured quantity added to stock, and customer invoice created'
        : 'Exit recorded and measured quantity added to stock';
      return { success: true, message: message };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add import exit' };
  }
}

function quickStockAdjust_(productId, qty, type, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    if (!productId || !qty || !type) return { success: false, message: 'Product, qty, and type required' };
    if (parseFloat(qty) <= 0) return { success: false, message: 'Qty must be > 0' };
    const bid = CTX.all ? CTX.br : CTX.home;
    if (!bid) return { success: false, message: 'Choose a branch in the top bar first, then adjust its stock.' };
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      updateProductStock(productId, qty, type, bid);
      const sheet = getSheet(SHEETS.STOCK_ADJUSTMENTS);
      const newId = getNextId(SHEETS.STOCK_ADJUSTMENTS);
      sheet.appendRow([newId, parseInt(productId), type, parseFloat(qty), 'Quick adjust', parseInt(userId), getCurrentTimestamp(), bid]);
      logActivity(userId, 'CREATE', 'Stock_Adjustments', newId);
      return { success: true, message: 'Stock updated' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to adjust stock' };
  }
}

// ==================== PURCHASE ORDERS CRUD ====================

function getPurchaseOrders_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.PURCHASE_ORDERS);
    const suppliers = getSheetData(SHEETS.SUPPLIERS);
    const users = getSheetData(SHEETS.USERS);
    const supMap = {}, userMap = {};
    suppliers.forEach(r => { supMap[r[SUP_COLS.ID]] = r[SUP_COLS.NAME]; });
    users.forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });

    const bm = branchMap_();
    const orders = data.filter(row => inBr_(row[PO_COLS.BRANCH_ID])).map(row => ({
      id: row[PO_COLS.ID],
      branch_id: brOf_(row[PO_COLS.BRANCH_ID]),
      branch_name: brName_(bm, row[PO_COLS.BRANCH_ID]),
      po_number: row[PO_COLS.PO_NUMBER],
      supplier_id: row[PO_COLS.SUPPLIER_ID],
      supplier_name: supMap[row[PO_COLS.SUPPLIER_ID]] || 'Unknown',
      date: dateOnly_(row[PO_COLS.DATE]),
      status: row[PO_COLS.STATUS],
      total_amount: row[PO_COLS.TOTAL_AMOUNT],
      paid_amount: row[PO_COLS.PAID_AMOUNT],
      due_amount: row[PO_COLS.DUE_AMOUNT],
      notes: row[PO_COLS.NOTES],
      created_by: row[PO_COLS.CREATED_BY],
      created_by_name: userMap[row[PO_COLS.CREATED_BY]] || 'Unknown',
      created_at: row[PO_COLS.CREATED] instanceof Date ? row[PO_COLS.CREATED].toISOString() : row[PO_COLS.CREATED],
      subtotal: row[PO_COLS.SUBTOTAL] || 0,
      tax_amount: row[PO_COLS.TAX_AMOUNT] || 0,
      sgst_amount: row[PO_COLS.SGST_AMOUNT] || 0,
      cgst_amount: row[PO_COLS.CGST_AMOUNT] || 0,
      igst_amount: row[PO_COLS.IGST_AMOUNT] || 0
    }));

    return { success: true, data: orders.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load purchase orders' };
  }
}

function getPurchaseOrderItems_(poId) {
  try {
    const items = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(poId));
    const result = items.map(item => ({
      id: item.data[PO_ITEM_COLS.ID],
      po_id: item.data[PO_ITEM_COLS.PO_ID],
      product_id: item.data[PO_ITEM_COLS.PRODUCT_ID],
      product_name: getProductNameById(item.data[PO_ITEM_COLS.PRODUCT_ID]),
      qty: item.data[PO_ITEM_COLS.QTY],
      unit_price: item.data[PO_ITEM_COLS.UNIT_PRICE],
      total: item.data[PO_ITEM_COLS.TOTAL],
      hsn_code: item.data[PO_ITEM_COLS.HSN_CODE] || '',
      tax_rate: item.data[PO_ITEM_COLS.TAX_RATE] || 0,
      tax_amount: item.data[PO_ITEM_COLS.TAX_AMOUNT] || 0,
      sgst_rate: item.data[PO_ITEM_COLS.SGST_RATE] || 0,
      sgst_amt: item.data[PO_ITEM_COLS.SGST_AMT] || 0,
      cgst_rate: item.data[PO_ITEM_COLS.CGST_RATE] || 0,
      cgst_amt: item.data[PO_ITEM_COLS.CGST_AMT] || 0,
      igst_rate: item.data[PO_ITEM_COLS.IGST_RATE] || 0,
      igst_amt: item.data[PO_ITEM_COLS.IGST_AMT] || 0,
      unit: item.data[PO_ITEM_COLS.UNIT] || '',
      unit_factor: parseFloat(item.data[PO_ITEM_COLS.UNIT_FACTOR]) || 1
    }));
    return { success: true, data: result };
  } catch (error) {
    return { success: false, message: 'Failed to load PO items' };
  }
}

function addPurchaseOrder_(poData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { supplier_id, date, notes, items, branch_id } = poData;
    if (!supplier_id || !items || items.length === 0) {
      return { success: false, message: 'Supplier and at least one item are required' };
    }
    if (!validLineQuantities_(items)) return { success: false, message: 'Each purchase order item must have a quantity greater than 0' };
    const lines = normLines_(items, prodMap_());
    if (!lines) return { success: false, message: 'Product not found' };

    // get supplier state for GST
    const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(supplier_id));
    const supState = sup ? (sup.data[SUP_COLS.STATE] || '') : '';

    const sheet = getSheet(SHEETS.PURCHASE_ORDERS);
    const itemSheet = getSheet(SHEETS.PO_ITEMS);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const poId = getNextId(SHEETS.PURCHASE_ORDERS);
      const poNumber = getNextAutoNumber(SHEETS.PURCHASE_ORDERS, PO_COLS.PO_NUMBER, 'PO');
      const t = docLines_(lines, poId, supState, SHEETS.PO_ITEMS);
      const totalAmount = t.subtotal + t.tax;

      sheet.appendRow([
        poId, poNumber, parseInt(supplier_id), date || getCurrentTimestamp(), 'pending',
        totalAmount, 0, totalAmount, notes || '', parseInt(userId), getCurrentTimestamp(),
        t.subtotal, t.tax, t.sgst, t.cgst, t.igst, wBr_(branch_id)
      ]);
      if (t.rows.length > 0) itemSheet.getRange(itemSheet.getLastRow() + 1, 1, t.rows.length, t.rows[0].length).setValues(t.rows);

      createLedgerEntry('purchase', poId, poNumber, getSupplierNameById(supplier_id), totalAmount, 0, 'Purchase Order created');

      logActivity(userId, 'CREATE', 'Purchase_Orders', poId);
      return { success: true, message: 'Purchase order created successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to create purchase order' };
  }
}

function updatePurchaseOrderStatus_(poId, status, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const result = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(poId));
      if (!result) return { success: false, message: 'Purchase order not found' };
      if (!inBr_(result.data[PO_COLS.BRANCH_ID])) return deny_();

      // received = stock in at the PO's branch; leaving received takes it back out
      const oldStatus = result.data[PO_COLS.STATUS], bid = brOf_(result.data[PO_COLS.BRANCH_ID]);
      const into = status === 'received' && oldStatus !== 'received', out = oldStatus === 'received' && status !== 'received';
      if (into || out) {
        const items = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(poId)).map(i => i.data);
        const q = qtyByProd_(items, PO_ITEM_COLS.PRODUCT_ID, PO_ITEM_COLS.QTY, PO_ITEM_COLS.UNIT_FACTOR), bs = bsRead_();
        const short = out ? stockShort_(asLines_(q), bid, bs) : '';
        if (short) return { success: false, message: 'Cannot undo the receipt: ' + short };
        moveStock_(movesOf_(q, bid, into ? 1 : -1), bs);
      }

      const sheet = getSheet(SHEETS.PURCHASE_ORDERS);
      const row = result.data.slice();
      row[PO_COLS.STATUS] = status;
      sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

      logActivity(userId, 'UPDATE', 'Purchase_Orders', parseInt(poId));
      return { success: true, message: 'Purchase order status updated' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to update PO status' };
  }
}

function updatePurchaseOrder_(poData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, supplier_id, date, notes, items, branch_id } = poData;
    if (!supplier_id || !items || items.length === 0) return { success: false, message: 'Supplier and at least one item are required' };
    if (!validLineQuantities_(items)) return { success: false, message: 'Each purchase order item must have a quantity greater than 0' };

    const result = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Purchase order not found' };
    if (!inBr_(result.data[PO_COLS.BRANCH_ID])) return deny_();
    if (result.data[PO_COLS.STATUS] === 'received') return { success: false, message: 'Cannot edit: PO already received' };

    // block if payments exist
    const existingPay = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(id)).filter(p => p.data[PAYMENT_COLS.TYPE] === 'supplier');
    if (existingPay.length > 0) return { success: false, message: 'Cannot edit: PO has payments recorded' };
    const lines = normLines_(items, prodMap_());
    if (!lines) return { success: false, message: 'Product not found' };

    const sheet = getSheet(SHEETS.PURCHASE_ORDERS);
    const itemSheet = getSheet(SHEETS.PO_ITEMS);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      // delete old items bottom-to-top
      const oldItems = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(id));
      oldItems.sort((a, b) => b.row - a.row).forEach(oi => itemSheet.deleteRow(oi.row));

      // get supplier state for GST
      const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(supplier_id));
      const supState = sup ? (sup.data[SUP_COLS.STATE] || '') : '';
      const t = docLines_(lines, parseInt(id), supState, SHEETS.PO_ITEMS);
      const totalAmount = t.subtotal + t.tax;

      // update PO row
      const row = result.data.slice();
      while (row.length <= PO_COLS.BRANCH_ID) row.push('');
      row[PO_COLS.SUPPLIER_ID] = parseInt(supplier_id);
      row[PO_COLS.DATE] = date || row[PO_COLS.DATE];
      row[PO_COLS.TOTAL_AMOUNT] = totalAmount;
      row[PO_COLS.DUE_AMOUNT] = totalAmount;
      row[PO_COLS.NOTES] = notes || '';
      row[PO_COLS.SUBTOTAL] = t.subtotal;
      row[PO_COLS.TAX_AMOUNT] = t.tax;
      row[PO_COLS.SGST_AMOUNT] = t.sgst;
      row[PO_COLS.CGST_AMOUNT] = t.cgst;
      row[PO_COLS.IGST_AMOUNT] = t.igst;
      if (CTX.all && branch_id) row[PO_COLS.BRANCH_ID] = wBr_(branch_id);
      sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

      // insert new items
      if (t.rows.length > 0) itemSheet.getRange(itemSheet.getLastRow() + 1, 1, t.rows.length, t.rows[0].length).setValues(t.rows);

      // update ledger entry
      const ledgerData = getSheetData(SHEETS.LEDGER);
      const ledgerSheet = getSheet(SHEETS.LEDGER);
      for (let i = ledgerData.length - 1; i >= 0; i--) {
        if (ledgerData[i][LEDGER_COLS.TYPE] === 'purchase' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(id)) { ledgerSheet.deleteRow(i + 2); break; }
      }
      createLedgerEntry('purchase', parseInt(id), row[PO_COLS.PO_NUMBER], getSupplierNameById(supplier_id), totalAmount, 0, 'Purchase Order updated');

      logActivity(userId, 'UPDATE', 'Purchase_Orders', parseInt(id));
      return { success: true, message: 'Purchase order updated successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to update purchase order' };
  }
}

function deletePurchaseOrder_(poId, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(poId));
    if (!result) return { success: false, message: 'Purchase order not found' };
    if (!inBr_(result.data[PO_COLS.BRANCH_ID])) return deny_();

    // block if payments exist
    const payments = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(poId)).filter(p => p.data[PAYMENT_COLS.TYPE] === 'supplier');
    if (payments.length > 0) return { success: false, message: 'Cannot delete: PO has payments. Delete payments first.' };

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      // if received, take that stock back out of the PO's branch
      if (result.data[PO_COLS.STATUS] === 'received') {
        const items = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(poId)).map(i => i.data);
        moveStock_(movesOf_(qtyByProd_(items, PO_ITEM_COLS.PRODUCT_ID, PO_ITEM_COLS.QTY, PO_ITEM_COLS.UNIT_FACTOR), brOf_(result.data[PO_COLS.BRANCH_ID]), -1));
      }

      // delete PO items bottom-to-top
      const itemSheet = getSheet(SHEETS.PO_ITEMS);
      const poItems = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(poId));
      poItems.sort((a, b) => b.row - a.row).forEach(item => itemSheet.deleteRow(item.row));

      // delete ledger entries for this PO
      const ledgerData = getSheetData(SHEETS.LEDGER);
      const ledgerSheet = getSheet(SHEETS.LEDGER);
      for (let i = ledgerData.length - 1; i >= 0; i--) {
        if (ledgerData[i][LEDGER_COLS.TYPE] === 'purchase' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(poId)) ledgerSheet.deleteRow(i + 2);
      }

      // delete PO
      getSheet(SHEETS.PURCHASE_ORDERS).deleteRow(result.row);

      logActivity(userId, 'DELETE', 'Purchase_Orders', parseInt(poId));
      return { success: true, message: 'Purchase order deleted successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to delete purchase order' };
  }
}

// ==================== CUSTOMERS CRUD ====================

function getCustomers_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.CUSTOMERS), sn = {};
    getSheetData(SHEETS.SUPPLIERS).forEach(r => { sn[r[SUP_COLS.ID]] = r[SUP_COLS.NAME]; });
    const customers = data.map(row => ({
      id: row[CUST_COLS.ID],
      name: row[CUST_COLS.NAME],
      phone: row[CUST_COLS.PHONE],
      email: row[CUST_COLS.EMAIL],
      address: row[CUST_COLS.ADDRESS],
      opening_balance: row[CUST_COLS.OPENING_BALANCE],
      is_active: row[CUST_COLS.IS_ACTIVE],
      created_at: row[CUST_COLS.CREATED] instanceof Date ? row[CUST_COLS.CREATED].toISOString() : row[CUST_COLS.CREATED],
      state: row[CUST_COLS.STATE] || '',
      supplier_id: row[CUST_COLS.SUPPLIER_ID] || '',
      supplier_name: sn[row[CUST_COLS.SUPPLIER_ID]] || '',
      also_supplier: row[CUST_COLS.SUPPLIER_ID] ? 1 : 0
    }));

    return { success: true, data: customers.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load customers' };
  }
}

function addCustomer_(custData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { name, phone, email, address, opening_balance, state } = custData;
    if (!name) return { success: false, message: 'Customer name is required' };
    const phoneKey = String(phone || '').replace(/\D/g, '');

    const sheet = getSheet(SHEETS.CUSTOMERS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (phoneKey && getSheetData(SHEETS.CUSTOMERS).some(r => String(r[CUST_COLS.PHONE] || '').replace(/\D/g, '') === phoneKey)) {
        return { success: false, message: 'Customer already exists' };
      }
      const newId = getNextId(SHEETS.CUSTOMERS);
      const row = [newId, name.trim(), phone || '', email ? email.trim() : '', address || '', parseFloat(opening_balance) || 0, 1, getCurrentTimestamp(), state || '', ''];
      sheet.appendRow(row);
      logActivity(userId, 'CREATE', 'Customers', newId);
      const err = linkSupplier_(newId, custData, row);
      return { success: true, id: newId, message: err ? 'Customer added, but: ' + err : 'Customer added successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to add customer' };
  }
}

function updateCustomer_(custData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, name, phone, email, address, opening_balance, is_active, state } = custData;
    if (!name) return { success: false, message: 'Customer name is required' };

    const result = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Customer not found' };

    const sheet = getSheet(SHEETS.CUSTOMERS);
    const row = result.data.slice();
    while (row.length < 9) row.push('');
    row[CUST_COLS.NAME] = name.trim();
    row[CUST_COLS.PHONE] = phone || '';
    row[CUST_COLS.EMAIL] = email ? email.trim() : '';
    row[CUST_COLS.ADDRESS] = address || '';
    row[CUST_COLS.OPENING_BALANCE] = parseFloat(opening_balance) || 0;
    row[CUST_COLS.IS_ACTIVE] = parseInt(is_active);
    row[CUST_COLS.STATE] = state || '';
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    logActivity(userId, 'UPDATE', 'Customers', parseInt(id));
    const err = linkSupplier_(parseInt(id), custData, row);
    return { success: true, message: err ? 'Customer saved, but: ' + err : 'Customer updated successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to update customer' };
  }
}

function deleteCustomer_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const invs = getSheetData(SHEETS.INVOICES);
    if (invs.some(r => r[INV_COLS.CUSTOMER_ID] == parseInt(id))) return { success: false, message: 'Cannot delete: customer has invoices' };

    const result = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Customer not found' };
    if (parseInt(result.data[CUST_COLS.SUPPLIER_ID])) setCell_(SHEETS.SUPPLIERS, SUP_COLS.ID, result.data[CUST_COLS.SUPPLIER_ID], SUP_COLS.CUSTOMER_ID, '');

    const sheet = getSheet(SHEETS.CUSTOMERS);
    sheet.deleteRow(result.row);

    logActivity(userId, 'DELETE', 'Customers', parseInt(id));
    return { success: true, message: 'Customer deleted successfully' };
  } catch (error) {
    return { success: false, message: 'Failed to delete customer' };
  }
}

// ==================== INVOICES CRUD ====================

function getInvoices_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    syncAutoOverpaymentInvoiceStatuses_();
    const data = getSheetData(SHEETS.INVOICES);
    const customers = getSheetData(SHEETS.CUSTOMERS);
    const users = getSheetData(SHEETS.USERS);
    const custMap = {}, userMap = {};
    customers.forEach(r => { custMap[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
    users.forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
    const approvedCreditByInvoice = new Map();
    getSheetData(SHEETS.CUSTOMER_CREDITS).forEach(row => {
      const key = String(row[CUSTOMER_CREDIT_COLS.INVOICE_ID]);
      approvedCreditByInvoice.set(key, (approvedCreditByInvoice.get(key) || 0) + (parseFloat(row[CUSTOMER_CREDIT_COLS.AMOUNT]) || 0));
    });

    const bm = branchMap_();
    const invoices = data.map(row => ({
      id: row[INV_COLS.ID],
      inv_number: row[INV_COLS.INV_NUMBER],
      branch_id: brOf_(row[INV_COLS.BRANCH_ID]),
      branch_name: brName_(bm, row[INV_COLS.BRANCH_ID]),
      customer_id: row[INV_COLS.CUSTOMER_ID],
      customer_name: custMap[row[INV_COLS.CUSTOMER_ID]] || 'Unknown',
      date: dateOnly_(row[INV_COLS.DATE]),
      status: row[INV_COLS.STATUS],
      subtotal: row[INV_COLS.SUBTOTAL],
      discount: row[INV_COLS.DISCOUNT],
      total_amount: row[INV_COLS.TOTAL_AMOUNT],
      paid_amount: row[INV_COLS.PAID_AMOUNT],
      due_amount: row[INV_COLS.DUE_AMOUNT],
      approved_credit: approvedCreditByInvoice.get(String(row[INV_COLS.ID])) || 0,
      notes: row[INV_COLS.NOTES],
      created_by: row[INV_COLS.CREATED_BY],
      created_by_name: userMap[row[INV_COLS.CREATED_BY]] || 'Unknown',
      created_at: row[INV_COLS.CREATED] instanceof Date ? row[INV_COLS.CREATED].toISOString() : row[INV_COLS.CREATED],
      due_date: dateOnly_(row[INV_COLS.DUE_DATE]),
      payment_terms: row[INV_COLS.PAYMENT_TERMS] || '',
      tax_amount: row[INV_COLS.TAX_AMOUNT] || 0,
      shipping: row[INV_COLS.SHIPPING] || 0,
      reference: row[INV_COLS.REFERENCE] || '',
      inv_type: row[INV_COLS.INV_TYPE] || 'invoice',
      billing_address: row[INV_COLS.BILLING_ADDRESS] || '',
      sgst_amount: row[INV_COLS.SGST_AMOUNT] || 0,
      cgst_amount: row[INV_COLS.CGST_AMOUNT] || 0,
      igst_amount: row[INV_COLS.IGST_AMOUNT] || 0
    }));

    // everyone in the branch sees all its invoices (editing others' needs the right)
    const filtered = invoices.filter(inv => inBr_(inv.branch_id));
    return { success: true, data: filtered.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load invoices' };
  }
}

function getInvoiceItems_(invoiceId) {
  try {
    const items = findAllRowsByValue(SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.INVOICE_ID, parseInt(invoiceId));
    const result = items.map(item => ({
      id: item.data[INV_ITEM_COLS.ID],
      invoice_id: item.data[INV_ITEM_COLS.INVOICE_ID],
      product_id: item.data[INV_ITEM_COLS.PRODUCT_ID],
      product_name: getProductNameById(item.data[INV_ITEM_COLS.PRODUCT_ID]),
      qty: item.data[INV_ITEM_COLS.QTY],
      unit_price: item.data[INV_ITEM_COLS.UNIT_PRICE],
      discount: item.data[INV_ITEM_COLS.DISCOUNT],
      total: item.data[INV_ITEM_COLS.TOTAL],
      tax_rate: item.data[INV_ITEM_COLS.TAX_RATE] || 0,
      tax_amount: item.data[INV_ITEM_COLS.TAX_AMOUNT] || 0,
      hsn_code: item.data[INV_ITEM_COLS.HSN_CODE] || '',
      sgst_rate: item.data[INV_ITEM_COLS.SGST_RATE] || 0,
      sgst_amt: item.data[INV_ITEM_COLS.SGST_AMT] || 0,
      cgst_rate: item.data[INV_ITEM_COLS.CGST_RATE] || 0,
      cgst_amt: item.data[INV_ITEM_COLS.CGST_AMT] || 0,
      igst_rate: item.data[INV_ITEM_COLS.IGST_RATE] || 0,
      igst_amt: item.data[INV_ITEM_COLS.IGST_AMT] || 0,
      unit: item.data[INV_ITEM_COLS.UNIT] || '',
      unit_factor: parseFloat(item.data[INV_ITEM_COLS.UNIT_FACTOR]) || 1
    }));
    return { success: true, data: result };
  } catch (error) {
    return { success: false, message: 'Failed to load invoice items' };
  }
}

function getCustomerBillData_(invoiceId) {
  try {
    const invResult = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(invoiceId));
    if (!invResult) return { success: false, message: 'Invoice not found' };
    const inv = invResult.data;
    const custResult = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(inv[INV_COLS.CUSTOMER_ID]));
    const items = findAllRowsByValue(SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.INVOICE_ID, parseInt(invoiceId));
    const itemsData = items.map(item => ({
      product_name: getProductNameById(item.data[INV_ITEM_COLS.PRODUCT_ID]),
      qty: parseFloat(item.data[INV_ITEM_COLS.QTY]) || 0,
      unit_price: parseFloat(item.data[INV_ITEM_COLS.UNIT_PRICE]) || 0,
      discount: parseFloat(item.data[INV_ITEM_COLS.DISCOUNT]) || 0,
      total: parseFloat(item.data[INV_ITEM_COLS.TOTAL]) || 0,
      tax_rate: parseFloat(item.data[INV_ITEM_COLS.TAX_RATE]) || 0,
      tax_amount: parseFloat(item.data[INV_ITEM_COLS.TAX_AMOUNT]) || 0,
      hsn_code: item.data[INV_ITEM_COLS.HSN_CODE] || '',
      sgst_rate: parseFloat(item.data[INV_ITEM_COLS.SGST_RATE]) || 0,
      sgst_amt: parseFloat(item.data[INV_ITEM_COLS.SGST_AMT]) || 0,
      cgst_rate: parseFloat(item.data[INV_ITEM_COLS.CGST_RATE]) || 0,
      cgst_amt: parseFloat(item.data[INV_ITEM_COLS.CGST_AMT]) || 0,
      igst_rate: parseFloat(item.data[INV_ITEM_COLS.IGST_RATE]) || 0,
      igst_amt: parseFloat(item.data[INV_ITEM_COLS.IGST_AMT]) || 0,
      unit: item.data[INV_ITEM_COLS.UNIT] || ''
    }));
    return {
      success: true,
      data: {
        invoice: {
          inv_number: inv[INV_COLS.INV_NUMBER] || '', date: dateOnly_(inv[INV_COLS.DATE]), status: inv[INV_COLS.STATUS] || 'pending',
          subtotal: parseFloat(inv[INV_COLS.SUBTOTAL]) || 0, discount: parseFloat(inv[INV_COLS.DISCOUNT]) || 0, total_amount: parseFloat(inv[INV_COLS.TOTAL_AMOUNT]) || 0,
          paid_amount: parseFloat(inv[INV_COLS.PAID_AMOUNT]) || 0, due_amount: parseFloat(inv[INV_COLS.DUE_AMOUNT]) || 0, notes: inv[INV_COLS.NOTES] || '',
          due_date: dateOnly_(inv[INV_COLS.DUE_DATE]), tax_amount: parseFloat(inv[INV_COLS.TAX_AMOUNT]) || 0,
          shipping: parseFloat(inv[INV_COLS.SHIPPING]) || 0, reference: inv[INV_COLS.REFERENCE] || '',
          inv_type: inv[INV_COLS.INV_TYPE] || 'invoice', billing_address: inv[INV_COLS.BILLING_ADDRESS] || '',
          payment_terms: inv[INV_COLS.PAYMENT_TERMS] || '',
          sgst_amount: parseFloat(inv[INV_COLS.SGST_AMOUNT]) || 0,
          cgst_amount: parseFloat(inv[INV_COLS.CGST_AMOUNT]) || 0,
          igst_amount: parseFloat(inv[INV_COLS.IGST_AMOUNT]) || 0
        },
        customer: custResult ? {
          name: custResult.data[CUST_COLS.NAME], phone: custResult.data[CUST_COLS.PHONE],
          email: custResult.data[CUST_COLS.EMAIL], address: custResult.data[CUST_COLS.ADDRESS],
          state: custResult.data[CUST_COLS.STATE] || ''
        } : { name: 'Unknown', phone: '', email: '', address: '', state: '' },
        items: itemsData,
        branch: branchMap_()[brOf_(inv[INV_COLS.BRANCH_ID])] || null
      }
    };
  } catch (error) {
    return { success: false, message: 'Failed to load bill data' };
  }
}

function getCustomerInvoices_(customerId) {
  try {
    const invoices = findAllRowsByValue(SHEETS.INVOICES, INV_COLS.CUSTOMER_ID, parseInt(customerId));
    const customerName = getCustomerNameById(customerId);
    const result = invoices.map(inv => ({
      id: inv.data[INV_COLS.ID], inv_number: inv.data[INV_COLS.INV_NUMBER],
      date: dateOnly_(inv.data[INV_COLS.DATE]),
      status: inv.data[INV_COLS.STATUS], total_amount: inv.data[INV_COLS.TOTAL_AMOUNT],
      paid_amount: inv.data[INV_COLS.PAID_AMOUNT], due_amount: inv.data[INV_COLS.DUE_AMOUNT],
      due_date: dateOnly_(inv.data[INV_COLS.DUE_DATE]),
      inv_type: inv.data[INV_COLS.INV_TYPE] || 'invoice',
      tax_amount: inv.data[INV_COLS.TAX_AMOUNT] || 0, shipping: inv.data[INV_COLS.SHIPPING] || 0
    }));
    return { success: true, data: result.reverse(), customerName: customerName };
  } catch (error) {
    return { success: false, message: 'Failed to load customer invoices' };
  }
}

function addInvoice_(invData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { customer_id, date, discount, notes, items, due_date, payment_terms, shipping, reference, inv_type, billing_address, branch_id } = invData;
    if (!customer_id || !items || items.length === 0) {
      return { success: false, message: 'Customer and at least one item are required' };
    }
    if (!validLineQuantities_(items)) return { success: false, message: 'Each invoice item must have a quantity greater than 0' };

    const type = inv_type || 'invoice';
    const affectsStock = (type === 'invoice');
    const discountVal = can_('discount', 'v') ? (parseFloat(discount) || 0) : 0;
    const shippingVal = parseFloat(shipping) || 0;
    const bid = wBr_(branch_id);
    const lines = normLines_(items, prodMap_());
    if (!lines) return { success: false, message: 'Product not found' };
    const serviceCategories = serviceCategoryIds_();
    const stockLines = stockableInvoiceLines_(lines, serviceCategories);

    // get customer state for GST
    const cust = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(customer_id));
    const custState = cust ? (cust.data[CUST_COLS.STATE] || '') : '';

    const sheet = getSheet(SHEETS.INVOICES);
    const itemSheet = getSheet(SHEETS.INVOICE_ITEMS);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      // stock check only for real invoices, in base units at this branch
      const bs = affectsStock ? bsRead_() : null;
      const short = affectsStock ? stockShort_(stockLines, bid, bs) : '';
      if (short) return { success: false, message: short };

      const invId = getNextId(SHEETS.INVOICES);
      const prefix = type === 'proforma' ? 'PRO' : type === 'quotation' ? 'QUO' : 'INV';
      const invNumber = getNextAutoNumber(SHEETS.INVOICES, INV_COLS.INV_NUMBER, prefix);
      const t = invLines_(lines, invId, custState);
      const totalAmount = t.subtotal - discountVal + t.tax + shippingVal;

      sheet.appendRow([
        invId, invNumber, parseInt(customer_id), date || getCurrentTimestamp(), 'pending',
        t.subtotal, discountVal, totalAmount, 0, totalAmount,
        notes || '', parseInt(userId), getCurrentTimestamp(),
        due_date || '', payment_terms || '', t.tax, shippingVal,
        reference || '', type, billing_address || '',
        t.sgst, t.cgst, t.igst, bid
      ]);
      if (t.rows.length > 0) itemSheet.getRange(itemSheet.getLastRow() + 1, 1, t.rows.length, t.rows[0].length).setValues(t.rows);

      if (affectsStock) {
        moveStock_(movesOf_(invoiceQtyByProd_(t.rows, serviceCategories), bid, -1), bs);
        createLedgerEntry('invoice', invId, invNumber, getCustomerNameById(customer_id), 0, totalAmount, 'Invoice created');
      }

      logActivity(userId, 'CREATE', 'Invoices', invId);
      const label = type === 'proforma' ? 'Proforma' : type === 'quotation' ? 'Quotation' : 'Invoice';
      return { success: true, message: label + ' created successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to create invoice' };
  }
}

function updateInvoiceStatus_(invId, status, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(invId));
    if (!result) return { success: false, message: 'Invoice not found' };

    const sheet = getSheet(SHEETS.INVOICES);
    const row = result.data.slice();
    row[INV_COLS.STATUS] = status;
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    logActivity(userId, 'UPDATE', 'Invoices', parseInt(invId));
    return { success: true, message: 'Invoice status updated' };
  } catch (error) {
    return { success: false, message: 'Failed to update invoice status' };
  }
}

// ==================== PAYMENTS CRUD ====================

// method 'Advance' = spends the party's earlier overpayment (no new money)
const isAdv_ = r => String(r[PAYMENT_COLS.METHOD] || '').trim().toLowerCase() === 'advance';
const autoOverpaymentMarker_ = paymentId => '[auto-overpayment-from-payment:' + parseInt(paymentId) + ']';
function autoOverpaymentSourceId_(paymentRow) {
  const notes = String(paymentRow[PAYMENT_COLS.NOTES] || '');
  const match = notes.match(/^\[auto-overpayment-from-payment:(\d+)\]$/);
  return match ? parseInt(match[1]) : 0;
}
const isAutoOverpaymentAllocation_ = paymentRow => !!autoOverpaymentSourceId_(paymentRow);
const DEF_METHODS = 'Cash\nBank\nCheque\nOnline';
// list text -> clean names: trimmed, max 40 chars, no dupes, no 'Advance', max 20
function cleanMethods_(v) {
  const seen = new Set();
  return String(v || '').split(/[\n,]/).map(x => x.trim().replace(/^[=+@]+/, '').trim().slice(0, 40)).filter(x => {
    const k = x.toLowerCase();
    if (!x || k === 'advance' || seen.has(k)) return false;
    seen.add(k); return true;
  }).slice(0, 20);
}
function payMethods_() {
  const r = findRowByValue(SHEETS.SETTINGS, 0, 'payment_methods'), l = cleanMethods_(r && r.data[1]);
  return l.length ? l : cleanMethods_(DEF_METHODS);
}
// picked method -> stored label ('' = not in the list)
function methodOf_(m) {
  const k = String(m || '').trim().toLowerCase();
  return k === 'advance' ? 'Advance' : (payMethods_().find(x => x.toLowerCase() === k) || '');
}

function moneyOpeningRecords_(branchId) {
  const bm = branchMap_(), users = {};
  getSheetData(SHEETS.USERS).forEach(r => { users[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
  return getSheetData(SHEETS.MONEY_OPENING_BALANCES)
    .filter(r => r[MONEY_OPENING_COLS.BRANCH_ID] !== '' && (!branchId || brOf_(r[MONEY_OPENING_COLS.BRANCH_ID]) === +branchId))
    .map(r => {
      const amounts = JSON.parse(r[MONEY_OPENING_COLS.AMOUNTS]);
      if (!Array.isArray(amounts) || !amounts.length) throw new Error('Invalid startup amount record for branch ' + r[MONEY_OPENING_COLS.BRANCH_ID]);
      const validAmounts = amounts.map(x => {
        const method = String(x && x.method || '').trim(), amount = Number(x && x.amount);
        if (!method || !Number.isFinite(amount) || amount < 0) throw new Error('Invalid startup amount record for branch ' + r[MONEY_OPENING_COLS.BRANCH_ID]);
        return { method, amount };
      });
      return {
        branch_id: brOf_(r[MONEY_OPENING_COLS.BRANCH_ID]),
        branch_name: brName_(bm, r[MONEY_OPENING_COLS.BRANCH_ID]),
        amounts: validAmounts,
        recorded_by_name: users[r[MONEY_OPENING_COLS.RECORDED_BY]] || 'Unknown',
        recorded_at: iso_(r[MONEY_OPENING_COLS.RECORDED_AT])
      };
    });
}

function moneyBalances_(branchId) {
  const keyOf = m => String(m || '').trim().toLowerCase();
  const balances = Object.create(null);
  const ensure = m => {
    const key = keyOf(m);
    if (!key) return '';
    if (!balances[key]) balances[key] = { method: String(m || '').trim(), balance: 0 };
    return key;
  };
  payMethods_().forEach(ensure);
  const inScope = id => !branchId || brOf_(id) === +branchId;
  moneyOpeningRecords_(branchId).forEach(record => {
    record.amounts.forEach(x => {
      const key = ensure(x.method);
      if (key) balances[key].balance += x.amount;
    });
  });
  const db = docBranches_();
  getSheetData(SHEETS.PAYMENTS).forEach(r => {
    if (r[PAYMENT_COLS.ID] === '' || isAdv_(r)) return;
    const customer = r[PAYMENT_COLS.TYPE] === 'customer';
    const rowBranch = (customer ? db.payment_in : db.payment_out)[r[PAYMENT_COLS.ID]];
    if (!inScope(rowBranch)) return;
    const key = ensure(r[PAYMENT_COLS.METHOD]);
    if (key) balances[key].balance += (customer ? 1 : -1) * (parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0);
    const returned = parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
    if (returned > 0) {
      const returnKey = ensure(r[PAYMENT_COLS.RETURN_METHOD]);
      if (returnKey) balances[returnKey].balance += (customer ? -1 : 1) * returned;
    }
  });
  getSheetData(SHEETS.EXPENSES).forEach(r => {
    if (r[EXP_COLS.ID] === '' || !inScope(r[EXP_COLS.BRANCH_ID])) return;
    const key = ensure(r[EXP_COLS.METHOD]);
    if (key) balances[key].balance -= parseFloat(r[EXP_COLS.AMOUNT]) || 0;
  });
  getSheetData(SHEETS.MONEY_TRANSFERS).forEach(r => {
    if (r[0] === '' || !inScope(r[3])) return;
    const amount = parseFloat(r[6]) || 0;
    const from = ensure(r[4]), to = ensure(r[5]);
    if (from) balances[from].balance -= amount;
    if (to) balances[to].balance += amount;
  });
  return Object.values(balances).map(x => ({ method: x.method, balance: Math.round(x.balance * 100) / 100 }));
}

function getMoneyTransfers_(_branchId) {
  try {
    const bm = branchMap_();
    const branchId = CTX.all ? (parseInt(_branchId) || CTX.br || 0) : CTX.home;
    if (branchId && !bm[branchId]) return { success: false, message: 'Branch not found' };
    const users = {};
    getSheetData(SHEETS.USERS).forEach(r => { users[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
    const startupRecords = moneyOpeningRecords_(branchId);
    const transfers = getSheetData(SHEETS.MONEY_TRANSFERS).filter(r => r[0] !== '' && (!branchId || brOf_(r[3]) === branchId)).map(r => ({
      id: r[0], transfer_number: r[1], date: dateOnly_(r[2]), branch_id: brOf_(r[3]),
      branch_name: brName_(bm, r[3]), from_method: r[4], to_method: r[5],
      amount: parseFloat(r[6]) || 0, notes: r[7] || '',
      created_by_name: users[r[8]] || 'Unknown', created_at: iso_(r[9])
    }));
    return { success: true, data: transfers.reverse(), balances: moneyBalances_(branchId), startup_records: startupRecords };
  } catch (error) {
    console.error('getMoneyTransfers: ' + (error && error.stack || error));
    return { success: false, message: 'Failed to load money transfers and balances' };
  }
}

function setMoneyOpeningBalances_(d) {
  if (!CTX.isAdmin) return deny_();
  const branchId = parseInt(d && d.branch_id);
  const branches = branchMap_(), branch = branches[branchId];
  if (!branch || branch.is_active != 1) return { success: false, message: 'Choose an active branch' };

  const methods = payMethods_(), submitted = new Map();
  if (!Array.isArray(d && d.amounts)) return { success: false, message: 'Enter a startup amount for every payment method' };
  for (const item of d.amounts) {
    const method = String(item && item.method || '').trim().toLowerCase();
    const rawAmount = item && item.amount;
    const amount = Number(rawAmount);
    if (!method || (typeof rawAmount !== 'number' && typeof rawAmount !== 'string') ||
        !Number.isFinite(amount) || amount < 0 || String(rawAmount).trim() === '') {
      return { success: false, message: 'Startup amounts must be valid numbers of zero or more' };
    }
    if (submitted.has(method)) return { success: false, message: 'Each payment method can only be listed once' };
    const rounded = Math.round(amount * 100) / 100;
    if (!Number.isFinite(rounded)) return { success: false, message: 'Startup amount is too large' };
    submitted.set(method, rounded);
  }
  if (submitted.size !== methods.length || methods.some(m => !submitted.has(m.toLowerCase()))) {
    return { success: false, message: 'Payment methods changed. Reload and enter the startup amounts again' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (findRowByValue(SHEETS.MONEY_OPENING_BALANCES, MONEY_OPENING_COLS.BRANCH_ID, branchId)) {
      return { success: false, message: 'Startup amounts for this branch have already been recorded and cannot be changed' };
    }
    const amounts = methods.map(method => ({ method, amount: submitted.get(method.toLowerCase()) }));
    getSheet(SHEETS.MONEY_OPENING_BALANCES).appendRow([
      branchId, JSON.stringify(amounts), CTX.id, getCurrentTimestamp()
    ]);
    logActivity(CTX.id, 'CREATE', 'Money_Opening_Balances', branchId);
    return { success: true, message: 'Startup amounts recorded for ' + branch.name };
  } finally { lock.releaseLock(); }
}

function addMoneyTransfer_(d) {
  const amount = Math.round((parseFloat(d && d.amount) || 0) * 100) / 100;
  const from = methodOf_(d && d.from_method), to = methodOf_(d && d.to_method);
  if (!from || !to || from === 'Advance' || to === 'Advance') return { success: false, message: 'Pick two payment methods from the list' };
  if (from.toLowerCase() === to.toLowerCase()) return { success: false, message: 'Choose two different payment methods' };
  if (!Number.isFinite(amount) || amount <= 0) return { success: false, message: 'Amount must be greater than zero' };
  const branches = branchMap_();
  const branchId = CTX.all ? (parseInt(d.branch_id) || CTX.br || CTX.home) : CTX.home;
  if (!branches[branchId] || branches[branchId].is_active != 1) return { success: false, message: 'Choose an active branch' };
  if (!CTX.all && branchId !== CTX.home) return deny_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const source = moneyBalances_(branchId).find(x => x.method.toLowerCase() === from.toLowerCase());
    const available = source ? source.balance : 0;
    if (available + 0.000001 < amount) {
      return { success: false, message: 'Insufficient ' + from + ' balance. Available: ' + available.toFixed(2) };
    }
    const id = getNextId(SHEETS.MONEY_TRANSFERS);
    const number = getNextAutoNumber(SHEETS.MONEY_TRANSFERS, 1, 'MTR');
    const notes = String(d.notes || '').trim().replace(/^[=+@]/, '').slice(0, 500);
    getSheet(SHEETS.MONEY_TRANSFERS).appendRow([
      id, number, d.date || getCurrentTimestamp(), branchId, from, to, amount,
      notes, CTX.id, getCurrentTimestamp()
    ]);
    logActivity(CTX.id, 'CREATE', 'Money_Transfers', id);
    return { success: true, message: 'Transfer ' + number + ' recorded' };
  } finally { lock.releaseLock(); }
}

function deleteMoneyTransfer_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const hit = findRowByValue(SHEETS.MONEY_TRANSFERS, 0, parseInt(id));
    if (!hit) return { success: false, message: 'Money transfer not found' };
    if (!CTX.all && brOf_(hit.data[3]) !== CTX.home) return deny_();
    const amount = parseFloat(hit.data[6]) || 0;
    const destination = moneyBalances_(brOf_(hit.data[3])).find(x => x.method.toLowerCase() === String(hit.data[5]).toLowerCase());
    if (!destination || destination.balance + 0.000001 < amount) {
      return { success: false, message: 'Cannot undo: the destination method no longer has enough balance' };
    }
    getSheet(SHEETS.MONEY_TRANSFERS).deleteRow(hit.row);
    logActivity(CTX.id, 'DELETE', 'Money_Transfers', parseInt(id));
    return { success: true, message: 'Money transfer undone' };
  } finally { lock.releaseLock(); }
}

// unused overpayment: paid over each doc's total, less advance already spent
function advanceAvail_(type, partyId) {
  const cust = type === 'customer';
  const docs = cust ? getSheetData(SHEETS.INVOICES).filter(r => r[INV_COLS.CUSTOMER_ID] == partyId) : getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => r[PO_COLS.SUPPLIER_ID] == partyId);
  const tot = new Map(docs.map(r => [String(r[0]), parseFloat(r[cust ? INV_COLS.TOTAL_AMOUNT : PO_COLS.TOTAL_AMOUNT]) || 0])), paid = new Map();
  let used = 0, extra = 0, returned = 0;
  getSheetData(SHEETS.PAYMENTS).forEach(r => {
    const k = String(r[PAYMENT_COLS.REFERENCE_ID]), a = parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0;
    if (r[PAYMENT_COLS.TYPE] !== type || !tot.has(k)) return;
    if (isAdv_(r)) used += a;
    else returned += parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
    paid.set(k, (paid.get(k) || 0) + a);
  });
  paid.forEach((v, k) => { extra += Math.max(0, v - tot.get(k)); });
  return Math.max(0, Math.round((extra - used - returned) * 100) / 100);
}

// + = customer owes us / we owe supplier, - = they hold credit with us / we paid supplier ahead
function partyBalance_(type, id) {
  const st = cid => { const r = getCustomerStatement_(cid); return r.success ? r.summary.balance : 0; };
  if (type === 'customer') return st(id);
  const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(id));
  if (!sup) return 0;
  const cid = parseInt(sup.data[SUP_COLS.CUSTOMER_ID]) || 0;
  if (cid) return -st(cid); // same party both ways
  const pos = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => r[PO_COLS.SUPPLIER_ID] == id && r[PO_COLS.STATUS] !== 'cancelled'), ids = new Set(pos.map(r => String(r[PO_COLS.ID])));
  const paid = getSheetData(SHEETS.PAYMENTS).filter(r => r[PAYMENT_COLS.TYPE] === 'supplier' && ids.has(String(r[PAYMENT_COLS.REFERENCE_ID])) && !isAdv_(r))
    .reduce((t, r) => t + (parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0), 0);
  const returned = getSheetData(SHEETS.PAYMENTS).filter(r => r[PAYMENT_COLS.TYPE] === 'supplier' && ids.has(String(r[PAYMENT_COLS.REFERENCE_ID])))
    .reduce((t, r) => t + (parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0), 0);
  return (parseFloat(sup.data[SUP_COLS.OPENING_BALANCE]) || 0) + pos.reduce((t, r) => t + (parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0), 0) - paid + returned;
}
function getPartyBalance_(type, id) {
  const sup = type === 'supplier';
  if (sup ? !can_('purchaseOrders', 'v') : !(can_('invoices', 'v') || can_('payments', 'v'))) return deny_();
  if (!parseInt(id)) return { success: true, balance: 0, advance: 0 };
  return { success: true, balance: Math.round(partyBalance_(sup ? 'supplier' : 'customer', id) * 100) / 100, advance: advanceAvail_(sup ? 'supplier' : 'customer', id) };
}

function getPayments_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.PAYMENTS);
    const users = getSheetData(SHEETS.USERS);
    const userMap = {};
    users.forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });

    const db = CTX && CTX.br ? docBranches_() : null;
    let payments = data.map(row => {
      const autoSourceId = autoOverpaymentSourceId_(row);
      return {
        id: row[PAYMENT_COLS.ID],
        type: row[PAYMENT_COLS.TYPE],
        reference_id: row[PAYMENT_COLS.REFERENCE_ID],
        reference_number: row[PAYMENT_COLS.REFERENCE_NUMBER],
        amount: row[PAYMENT_COLS.AMOUNT],
        method: row[PAYMENT_COLS.METHOD],
        return_amount: parseFloat(row[PAYMENT_COLS.RETURN_AMOUNT]) || 0,
        return_reason: row[PAYMENT_COLS.RETURN_REASON] || '',
        return_method: row[PAYMENT_COLS.RETURN_METHOD] || '',
        date: dateOnly_(row[PAYMENT_COLS.DATE]),
        notes: autoSourceId ? 'Automatically applied from payment #' + autoSourceId : row[PAYMENT_COLS.NOTES],
        auto_overpayment: !!autoSourceId,
        created_by: row[PAYMENT_COLS.CREATED_BY],
        created_by_name: userMap[row[PAYMENT_COLS.CREATED_BY]] || 'Unknown',
        created_at: row[PAYMENT_COLS.CREATED] instanceof Date ? row[PAYMENT_COLS.CREATED].toISOString() : row[PAYMENT_COLS.CREATED]
      };
    }).filter(p => !db || (p.type === 'customer' ? db.payment_in : db.payment_out)[p.id] === CTX.br); // branch of its invoice / PO

    // supplier payments only for purchase-order roles
    if (!can_('purchaseOrders', 'v')) payments = payments.filter(p => p.type === 'customer');

    const invoiceMap = new Map(getSheetData(SHEETS.INVOICES).map(row => [String(row[INV_COLS.ID]), row]));
    const creditApprovals = getSheetData(SHEETS.CUSTOMER_CREDITS)
      .filter(row => inBr_(row[CUSTOMER_CREDIT_COLS.BRANCH_ID]))
      .map(row => {
        const invoice = invoiceMap.get(String(row[CUSTOMER_CREDIT_COLS.INVOICE_ID]));
        return {
          id: 'CR-' + row[CUSTOMER_CREDIT_COLS.ID],
          type: 'customer',
          record_kind: 'credit_approval',
          reference_id: row[CUSTOMER_CREDIT_COLS.INVOICE_ID],
          reference_number: invoice ? invoice[INV_COLS.INV_NUMBER] : 'Invoice #' + row[CUSTOMER_CREDIT_COLS.INVOICE_ID],
          amount: row[CUSTOMER_CREDIT_COLS.AMOUNT],
          method: 'Credit',
          return_amount: 0,
          return_reason: '',
          return_method: '',
          date: dateOnly_(row[CUSTOMER_CREDIT_COLS.DATE]),
          notes: row[CUSTOMER_CREDIT_COLS.NOTES] || 'Credit approved; invoice remains due',
          created_by: row[CUSTOMER_CREDIT_COLS.CREATED_BY],
          created_by_name: userMap[row[CUSTOMER_CREDIT_COLS.CREATED_BY]] || 'Unknown',
          created_at: row[CUSTOMER_CREDIT_COLS.CREATED] instanceof Date ? row[CUSTOMER_CREDIT_COLS.CREATED].toISOString() : row[CUSTOMER_CREDIT_COLS.CREATED]
        };
      });
    payments = payments.concat(creditApprovals);

    return { success: true, data: payments.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load payments' };
  }
}

function addPayment_(payData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { type, reference_id, amount, method, date, notes } = payData;
    if (!type || !reference_id || !amount) {
      return { success: false, message: 'Type, reference, and amount are required' };
    }
    if (parseFloat(amount) <= 0) return { success: false, message: 'Amount must be greater than 0' };
    if (type !== 'customer' && !can_('purchaseOrders', 'v')) return deny_();

    const m = methodOf_(method);
    if (!m) return { success: false, message: 'Pick a payment method from the list' };
    const sheet = getSheet(SHEETS.PAYMENTS);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.PAYMENTS);
      let refNumber = '';
      let partyName = '';
      let due = 0, partyId = 0;

      if (type === 'customer') {
        const inv = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(reference_id));
        if (!inv) return { success: false, message: 'Invoice not found' };
        refNumber = inv.data[INV_COLS.INV_NUMBER];
        partyName = getCustomerNameById(inv.data[INV_COLS.CUSTOMER_ID]);
        due = parseFloat(inv.data[INV_COLS.DUE_AMOUNT]) || 0; partyId = inv.data[INV_COLS.CUSTOMER_ID];
      } else if (type === 'supplier') {
        const po = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(reference_id));
        if (!po) return { success: false, message: 'Purchase order not found' };
        refNumber = po.data[PO_COLS.PO_NUMBER];
        partyName = getSupplierNameById(po.data[PO_COLS.SUPPLIER_ID]);
        due = parseFloat(po.data[PO_COLS.DUE_AMOUNT]) || 0; partyId = po.data[PO_COLS.SUPPLIER_ID];
      }
      // over the due = advance kept for the party; advance spends it, up to the due only
      const amt = Number(amount);
      if (!Number.isFinite(amt) || amt <= 0) return { success: false, message: 'Amount must be greater than 0' };
      const extra = Math.max(0, Math.round((amt - due) * 100) / 100), adv = m === 'Advance';
      if (adv && extra > 0) return { success: false, message: 'Advance can pay up to the due amount (' + due.toFixed(2) + ')' };
      if (adv && amt > advanceAvail_(type, partyId) + 0.001) return { success: false, message: 'Only ' + advanceAvail_(type, partyId).toFixed(2) + ' advance is available for ' + partyName };
      const returned = paymentReturnDetails_(payData, amt, extra, '', m);
      if (!returned.success) return returned;

      const paymentRow = [
        newId,
        type,
        parseInt(reference_id),
        refNumber,
        amt,
        m,
        date || getCurrentTimestamp(),
        notes || '',
        parseInt(userId),
        getCurrentTimestamp(),
        returned.data.amount,
        returned.data.reason,
        returned.data.method
      ];
      sheet.appendRow(paymentRow);

      const note = extra ? ' (overpayment ' + extra.toFixed(2) + ')' : '';
      if (type === 'customer') {
        updateInvoiceDueAmount(reference_id);
        writePaymentLedgerEntries_(paymentRow, partyName, 'Payment received' + note);
        const applied = applyCustomerOverpaymentToOverdue_(paymentRow, partyId, reference_id, extra - returned.data.amount);
        const remainingAdvance = Math.max(0, extra - returned.data.amount - applied);
        const details = [];
        if (returned.data.amount) details.push(returned.data.amount.toFixed(2) + ' returned via ' + returned.data.method);
        if (applied) details.push(applied.toFixed(2) + ' automatically applied to overdue invoices');
        if (remainingAdvance) details.push(remainingAdvance.toFixed(2) + ' remains as advance for ' + partyName);
        logActivity(userId, 'CREATE', 'Payments', newId);
        return { success: true, message: details.length ? 'Payment recorded. ' + details.join('; ') + '.' : 'Payment recorded successfully' };
      } else if (type === 'supplier') {
        updatePODueAmount(reference_id);
        writePaymentLedgerEntries_(paymentRow, partyName, 'Payment made to supplier' + note);
      }

      logActivity(userId, 'CREATE', 'Payments', newId);
      const remainingAdvance = Math.max(0, extra - returned.data.amount);
      const message = extra
        ? 'Payment recorded. ' + (returned.data.amount ? returned.data.amount.toFixed(2) + ' returned via ' + returned.data.method + '; ' : '') +
          remainingAdvance.toFixed(2) + ' remains as advance for ' + partyName + '.'
        : 'Payment recorded successfully';
      return { success: true, message };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to record payment' };
  }
}

function updatePayment_(payData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, amount, method, date, notes } = payData;
    const amt = Number(amount);
    if (!Number.isFinite(amt) || amt <= 0) return { success: false, message: 'Amount must be greater than 0' };

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
    const result = findRowByValue(SHEETS.PAYMENTS, PAYMENT_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Payment not found' };
    if (isAutoOverpaymentAllocation_(result.data)) return { success: false, message: 'Automatically applied overdue payments cannot be edited directly' };

    const type = result.data[PAYMENT_COLS.TYPE];
    const refId = result.data[PAYMENT_COLS.REFERENCE_ID];
    if (type !== 'customer' && !can_('purchaseOrders', 'v')) return deny_();

    // overpayment check: calc remaining due excluding this payment
    const otherPay = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(refId))
      .filter(p => p.data[PAYMENT_COLS.TYPE] === type && p.data[PAYMENT_COLS.ID] != parseInt(id));
    const otherPaid = otherPay.reduce((sum, p) => sum + (parseFloat(p.data[PAYMENT_COLS.AMOUNT]) || 0), 0);

    const old = result.data[PAYMENT_COLS.METHOD], m = !method ? old : (methodOf_(method) || (String(method).toLowerCase() === String(old).toLowerCase() ? old : ''));
    if (!m) return { success: false, message: 'Pick a payment method from the list' };
    const doc = type === 'customer' ? findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(refId)) : findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(refId));
    if (!doc) return { success: false, message: type === 'customer' ? 'Invoice not found' : 'Purchase order not found' };
    const total = parseFloat(doc.data[type === 'customer' ? INV_COLS.TOTAL_AMOUNT : PO_COLS.TOTAL_AMOUNT]) || 0;
    const dueWithoutPayment = Math.max(0, total - otherPaid);
    const extra = Math.max(0, Math.round((amt - dueWithoutPayment) * 100) / 100);
    const returned = paymentReturnDetails_(payData, amt, extra, result.data[PAYMENT_COLS.RETURN_METHOD], m);
    if (!returned.success) return returned;
    // over the due is fine (becomes advance); advance itself only up to the due + what is free
    if (String(m).toLowerCase() === 'advance') {
      const maxDue = total - otherPaid;
      const free = advanceAvail_(type, doc.data[type === 'customer' ? INV_COLS.CUSTOMER_ID : PO_COLS.SUPPLIER_ID]) + (isAdv_(result.data) ? parseFloat(result.data[PAYMENT_COLS.AMOUNT]) || 0 : 0);
      if (amt > maxDue + 0.001) return { success: false, message: 'Advance can pay up to the remaining due (' + maxDue.toFixed(2) + ')' };
      if (amt > free + 0.001) return { success: false, message: 'Only ' + free.toFixed(2) + ' advance is available' };
    }

    removeAutoOverpaymentAllocations_(id);
    const sheet = getSheet(SHEETS.PAYMENTS);
    const row = result.data.slice();
    while (row.length <= PAYMENT_COLS.RETURN_METHOD) row.push('');
    row[PAYMENT_COLS.AMOUNT] = amt;
    row[PAYMENT_COLS.METHOD] = m;
    row[PAYMENT_COLS.DATE] = date || row[PAYMENT_COLS.DATE];
    row[PAYMENT_COLS.NOTES] = notes !== undefined ? notes : row[PAYMENT_COLS.NOTES];
    row[PAYMENT_COLS.RETURN_AMOUNT] = returned.data.amount;
    row[PAYMENT_COLS.RETURN_REASON] = returned.data.reason;
    row[PAYMENT_COLS.RETURN_METHOD] = returned.data.method;
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

    // recalc due
    if (type === 'customer') updateInvoiceDueAmount(refId);
    else updatePODueAmount(refId);

    // update ledger
    deletePaymentLedgerEntries_(id);
    let partyName = '';
    if (type === 'customer') { const inv = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(refId)); if (inv) partyName = getCustomerNameById(inv.data[INV_COLS.CUSTOMER_ID]); }
    else { const po = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(refId)); if (po) partyName = getSupplierNameById(po.data[PO_COLS.SUPPLIER_ID]); }
    writePaymentLedgerEntries_(row, partyName, 'Payment updated');

    logActivity(userId, 'UPDATE', 'Payments', parseInt(id));
    if (type === 'customer') {
      const customerId = doc.data[INV_COLS.CUSTOMER_ID];
      const applied = String(m).toLowerCase() === 'advance' ? 0 : applyCustomerOverpaymentToOverdue_(row, customerId, refId, extra - returned.data.amount);
      const remainingAdvance = Math.max(0, extra - returned.data.amount - applied);
      const details = [];
      if (returned.data.amount) details.push(returned.data.amount.toFixed(2) + ' returned via ' + returned.data.method);
      if (applied) details.push(applied.toFixed(2) + ' automatically applied to overdue invoices');
      if (remainingAdvance) details.push(remainingAdvance.toFixed(2) + ' remains as advance');
      return { success: true, message: details.length ? 'Payment updated. ' + details.join('; ') + '.' : 'Payment updated successfully' };
    }
    return { success: true, message: returned.data.amount ? 'Payment updated. ' + returned.data.amount.toFixed(2) + ' returned via ' + returned.data.method + '.' : 'Payment updated successfully' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, message: 'Failed to update payment' };
  }
}

function deletePayment_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.PAYMENTS, PAYMENT_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Payment not found' };
    if (isAutoOverpaymentAllocation_(result.data)) return { success: false, message: 'Automatically applied overdue payments cannot be deleted directly' };

    const type = result.data[PAYMENT_COLS.TYPE];
    const refId = result.data[PAYMENT_COLS.REFERENCE_ID];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      removeAutoOverpaymentAllocations_(id);
      const source = findRowByValue(SHEETS.PAYMENTS, PAYMENT_COLS.ID, parseInt(id));
      if (!source) return { success: false, message: 'Payment not found' };
      getSheet(SHEETS.PAYMENTS).deleteRow(source.row);

      // recalc due
      if (type === 'customer') updateInvoiceDueAmount(refId);
      else updatePODueAmount(refId);

      deletePaymentLedgerEntries_(id);

      logActivity(userId, 'DELETE', 'Payments', parseInt(id));
      return { success: true, message: 'Payment deleted successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to delete payment' };
  }
}

// ==================== LEDGER ====================

function getLedger_(_u, _r, filters) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.LEDGER);
    let entries = data.map(row => ({
      id: row[LEDGER_COLS.ID],
      date: dateOnly_(row[LEDGER_COLS.DATE]),
      type: row[LEDGER_COLS.TYPE],
      reference_id: row[LEDGER_COLS.REFERENCE_ID],
      reference_number: row[LEDGER_COLS.REFERENCE_NUMBER],
      party_name: row[LEDGER_COLS.PARTY_NAME],
      debit: row[LEDGER_COLS.DEBIT],
      credit: row[LEDGER_COLS.CREDIT],
      balance: row[LEDGER_COLS.BALANCE],
      notes: row[LEDGER_COLS.NOTES],
      created_at: row[LEDGER_COLS.CREATED] instanceof Date ? row[LEDGER_COLS.CREATED].toISOString() : row[LEDGER_COLS.CREATED]
    }));

    if (CTX && CTX.br) { // branch view: rows whose doc is in this branch, balance re-run over them
      const db = docBranches_();
      entries = entries.filter(e => db[e.type] && db[e.type][e.reference_id] === CTX.br);
      let bal = 0;
      entries.forEach(e => { bal += (parseFloat(e.debit) || 0) - (parseFloat(e.credit) || 0); e.balance = bal; });
    }

    if (filters) {
      if (filters.date_from) {
        const from = dateOnly_(filters.date_from);
        entries = entries.filter(e => e.date >= from);
      }
      if (filters.date_to) {
        const to = dateOnly_(filters.date_to);
        entries = entries.filter(e => e.date <= to);
      }
    }

    return { success: true, data: entries.reverse() };
  } catch (error) {
    return { success: false, message: 'Failed to load ledger' };
  }
}

// party ledger = the statement (customer + linked supplier) in ledger-row shape
function getCustomerLedger_(customerId) {
  const st = getCustomerStatement_(customerId);
  if (!st.success) return st;
  const T = { 'Invoice': ['invoice', 'Sale'], 'Payment': ['payment_in', 'Received from party'], 'Return': ['return', 'Goods returned'],
    'Purchase': ['purchase', 'Bought from party'], 'Paid to Party': ['payment_out', 'Paid to party'],
    'Refund to Party': ['payment_refund_out', 'Refund paid to party'], 'Refund from Party': ['payment_refund_in', 'Refund received from party'],
    'Opening Balance': ['opening', 'Opening balance'] };
  return { success: true, customerName: st.customer.name, summary: st.summary, data: st.transactions.map(t => ({
    date: t.date, type: (T[t.type] || [t.type])[0], reference_number: t.ref, debit: t.debit, credit: t.credit, balance: t.balance, notes: (T[t.type] || [t.type, ''])[1] })) };
}

function getSupplierHistory_(supplierId) {
  try {
    const supResult = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(supplierId));
    if (!supResult) return { success: false, message: 'Supplier not found' };
    const supplierName = supResult.data[SUP_COLS.NAME];
    const poData = getSheetData(SHEETS.PURCHASE_ORDERS);
    const orders = poData.filter(row => parseInt(row[PO_COLS.SUPPLIER_ID]) === parseInt(supplierId)).map(row => ({
      id: row[PO_COLS.ID],
      po_number: row[PO_COLS.PO_NUMBER],
      date: dateOnly_(row[PO_COLS.DATE]),
      status: row[PO_COLS.STATUS],
      total_amount: parseFloat(row[PO_COLS.TOTAL_AMOUNT] || 0),
      paid_amount: parseFloat(row[PO_COLS.PAID_AMOUNT] || 0),
      due_amount: parseFloat(row[PO_COLS.DUE_AMOUNT] || 0)
    }));
    const totalPurchases = orders.reduce((sum, o) => sum + o.total_amount, 0);
    const totalPaid = orders.reduce((sum, o) => sum + o.paid_amount, 0);
    const totalDue = orders.reduce((sum, o) => sum + o.due_amount, 0);
    return { success: true, data: orders, supplierName: supplierName, linkedCustomerId: parseInt(supResult.data[SUP_COLS.CUSTOMER_ID]) || 0, summary: { totalPurchases, totalPaid, totalDue } };
  } catch (error) {
    return { success: false, message: 'Failed to load supplier history' };
  }
}

// ==================== INVOICE UPDATE/DELETE ====================

function updateInvoice_(invData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, customer_id, date, discount, notes, items, due_date, payment_terms, shipping, reference, billing_address, branch_id } = invData;
    if (!customer_id || !items || items.length === 0) return { success: false, message: 'Customer and at least one item are required' };
    if (!validLineQuantities_(items)) return { success: false, message: 'Each invoice item must have a quantity greater than 0' };

    const result = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Invoice not found' };
    if (!inBr_(result.data[INV_COLS.BRANCH_ID])) return deny_();
    if (!can_('allUsers', 'v') && parseInt(result.data[INV_COLS.CREATED_BY]) !== parseInt(userId)) return { success: false, message: 'You can only edit your own invoices' };

    const existingPay = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(id)).filter(p => p.data[PAYMENT_COLS.TYPE] === 'customer');
    if (existingPay.length > 0) return { success: false, message: 'Cannot edit: invoice has payments recorded' };

    const invType = result.data[INV_COLS.INV_TYPE] || 'invoice';
    const affectsStock = (invType === 'invoice');
    const discountVal = can_('discount', 'v') ? (parseFloat(discount) || 0) : 0;
    const shippingVal = parseFloat(shipping) || 0;
    const oldBid = brOf_(result.data[INV_COLS.BRANCH_ID]), bid = CTX.all && branch_id ? wBr_(branch_id) : oldBid;
    const lines = normLines_(items, prodMap_());
    if (!lines) return { success: false, message: 'Product not found' };
    const serviceCategories = serviceCategoryIds_();
    const stockLines = stockableInvoiceLines_(lines, serviceCategories);

    // get customer state for GST
    const cust = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(customer_id));
    const custState = cust ? (cust.data[CUST_COLS.STATE] || '') : '';

    const sheet = getSheet(SHEETS.INVOICES);
    const itemSheet = getSheet(SHEETS.INVOICE_ITEMS);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      // old lines go back first (same branch), then the new lines must fit
      const oldItems = findAllRowsByValue(SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.INVOICE_ID, parseInt(id));
      const oldQ = invoiceQtyByProd_(oldItems.map(o => o.data), serviceCategories);
      const bs = affectsStock ? bsRead_() : null;
      const short = affectsStock ? stockShort_(stockLines, bid, bs, bid === oldBid ? oldQ : null) : '';
      if (short) return { success: false, message: short };

      oldItems.sort((a, b) => b.row - a.row).forEach(oi => itemSheet.deleteRow(oi.row));
      const t = invLines_(lines, parseInt(id), custState);
      const totalAmount = t.subtotal - discountVal + t.tax + shippingVal;

      const row = result.data.slice();
      while (row.length <= INV_COLS.BRANCH_ID) row.push('');
      row[INV_COLS.CUSTOMER_ID] = parseInt(customer_id);
      row[INV_COLS.DATE] = date || row[INV_COLS.DATE];
      row[INV_COLS.SUBTOTAL] = t.subtotal;
      row[INV_COLS.DISCOUNT] = discountVal;
      row[INV_COLS.TOTAL_AMOUNT] = totalAmount;
      row[INV_COLS.PAID_AMOUNT] = 0;
      row[INV_COLS.DUE_AMOUNT] = totalAmount;
      row[INV_COLS.STATUS] = 'pending';
      row[INV_COLS.NOTES] = notes || '';
      row[INV_COLS.DUE_DATE] = due_date || '';
      row[INV_COLS.PAYMENT_TERMS] = payment_terms || '';
      row[INV_COLS.TAX_AMOUNT] = t.tax;
      row[INV_COLS.SHIPPING] = shippingVal;
      row[INV_COLS.REFERENCE] = reference || '';
      row[INV_COLS.BILLING_ADDRESS] = billing_address || '';
      row[INV_COLS.SGST_AMOUNT] = t.sgst;
      row[INV_COLS.CGST_AMOUNT] = t.cgst;
      row[INV_COLS.IGST_AMOUNT] = t.igst;
      row[INV_COLS.BRANCH_ID] = bid;
      sheet.getRange(result.row, 1, 1, row.length).setValues([row]);

      if (t.rows.length > 0) itemSheet.getRange(itemSheet.getLastRow() + 1, 1, t.rows.length, t.rows[0].length).setValues(t.rows);

      if (affectsStock) moveStock_(movesOf_(oldQ, oldBid, 1).concat(movesOf_(invoiceQtyByProd_(t.rows, serviceCategories), bid, -1)), bs);

      // update ledger
      const ledgerData = getSheetData(SHEETS.LEDGER);
      const ledgerSheet = getSheet(SHEETS.LEDGER);
      for (let i = ledgerData.length - 1; i >= 0; i--) {
        if (ledgerData[i][LEDGER_COLS.TYPE] === 'invoice' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(id)) { ledgerSheet.deleteRow(i + 2); break; }
      }
      if (affectsStock) createLedgerEntry('invoice', parseInt(id), row[INV_COLS.INV_NUMBER], getCustomerNameById(customer_id), 0, totalAmount, 'Invoice updated');

      logActivity(userId, 'UPDATE', 'Invoices', parseInt(id));
      return { success: true, message: 'Invoice updated successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to update invoice' };
  }
}

function deleteInvoice_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Invoice not found' };
    if (!inBr_(result.data[INV_COLS.BRANCH_ID])) return deny_();

    // block if payments exist
    const payments = findAllRowsByValue(SHEETS.PAYMENTS, PAYMENT_COLS.REFERENCE_ID, parseInt(id)).filter(p => p.data[PAYMENT_COLS.TYPE] === 'customer');
    if (payments.length > 0) return { success: false, message: 'Cannot delete: invoice has payments. Delete payments first.' };

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      // restore stock (real invoices only) to the invoice's branch
      const items = findAllRowsByValue(SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.INVOICE_ID, parseInt(id));
      if ((result.data[INV_COLS.INV_TYPE] || 'invoice') === 'invoice')
        moveStock_(movesOf_(invoiceQtyByProd_(items.map(i => i.data), serviceCategoryIds_()), brOf_(result.data[INV_COLS.BRANCH_ID]), 1));

      // delete invoice items bottom-to-top
      const itemSheet = getSheet(SHEETS.INVOICE_ITEMS);
      items.sort((a, b) => b.row - a.row).forEach(item => itemSheet.deleteRow(item.row));

      // delete ledger entries for this invoice
      const ledgerData = getSheetData(SHEETS.LEDGER);
      const ledgerSheet = getSheet(SHEETS.LEDGER);
      for (let i = ledgerData.length - 1; i >= 0; i--) {
        if (ledgerData[i][LEDGER_COLS.TYPE] === 'invoice' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(id)) ledgerSheet.deleteRow(i + 2);
      }

      // delete invoice
      getSheet(SHEETS.INVOICES).deleteRow(result.row);

      logActivity(userId, 'DELETE', 'Invoices', parseInt(id));
      return { success: true, message: 'Invoice deleted successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) {
    return { success: false, message: 'Failed to delete invoice' };
  }
}

// ==================== DASHBOARD STATS ====================

function getDashboardStats_(_u, _r, dateFrom, dateTo) { let userId = CTX.id, role = CTX.role;
  try {
    const users = getSheetData(SHEETS.USERS);
    const categories = getSheetData(SHEETS.CATEGORIES);
    const suppliers = getSheetData(SHEETS.SUPPLIERS);
    const products = getSheetData(SHEETS.PRODUCTS);
    const customers = getSheetData(SHEETS.CUSTOMERS);
    const allInvoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
    const allPOs = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => inBr_(r[PO_COLS.BRANCH_ID]));

    // date range filter
    const df = dateFrom ? dateOnly_(dateFrom) : '', dt = dateTo ? dateOnly_(dateTo) : '';
    const filterDate = (rows, col) => rows.filter(r => { const d = dateOnly_(r[col]); return !!d && (!df || d >= df) && (!dt || d <= dt); });
    const invoices = (df || dt) ? filterDate(allInvoices, INV_COLS.DATE) : allInvoices;
    const purchaseOrders = (df || dt) ? filterDate(allPOs, PO_COLS.DATE) : allPOs;
    const invIds = new Set(invoices.map(r => String(r[INV_COLS.ID])));
    const invoiceItems = getSheetData(SHEETS.INVOICE_ITEMS).filter(r => invIds.has(String(r[INV_ITEM_COLS.INVOICE_ID])));
    const db = CTX && CTX.br ? docBranches_() : null;
    const paymentsData = getSheetData(SHEETS.PAYMENTS).filter(r => !db || (r[PAYMENT_COLS.TYPE] === 'customer' ? db.payment_in : db.payment_out)[r[PAYMENT_COLS.ID]] === CTX.br);
    const allExpenses = getSheetData(SHEETS.EXPENSES).filter(r => inBr_(r[EXP_COLS.BRANCH_ID]));
    const expenses = (df || dt) ? filterDate(allExpenses, EXP_COLS.DATE) : allExpenses;
    const totalExpenses = expenses.reduce((sum, r) => sum + (parseFloat(r[EXP_COLS.AMOUNT]) || 0), 0);

    const totalUsers = users.length;
    const activeUsers = users.filter(r => r[USER_COLS.IS_ACTIVE] == 1).length;
    const totalCategories = categories.length;
    const activeCategories = categories.filter(r => r[CAT_COLS.IS_ACTIVE] == 1).length;
    const totalSuppliers = suppliers.length;
    const activeSuppliers = suppliers.filter(r => r[SUP_COLS.IS_ACTIVE] == 1).length;
    const totalBalance = suppliers.reduce((sum, r) => sum + (parseFloat(r[SUP_COLS.OPENING_BALANCE]) || 0), 0);
    const totalProducts = products.filter(r => r[PROD_COLS.IS_ACTIVE] == 1).length;
    const totalCustomers = customers.filter(r => r[CUST_COLS.IS_ACTIVE] == 1).length;
    const totalSales = invoices.reduce((sum, r) => sum + (parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0), 0);
    const totalPurchases = purchaseOrders.reduce((sum, r) => sum + (parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0), 0);
    const receivables = invoices.reduce((sum, r) => sum + (parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0), 0);
    const payables = purchaseOrders.reduce((sum, r) => sum + (parseFloat(r[PO_COLS.DUE_AMOUNT]) || 0), 0);
    const bs = bsRead_();
    const serviceCategories = serviceCategoryIds_();
    const lowStockCount = products.filter(r => r[PROD_COLS.IS_ACTIVE] == 1 && !isServiceProductRow_(r, serviceCategories) && viewQty_(bs, r) <= (parseFloat(r[PROD_COLS.REORDER_LEVEL]) || 0)).length;

    // Monthly stats (last 7 months)
    const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const nowParts = Utilities.formatDate(new Date(), sheetTimeZone_(), 'yyyy-MM').split('-').map(Number);
    const monthlyStats = [];

    for (let i = 6; i >= 0; i--) {
      const d = new Date(Date.UTC(nowParts[0], nowParts[1] - 1 - i, 1));
      const month = d.getUTCMonth();
      const monthKey = d.toISOString().slice(0, 7);
      const monthSales = invoices.filter(r => dateOnly_(r[INV_COLS.DATE]).slice(0, 7) === monthKey)
        .reduce((sum, r) => sum + (parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0), 0);
      const monthPurchases = purchaseOrders.filter(r => dateOnly_(r[PO_COLS.DATE]).slice(0, 7) === monthKey)
        .reduce((sum, r) => sum + (parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0), 0);

      monthlyStats.push({
        month: monthNames[month],
        sales: monthSales,
        purchases: monthPurchases
      });
    }

    // users per role
    const roleStats = rolesCached_().map(x => ({ role: x.label, count: users.filter(r => String(r[USER_COLS.ROLE]) === x.key).length }));

    // invoice status breakdown
    const invoiceStatus = { paid: 0, partial: 0, pending: 0, cancelled: 0 };
    invoices.forEach(r => { const s = r[INV_COLS.STATUS]; if (invoiceStatus[s] !== undefined) invoiceStatus[s]++; });

    // top 5 products by revenue
    const prodRevMap = {};
    invoiceItems.forEach(r => { prodRevMap[r[INV_ITEM_COLS.PRODUCT_ID]] = (prodRevMap[r[INV_ITEM_COLS.PRODUCT_ID]] || 0) + (parseFloat(r[INV_ITEM_COLS.TOTAL]) || 0); });
    const prodNameMap = {};
    products.forEach(r => { prodNameMap[r[PROD_COLS.ID]] = r[PROD_COLS.NAME]; });
    const topProducts = Object.entries(prodRevMap).map(([id, total]) => ({ name: prodNameMap[id] || 'Unknown', total })).sort((a, b) => b.total - a.total).slice(0, 5);

    // payment methods distribution
    const paymentMethods = {};
    paymentsData.forEach(r => { if (isAdv_(r)) return; const m = String(r[PAYMENT_COLS.METHOD] || 'cash').trim().toLowerCase(); paymentMethods[m] = (paymentMethods[m] || 0) + (parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0); });

    // category-wise sales
    const prodCatIdMap = {};
    products.forEach(r => { prodCatIdMap[r[PROD_COLS.ID]] = r[PROD_COLS.CATEGORY_ID]; });
    const catNameMap = {};
    categories.forEach(r => { catNameMap[r[CAT_COLS.ID]] = r[CAT_COLS.NAME]; });
    const categorySales = {};
    invoiceItems.forEach(r => { const cn = catNameMap[prodCatIdMap[r[INV_ITEM_COLS.PRODUCT_ID]]] || 'Other'; categorySales[cn] = (categorySales[cn] || 0) + (parseFloat(r[INV_ITEM_COLS.TOTAL]) || 0); });

    const startupAmounts = {};
    moneyOpeningRecords_(CTX.br || 0).forEach(record => record.amounts.forEach(x => {
      const method = String(x.method || '').trim().toLowerCase();
      startupAmounts[method] = (startupAmounts[method] || 0) + (parseFloat(x.amount) || 0);
    }));
    const stats = {
      totalProducts, totalCustomers, totalSales, totalPurchases,
      receivables, payables, creditApproved: customerCreditTotal_(df, dt),
      lowStockCount, cashBalances: moneyBalances_(CTX.br || 0), startupAmounts,
      startupAmount: Object.values(startupAmounts).reduce((sum, amount) => sum + amount, 0),
      monthlyStats, invoiceStatus, topProducts, paymentMethods, categorySales, totalExpenses
    };

    if (can_('users', 'v')) {
      stats.totalUsers = totalUsers;
      stats.activeUsers = activeUsers;
      stats.totalCategories = totalCategories;
      stats.activeCategories = activeCategories;
      stats.totalSuppliers = totalSuppliers;
      stats.activeSuppliers = activeSuppliers;
      stats.totalBalance = totalBalance;
      stats.roleStats = roleStats;
    }

    return { success: true, data: stats };
  } catch (error) {
    console.error('getDashboardStats error:', error);
    return { success: false, message: 'Failed to load stats' };
  }
}

// ==================== ACTIVITY LOGS ====================

function logActivity(userId, action, tableName, recordId) {
  try {
    const sheet = getSheet(SHEETS.LOGS);
    const username = getUsernameById(userId);
    sheet.appendRow([
      getNextId(SHEETS.LOGS),
      userId,
      username,
      action,
      tableName,
      recordId || '',
      getCurrentTimestamp()
    ]);
  } catch (error) {
    console.error('logActivity error:', error);
  }
}

function getLogs_(_r, limit) {
  try {
    const data = getSheetData(SHEETS.LOGS);
    const logs = data.map(row => ({
      id: row[0],
      user_id: row[1],
      username: row[2],
      action: row[3],
      table_name: row[4],
      record_id: row[5],
      created_at: row[6] instanceof Date ? row[6].toISOString() : row[6]
    }));

    const limitNum = Math.min(parseInt(limit) || 100, 500);
    return { success: true, data: logs.reverse().slice(0, limitNum) };
  } catch (error) {
    return { success: false, message: 'Failed to load logs' };
  }
}

// ==================== UTILITY ====================

function getUsernameById(userId) {
  const result = findRowByValue(SHEETS.USERS, USER_COLS.ID, parseInt(userId));
  return result ? result.data[USER_COLS.NAME] : 'Unknown';
}

// ==================== EXPENSES CRUD ====================

function getExpenses_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.EXPENSES);
    const userMap = {}; getSheetData(SHEETS.USERS).forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
    const bm = branchMap_();
    const expenses = data.filter(r => inBr_(r[EXP_COLS.BRANCH_ID])).map(r => ({
      id: r[EXP_COLS.ID], date: dateOnly_(r[EXP_COLS.DATE]),
      category: r[EXP_COLS.CATEGORY], amount: r[EXP_COLS.AMOUNT], description: r[EXP_COLS.DESCRIPTION],
      paid_to: r[EXP_COLS.PAID_TO], method: r[EXP_COLS.METHOD],
      branch_id: brOf_(r[EXP_COLS.BRANCH_ID]), branch_name: brName_(bm, r[EXP_COLS.BRANCH_ID]),
      created_by_name: userMap[r[EXP_COLS.CREATED_BY]] || 'Unknown',
      created_at: r[EXP_COLS.CREATED] instanceof Date ? r[EXP_COLS.CREATED].toISOString() : r[EXP_COLS.CREATED]
    }));
    return { success: true, data: expenses.reverse() };
  } catch (error) { return { success: false, message: 'Failed to load expenses' }; }
}

function addExpense_(expData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { date, category, amount, description, paid_to, method } = expData;
    if (!category || !amount) return { success: false, message: 'Category and amount are required' };
    const m = method ? methodOf_(method) : payMethods_()[0];
    if (!m || m === 'Advance') return { success: false, message: 'Pick a payment method from the list' };
    const sheet = getSheet(SHEETS.EXPENSES);
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const newId = getNextId(SHEETS.EXPENSES);
      sheet.appendRow([newId, date || getCurrentTimestamp(), category, parseFloat(amount), description || '', paid_to || '', m, parseInt(userId), getCurrentTimestamp(), wBr_(expData.branch_id)]);
      createLedgerEntry('expense', newId, 'EXP-' + String(newId).padStart(4, '0'), paid_to || category, parseFloat(amount), 0, category + ' expense');
      logActivity(userId, 'CREATE', 'Expenses', newId);
      return { success: true, message: 'Expense added successfully' };
    } finally { lock.releaseLock(); }
  } catch (error) { return { success: false, message: 'Failed to add expense' }; }
}

function updateExpense_(expData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { id, date, category, amount, description, paid_to, method } = expData;
    if (!category || !amount) return { success: false, message: 'Category and amount are required' };
    const result = findRowByValue(SHEETS.EXPENSES, EXP_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Expense not found' };
    const sheet = getSheet(SHEETS.EXPENSES);
    const row = result.data.slice();
    row[EXP_COLS.DATE] = date || row[EXP_COLS.DATE];
    row[EXP_COLS.CATEGORY] = category;
    row[EXP_COLS.AMOUNT] = parseFloat(amount);
    row[EXP_COLS.DESCRIPTION] = description || '';
    row[EXP_COLS.PAID_TO] = paid_to || '';
    // listed method, or the old one kept as is
    const old = row[EXP_COLS.METHOD], m = !method ? old : (methodOf_(method) || (String(method).toLowerCase() === String(old).toLowerCase() ? old : ''));
    if (!m || m === 'Advance') return { success: false, message: 'Pick a payment method from the list' };
    row[EXP_COLS.METHOD] = m;
    if (!inBr_(row[EXP_COLS.BRANCH_ID])) return deny_();
    if (CTX.all && expData.branch_id) { while (row.length <= EXP_COLS.BRANCH_ID) row.push(''); row[EXP_COLS.BRANCH_ID] = wBr_(expData.branch_id); }
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
    logActivity(userId, 'UPDATE', 'Expenses', parseInt(id));
    return { success: true, message: 'Expense updated' };
  } catch (error) { return { success: false, message: 'Failed to update expense' }; }
}

function deleteExpense_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.EXPENSES, EXP_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Expense not found' };
    getSheet(SHEETS.EXPENSES).deleteRow(result.row);
    // delete ledger entry
    const ledgerData = getSheetData(SHEETS.LEDGER);
    const ledgerSheet = getSheet(SHEETS.LEDGER);
    for (let i = ledgerData.length - 1; i >= 0; i--) {
      if (ledgerData[i][LEDGER_COLS.TYPE] === 'expense' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(id)) { ledgerSheet.deleteRow(i + 2); break; }
    }
    logActivity(userId, 'DELETE', 'Expenses', parseInt(id));
    return { success: true, message: 'Expense deleted' };
  } catch (error) { return { success: false, message: 'Failed to delete expense' }; }
}

// ==================== DUPLICATE INVOICE ====================

function duplicateInvoice_(invoiceId, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const inv = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(invoiceId));
    if (!inv) return { success: false, message: 'Invoice not found' };
    if (!inBr_(inv.data[INV_COLS.BRANCH_ID])) return deny_();
    const oldItems = findAllRowsByValue(SHEETS.INVOICE_ITEMS, INV_ITEM_COLS.INVOICE_ID, parseInt(invoiceId));
    if (oldItems.length === 0) return { success: false, message: 'No items found' };

    const invType = inv.data[INV_COLS.INV_TYPE] || 'invoice';
    const affectsStock = (invType === 'invoice'), bid = brOf_(inv.data[INV_COLS.BRANCH_ID]);
    const sheet = getSheet(SHEETS.INVOICES);
    const itemSheet = getSheet(SHEETS.INVOICE_ITEMS);
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try {
      // stock check in base units at the same branch
      const q = invoiceQtyByProd_(oldItems.map(o => o.data), serviceCategoryIds_());
      const bs = affectsStock ? bsRead_() : null;
      const short = affectsStock ? stockShort_(asLines_(q), bid, bs) : '';
      if (short) return { success: false, message: short };

      const newId = getNextId(SHEETS.INVOICES);
      const prefix = invType === 'proforma' ? 'PRO' : invType === 'quotation' ? 'QUO' : 'INV';
      const newNumber = getNextAutoNumber(SHEETS.INVOICES, INV_COLS.INV_NUMBER, prefix);
      const total = parseFloat(inv.data[INV_COLS.TOTAL_AMOUNT]) || 0;

      // full copy (GST split + units kept), fresh number / dates / payment state
      const row = inv.data.slice();
      while (row.length <= INV_COLS.BRANCH_ID) row.push('');
      [row[INV_COLS.ID], row[INV_COLS.INV_NUMBER], row[INV_COLS.DATE], row[INV_COLS.STATUS], row[INV_COLS.PAID_AMOUNT], row[INV_COLS.DUE_AMOUNT],
        row[INV_COLS.NOTES], row[INV_COLS.CREATED_BY], row[INV_COLS.CREATED], row[INV_COLS.DUE_DATE], row[INV_COLS.REFERENCE], row[INV_COLS.BRANCH_ID]] =
        [newId, newNumber, getCurrentTimestamp(), 'pending', 0, total, 'Copy of ' + inv.data[INV_COLS.INV_NUMBER], parseInt(userId), getCurrentTimestamp(), '', '', bid];
      sheet.appendRow(row);

      let itemId = getNextId(SHEETS.INVOICE_ITEMS);
      const rows = oldItems.map(oi => {
        const r = oi.data.slice();
        while (r.length <= INV_ITEM_COLS.UNIT_FACTOR) r.push('');
        r[INV_ITEM_COLS.ID] = itemId++; r[INV_ITEM_COLS.INVOICE_ID] = newId;
        return r;
      });
      itemSheet.getRange(itemSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

      if (affectsStock) {
        moveStock_(movesOf_(q, bid, -1), bs);
        createLedgerEntry('invoice', newId, newNumber, getCustomerNameById(inv.data[INV_COLS.CUSTOMER_ID]), 0, total, 'Invoice duplicated');
      }
      logActivity(userId, 'CREATE', 'Invoices', newId);
      return { success: true, message: 'Duplicated as ' + newNumber };
    } finally { lock.releaseLock(); }
  } catch (error) { return { success: false, message: 'Failed to duplicate invoice' }; }
}

// ==================== OVERDUE INVOICES ====================

function getOverdueInvoices_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
    const custMap = {}; getSheetData(SHEETS.CUSTOMERS).forEach(r => { custMap[r[CUST_COLS.ID]] = { name: r[CUST_COLS.NAME], email: r[CUST_COLS.EMAIL], phone: r[CUST_COLS.PHONE] }; });
    const today = dateOnly_(new Date());
    const overdue = invoices.filter(r => {
      if (r[INV_COLS.STATUS] === 'paid' || r[INV_COLS.STATUS] === 'cancelled') return false;
      if ((parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0) <= 0) return false;
      const dueDate = dateOnly_(r[INV_COLS.DUE_DATE]);
      if (dueDate && dueDate < today) return true;
      if (!dueDate) {
        const invDate = dateOnly_(r[INV_COLS.DATE]);
        return !!invDate && (Date.parse(today + 'T00:00:00Z') - Date.parse(invDate + 'T00:00:00Z')) > 30 * 24 * 60 * 60 * 1000;
      }
      return false;
    }).map(r => {
      const c = custMap[r[INV_COLS.CUSTOMER_ID]] || { name: 'Unknown', email: '', phone: '' };
      return { id: r[INV_COLS.ID], inv_number: r[INV_COLS.INV_NUMBER], customer: c.name, email: c.email, phone: c.phone,
        date: dateOnly_(r[INV_COLS.DATE]),
        due_date: dateOnly_(r[INV_COLS.DUE_DATE]),
        total: parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0, due: parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0 };
    });
    return { success: true, data: overdue, count: overdue.length };
  } catch (error) { return { success: false, message: 'Failed', data: [], count: 0 }; }
}

function sendOverdueReminders_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = getOverdueInvoices_(userId, role);
    if (!result.success || result.data.length === 0) return { success: true, message: 'No overdue invoices found' };
    let sent = 0, skipped = 0;
    result.data.forEach(inv => {
      if (!inv.email) { skipped++; return; }
      const html = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
        '<div style="background:#ea4335;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Payment Reminder</h1></div>' +
        '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
        '<p style="font-size:14px;color:#333">Dear <strong>' + sanitizeHtml(inv.customer) + '</strong>,</p>' +
        '<p style="font-size:14px;color:#555">This is a reminder that the following invoice is overdue:</p>' +
        '<div style="background:#f9f9f9;padding:15px;border-radius:3px;margin:15px 0;border-left:3px solid #ea4335">' +
        '<p style="margin:4px 0"><strong>Invoice:</strong> ' + sanitizeHtml(inv.inv_number) + '</p>' +
        '<p style="margin:4px 0"><strong>Amount Due:</strong> ' + parseFloat(inv.due).toFixed(2) + '</p>' +
        (inv.due_date ? '<p style="margin:4px 0"><strong>Due Date:</strong> ' + Utilities.formatDate(new Date(inv.due_date + 'T12:00:00'), sheetTimeZone_(), 'MMMM dd, yyyy') + '</p>' : '') +
        '</div><p style="font-size:14px;color:#555">Please arrange payment at your earliest convenience.</p></div></div>';
      try { MailApp.sendEmail({ to: inv.email, subject: 'Payment Reminder - ' + inv.inv_number, htmlBody: html }); sent++; } catch(e) { skipped++; }
    });
    logActivity(userId, 'EMAIL', 'Invoices', 0);
    return { success: true, message: 'Sent ' + sent + ' reminder(s), skipped ' + skipped };
  } catch (error) { return { success: false, message: 'Failed to send reminders' }; }
}

// ==================== CUSTOMER STATEMENT ====================

function getCustomerStatement_(customerId, dateFrom, dateTo) {
  try {
    const custResult = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(customerId));
    if (!custResult) return { success: false, message: 'Customer not found' };
    const c = custResult.data, cid = parseInt(customerId), sid = parseInt(c[CUST_COLS.SUPPLIER_ID]) || 0;
    const cust = { name: c[CUST_COLS.NAME], phone: c[CUST_COLS.PHONE], email: c[CUST_COLS.EMAIL], address: c[CUST_COLS.ADDRESS] };
    const from = dateFrom ? dateOnly_(dateFrom) : '', to = dateTo ? dateOnly_(dateTo) : '';

    // + = party owes us, - = we owe the party. real invoices only (no quotation / proforma / cancelled)
    const tx = [], push = (date, type, ref, debit, credit) => tx.push({ date: dateOnly_(date), type, ref, debit, credit });
    const invs = getSheetData(SHEETS.INVOICES).filter(r => r[INV_COLS.CUSTOMER_ID] == cid && (r[INV_COLS.INV_TYPE] || 'invoice') === 'invoice' && r[INV_COLS.STATUS] !== 'cancelled');
    const invIds = new Set(invs.map(r => String(r[INV_COLS.ID]))), pays = getSheetData(SHEETS.PAYMENTS);
    invs.forEach(r => push(r[INV_COLS.DATE], 'Invoice', r[INV_COLS.INV_NUMBER], parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0, 0));
    pays.filter(r => r[PAYMENT_COLS.TYPE] === 'customer' && invIds.has(String(r[PAYMENT_COLS.REFERENCE_ID])) && !isAdv_(r))
      .forEach(r => {
        push(r[PAYMENT_COLS.DATE], 'Payment', r[PAYMENT_COLS.REFERENCE_NUMBER], 0, parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0);
        const returned = parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
        if (returned > 0) push(r[PAYMENT_COLS.DATE], 'Refund to Party', r[PAYMENT_COLS.REFERENCE_NUMBER], returned, 0);
      });
    getSheetData(SHEETS.RETURNS).filter(r => r[RET_COLS.CUSTOMER_ID] == cid)
      .forEach(r => push(r[RET_COLS.DATE], 'Return', r[RET_COLS.RET_NUMBER], 0, parseFloat(r[RET_COLS.TOTAL_AMOUNT]) || 0));
    let supName = '', supOpening = 0;
    if (sid) { // same party as a supplier: what we buy from them lowers their balance, what we pay them raises it
      const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, sid);
      supName = sup ? sup.data[SUP_COLS.NAME] : '';
      supOpening = sup ? (parseFloat(sup.data[SUP_COLS.OPENING_BALANCE]) || 0) : 0;
      const pos = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => r[PO_COLS.SUPPLIER_ID] == sid && r[PO_COLS.STATUS] !== 'cancelled');
      const poIds = new Set(pos.map(r => String(r[PO_COLS.ID])));
      pos.forEach(r => push(r[PO_COLS.DATE], 'Purchase', r[PO_COLS.PO_NUMBER], 0, parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0));
      pays.filter(r => r[PAYMENT_COLS.TYPE] === 'supplier' && poIds.has(String(r[PAYMENT_COLS.REFERENCE_ID])) && !isAdv_(r))
        .forEach(r => {
          push(r[PAYMENT_COLS.DATE], 'Paid to Party', r[PAYMENT_COLS.REFERENCE_NUMBER], parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0, 0);
          const returned = parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
          if (returned > 0) push(r[PAYMENT_COLS.DATE], 'Refund from Party', r[PAYMENT_COLS.REFERENCE_NUMBER], 0, returned);
        });
    }
    tx.sort((a, b) => a.date.localeCompare(b.date));

    // opening (customer opening - supplier opening) + everything before the range = brought forward
    let balance = (parseFloat(c[CUST_COLS.OPENING_BALANCE]) || 0) - supOpening, brought = balance;
    const transactions = [];
    for (const t of tx) {
      const d = t.date;
      if (to && d > to) break;
      balance += t.debit - t.credit;
      if (from && d < from) { brought = balance; continue; }
      t.balance = balance;
      transactions.push(t);
    }
    if (brought) transactions.unshift({ date: from, type: 'Opening Balance', ref: '', debit: brought > 0 ? brought : 0, credit: brought < 0 ? -brought : 0, balance: brought });
    const sum = type => transactions.filter(t => t.type === type).reduce((s, t) => s + (t.debit || t.credit), 0);

    return { success: true, customer: cust, transactions, summary: {
      openingBalance: brought, totalInvoiced: sum('Invoice'), totalPaid: sum('Payment'), totalReturned: sum('Return'),
      totalPurchased: sum('Purchase'), totalPaidOut: sum('Paid to Party'), totalRefundedToParty: sum('Refund to Party'), totalRefundedFromParty: sum('Refund from Party'), balance,
      linkedSupplier: sid ? { id: sid, name: supName } : null } };
  } catch (error) { return { success: false, message: 'Failed to generate statement' }; }
}

// ==================== CUSTOMER RETURNS ====================

function getCustomerReturns_(customerId) {
  try {
    const returns = findAllRowsByValue(SHEETS.RETURNS, RET_COLS.CUSTOMER_ID, parseInt(customerId));
    const customerName = getCustomerNameById(customerId);
    const result = returns.map(r => ({
      id: r.data[RET_COLS.ID], ret_number: r.data[RET_COLS.RET_NUMBER],
      invoice_id: r.data[RET_COLS.INVOICE_ID],
      date: dateOnly_(r.data[RET_COLS.DATE]),
      total_amount: parseFloat(r.data[RET_COLS.TOTAL_AMOUNT]) || 0,
      reason: r.data[RET_COLS.REASON] || ''
    }));
    // get inv numbers
    const invData = getSheetData(SHEETS.INVOICES);
    const invMap = {};
    invData.forEach(inv => { invMap[inv[INV_COLS.ID]] = inv[INV_COLS.INV_NUMBER]; });
    result.forEach(r => { r.inv_number = invMap[r.invoice_id] || 'N/A'; });
    const totalReturned = result.reduce((s, r) => s + r.total_amount, 0);
    return { success: true, data: result.reverse(), customerName, summary: { totalReturned, count: result.length } };
  } catch (error) {
    return { success: false, message: 'Failed to load customer returns' };
  }
}

// ==================== RETURN EDIT/DELETE ====================

function updateReturn_(retData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.RETURNS, RET_COLS.ID, parseInt(retData.id));
    if (!result) return { success: false, message: 'Return not found' };
    const sheet = getSheet(SHEETS.RETURNS);
    const row = result.data.slice();
    row[RET_COLS.REASON] = retData.reason || row[RET_COLS.REASON];
    sheet.getRange(result.row, 1, 1, row.length).setValues([row]);
    logActivity(userId, 'UPDATE', 'Returns', parseInt(retData.id));
    return { success: true, message: 'Return updated' };
  } catch (error) { return { success: false, message: 'Failed to update return' }; }
}

function deleteReturn_(id, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const result = findRowByValue(SHEETS.RETURNS, RET_COLS.ID, parseInt(id));
    if (!result) return { success: false, message: 'Return not found' };
    if (!inBr_(result.data[RET_COLS.BRANCH_ID])) return deny_();
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try {
      // reverse stock
      const items = findAllRowsByValue(SHEETS.RETURN_ITEMS, RET_ITEM_COLS.RETURN_ID, parseInt(id));
      moveStock_(movesOf_(qtyByProd_(items.map(i => i.data), RET_ITEM_COLS.PRODUCT_ID, RET_ITEM_COLS.QTY, RET_ITEM_COLS.UNIT_FACTOR), brOf_(result.data[RET_COLS.BRANCH_ID]), -1));
      // delete items
      const itemSheet = getSheet(SHEETS.RETURN_ITEMS);
      items.sort((a, b) => b.row - a.row).forEach(i => itemSheet.deleteRow(i.row));
      // delete ledger
      const ledgerData = getSheetData(SHEETS.LEDGER);
      const ledgerSheet = getSheet(SHEETS.LEDGER);
      for (let i = ledgerData.length - 1; i >= 0; i--) {
        if (ledgerData[i][LEDGER_COLS.TYPE] === 'return' && ledgerData[i][LEDGER_COLS.REFERENCE_ID] == parseInt(id)) { ledgerSheet.deleteRow(i + 2); break; }
      }
      getSheet(SHEETS.RETURNS).deleteRow(result.row);
      logActivity(userId, 'DELETE', 'Returns', parseInt(id));
      return { success: true, message: 'Return deleted. Stock reversed.' };
    } finally { lock.releaseLock(); }
  } catch (error) { return { success: false, message: 'Failed to delete return' }; }
}

// ==================== EMAIL INVOICE ====================

function emailInvoice_(invoiceId, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const billResult = getCustomerBillData_(invoiceId);
    if (!billResult.success) return billResult;
    const { invoice, customer, items } = billResult.data;
    if (!customer.email) return { success: false, message: 'Customer has no email address' };

    const invType = (invoice.inv_type || 'invoice').charAt(0).toUpperCase() + (invoice.inv_type || 'invoice').slice(1);
    let itemRows = '';
    items.forEach((item, i) => {
      itemRows += '<tr><td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center">' + (i + 1) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee">' + sanitizeHtml(item.product_name) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center">' + item.qty + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:right">' + parseFloat(item.unit_price).toFixed(2) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:right">' + parseFloat(item.total).toFixed(2) + '</td></tr>';
    });

    const html = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
      '<div style="background:#001f3f;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:20px">' + invType + ' - ' + sanitizeHtml(invoice.inv_number) + '</h1></div>' +
      '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="color:#333;font-size:14px">Dear <strong>' + sanitizeHtml(customer.name) + '</strong>,</p>' +
      '<p style="color:#555;font-size:14px">Please find your ' + invType.toLowerCase() + ' details below:</p>' +
      '<table style="width:100%;border-collapse:collapse;margin:20px 0"><thead><tr>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:center;font-size:12px">#</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:left;font-size:12px">Product</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:center;font-size:12px">Qty</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:right;font-size:12px">Price</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:right;font-size:12px">Total</th>' +
      '</tr></thead><tbody>' + itemRows + '</tbody></table>' +
      '<div style="text-align:right;padding:10px 0;font-size:14px;color:#555">' +
      '<p>Subtotal: ' + parseFloat(invoice.subtotal).toFixed(2) + '</p>' +
      (parseFloat(invoice.discount) > 0 ? '<p>Discount: -' + parseFloat(invoice.discount).toFixed(2) + '</p>' : '') +
      (parseFloat(invoice.sgst_amount || 0) > 0 ? '<p>SGST: ' + parseFloat(invoice.sgst_amount).toFixed(2) + '</p>' : '') +
      (parseFloat(invoice.cgst_amount || 0) > 0 ? '<p>CGST: ' + parseFloat(invoice.cgst_amount).toFixed(2) + '</p>' : '') +
      (parseFloat(invoice.igst_amount || 0) > 0 ? '<p>IGST: ' + parseFloat(invoice.igst_amount).toFixed(2) + '</p>' : '') +
      '</div>' +
      '<div style="text-align:right;font-size:18px;font-weight:700;color:#001f3f;padding:12px 0;border-top:2px solid #001f3f">Total: ' + parseFloat(invoice.total_amount).toFixed(2) + '</div>' +
      '<div style="margin-top:10px;font-size:13px;color:#555"><strong>Paid:</strong> ' + parseFloat(invoice.paid_amount).toFixed(2) + ' | <strong>Due:</strong> ' + parseFloat(invoice.due_amount).toFixed(2) + '</div>' +
      (invoice.notes ? '<div style="margin-top:15px;padding:10px;background:#f9f9f9;border-radius:3px;font-size:13px;color:#666"><strong>Notes:</strong> ' + sanitizeHtml(invoice.notes) + '</div>' : '') +
      '</div><div style="text-align:center;padding:15px;color:#999;font-size:11px">Thank you for your business!</div></div>';

    MailApp.sendEmail({ to: customer.email, subject: invType + ' ' + invoice.inv_number, htmlBody: html });
    logActivity(userId, 'EMAIL', 'Invoices', parseInt(invoiceId));
    return { success: true, message: invType + ' emailed to ' + customer.email };
  } catch (error) {
    console.error('emailInvoice error:', error);
    return { success: false, message: 'Failed to send email' };
  }
}

// ==================== PAYMENT RECEIPT EMAIL ====================

// receipt facts shared by email + WhatsApp
function receiptOf_(paymentId) {
  const pay = findRowByValue(SHEETS.PAYMENTS, PAYMENT_COLS.ID, parseInt(paymentId));
  if (!pay) return null;
  const cust = pay.data[PAYMENT_COLS.TYPE] === 'customer', C = cust ? INV_COLS : PO_COLS, P = cust ? CUST_COLS : SUP_COLS;
  const doc = findRowByValue(cust ? SHEETS.INVOICES : SHEETS.PURCHASE_ORDERS, C.ID, parseInt(pay.data[PAYMENT_COLS.REFERENCE_ID]));
  if (!doc) return null;
  const pid = doc.data[cust ? INV_COLS.CUSTOMER_ID : PO_COLS.SUPPLIER_ID], party = findRowByValue(cust ? SHEETS.CUSTOMERS : SHEETS.SUPPLIERS, P.ID, parseInt(pid));
  const n = v => parseFloat(v) || 0;
  return { cust, refNum: pay.data[PAYMENT_COLS.REFERENCE_NUMBER], amt: n(pay.data[PAYMENT_COLS.AMOUNT]), method: String(pay.data[PAYMENT_COLS.METHOD] || 'cash'),
    returnAmount: n(pay.data[PAYMENT_COLS.RETURN_AMOUNT]), returnReason: String(pay.data[PAYMENT_COLS.RETURN_REASON] || ''), returnMethod: String(pay.data[PAYMENT_COLS.RETURN_METHOD] || ''),
    date: dateOnly_(pay.data[PAYMENT_COLS.DATE]),
    total: n(doc.data[C.TOTAL_AMOUNT]), paid: n(doc.data[C.PAID_AMOUNT]), due: n(doc.data[C.DUE_AMOUNT]), advance: advanceAvail_(cust ? 'customer' : 'supplier', pid),
    name: party ? party.data[P.NAME] : '', email: party ? party.data[P.EMAIL] || '' : '', phone: party ? String(party.data[P.PHONE] || '') : '' };
}
function getPaymentReceipt_(paymentId) {
  const r = receiptOf_(paymentId);
  if (!r || (!r.cust && !can_('purchaseOrders', 'v'))) return { success: false, message: 'Payment not found' };
  return { success: true, data: r };
}

function emailPaymentReceipt_(paymentId, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const rc = receiptOf_(paymentId);
    if (!rc) return { success: false, message: 'Payment not found' };
    if (!rc.email) return { success: false, message: (rc.cust ? 'Customer' : 'Supplier') + ' has no email' };
    const toEmail = rc.email, toName = rc.name, refNum = rc.refNum, totalAmt = rc.total, paidAmt = rc.paid, dueAmt = rc.due, amt = rc.amt, method = rc.method;
    const fmtDate = rc.date ? Utilities.formatDate(new Date(rc.date + 'T12:00:00'), sheetTimeZone_(), 'MMMM dd, yyyy') : '-';

    const html = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
      '<div style="background:#34a853;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Payment Receipt</h1></div>' +
      '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="font-size:14px;color:#333">Dear <strong>' + sanitizeHtml(toName) + '</strong>,</p>' +
      '<p style="font-size:14px;color:#555">We confirm receipt of your payment:</p>' +
      '<div style="background:#f9f9f9;padding:15px;border-radius:3px;margin:15px 0;border-left:3px solid #34a853">' +
      '<p style="margin:4px 0"><strong>Reference:</strong> ' + sanitizeHtml(refNum) + '</p>' +
      '<p style="margin:4px 0"><strong>Amount Paid:</strong> ' + amt.toFixed(2) + '</p>' +
      '<p style="margin:4px 0"><strong>Method:</strong> ' + method.charAt(0).toUpperCase() + method.slice(1) + '</p>' +
      (rc.returnAmount > 0 ? '<p style="margin:4px 0"><strong>Returned:</strong> ' + rc.returnAmount.toFixed(2) + ' via ' + sanitizeHtml(rc.returnMethod) + '</p><p style="margin:4px 0"><strong>Return reason:</strong> ' + sanitizeHtml(rc.returnReason) + '</p>' : '') +
      '<p style="margin:4px 0"><strong>Date:</strong> ' + fmtDate + '</p>' +
      '</div>' +
      '<div style="background:#e8f5e9;padding:12px;border-radius:3px;margin:15px 0;font-size:13px">' +
      '<p style="margin:3px 0"><strong>Total Amount:</strong> ' + totalAmt.toFixed(2) + '</p>' +
      '<p style="margin:3px 0"><strong>Total Paid:</strong> ' + paidAmt.toFixed(2) + '</p>' +
      '<p style="margin:3px 0;font-size:15px;font-weight:700;color:' + (dueAmt > 0 ? '#ea4335' : '#34a853') + '"><strong>Balance Due:</strong> ' + dueAmt.toFixed(2) + '</p>' +
      (rc.advance > 0 ? '<p style="margin:3px 0"><strong>Advance on account:</strong> ' + rc.advance.toFixed(2) + '</p>' : '') +
      '</div>' +
      '<p style="font-size:13px;color:#888">Thank you for your payment!</p></div></div>';

    MailApp.sendEmail({ to: toEmail, subject: 'Payment Receipt - ' + refNum, htmlBody: html });
    logActivity(userId, 'EMAIL', 'Payments', parseInt(paymentId));
    return { success: true, message: 'Receipt emailed to ' + toEmail };
  } catch (error) {
    console.error('emailPaymentReceipt:', error);
    return { success: false, message: 'Failed to send receipt' };
  }
}

// ==================== PO EMAIL TO SUPPLIER ====================

function emailPurchaseOrder_(poId, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const po = findRowByValue(SHEETS.PURCHASE_ORDERS, PO_COLS.ID, parseInt(poId));
    if (!po) return { success: false, message: 'PO not found' };
    const sup = findRowByValue(SHEETS.SUPPLIERS, SUP_COLS.ID, parseInt(po.data[PO_COLS.SUPPLIER_ID]));
    if (!sup || !sup.data[SUP_COLS.EMAIL]) return { success: false, message: 'Supplier has no email' };

    const items = findAllRowsByValue(SHEETS.PO_ITEMS, PO_ITEM_COLS.PO_ID, parseInt(poId));
    let itemRows = '';
    items.forEach((item, i) => {
      itemRows += '<tr><td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center">' + (i + 1) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee">' + sanitizeHtml(getProductNameById(item.data[PO_ITEM_COLS.PRODUCT_ID])) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center">' + item.data[PO_ITEM_COLS.QTY] + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:right">' + parseFloat(item.data[PO_ITEM_COLS.UNIT_PRICE]).toFixed(2) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:right">' + parseFloat(item.data[PO_ITEM_COLS.TOTAL]).toFixed(2) + '</td></tr>';
    });

    const total = parseFloat(po.data[PO_COLS.TOTAL_AMOUNT]) || 0;
    const poNum = po.data[PO_COLS.PO_NUMBER];
    const html = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
      '<div style="background:#001f3f;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Purchase Order - ' + sanitizeHtml(poNum) + '</h1></div>' +
      '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="font-size:14px;color:#333">Dear <strong>' + sanitizeHtml(sup.data[SUP_COLS.NAME]) + '</strong>,</p>' +
      '<p style="font-size:14px;color:#555">Please find our purchase order details below:</p>' +
      '<table style="width:100%;border-collapse:collapse;margin:20px 0"><thead><tr>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:center;font-size:12px">#</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:left;font-size:12px">Product</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:center;font-size:12px">Qty</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:right;font-size:12px">Price</th>' +
      '<th style="background:#001f3f;color:white;padding:10px 12px;text-align:right;font-size:12px">Total</th>' +
      '</tr></thead><tbody>' + itemRows + '</tbody></table>' +
      '<div style="text-align:right;padding:10px 0;font-size:14px;color:#555">' +
      '<p>Subtotal: ' + (parseFloat(po.data[PO_COLS.SUBTOTAL]) || total).toFixed(2) + '</p>' +
      (parseFloat(po.data[PO_COLS.SGST_AMOUNT] || 0) > 0 ? '<p>SGST: ' + parseFloat(po.data[PO_COLS.SGST_AMOUNT]).toFixed(2) + '</p>' : '') +
      (parseFloat(po.data[PO_COLS.CGST_AMOUNT] || 0) > 0 ? '<p>CGST: ' + parseFloat(po.data[PO_COLS.CGST_AMOUNT]).toFixed(2) + '</p>' : '') +
      (parseFloat(po.data[PO_COLS.IGST_AMOUNT] || 0) > 0 ? '<p>IGST: ' + parseFloat(po.data[PO_COLS.IGST_AMOUNT]).toFixed(2) + '</p>' : '') +
      '</div>' +
      '<div style="text-align:right;font-size:18px;font-weight:700;color:#001f3f;padding:12px 0;border-top:2px solid #001f3f">Grand Total: ' + total.toFixed(2) + '</div>' +
      (po.data[PO_COLS.NOTES] ? '<div style="margin-top:10px;padding:10px;background:#f9f9f9;border-radius:3px;font-size:13px;color:#666"><strong>Notes:</strong> ' + sanitizeHtml(po.data[PO_COLS.NOTES]) + '</div>' : '') +
      '<p style="font-size:13px;color:#555;margin-top:15px">Please confirm receipt and expected delivery date.</p>' +
      '</div></div>';

    MailApp.sendEmail({ to: sup.data[SUP_COLS.EMAIL], subject: 'Purchase Order ' + poNum, htmlBody: html });
    logActivity(userId, 'EMAIL', 'Purchase_Orders', parseInt(poId));
    return { success: true, message: 'PO emailed to ' + sup.data[SUP_COLS.EMAIL] };
  } catch (error) {
    console.error('emailPurchaseOrder:', error);
    return { success: false, message: 'Failed to send PO email' };
  }
}

// ==================== CUSTOMER STATEMENT EMAIL ====================

function emailCustomerStatement_(customerId, dateFrom, dateTo, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const stmtResult = getCustomerStatement_(customerId, dateFrom, dateTo);
    if (!stmtResult.success) return stmtResult;
    const cust = stmtResult.customer;
    if (!cust.email) return { success: false, message: 'Customer has no email' };

    const s = stmtResult.summary;
    let rows = '';
    stmtResult.transactions.forEach(t => {
      rows += '<tr><td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px">' + (t.date ? Utilities.formatDate(new Date(t.date + 'T12:00:00'), sheetTimeZone_(), 'MMM dd, yyyy') : '-') + '</td>' +
        '<td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px;font-weight:600">' + t.type + '</td>' +
        '<td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px">' + t.ref + '</td>' +
        '<td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px;text-align:right">' + (t.debit > 0 ? parseFloat(t.debit).toFixed(2) : '-') + '</td>' +
        '<td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px;text-align:right">' + (t.credit > 0 ? parseFloat(t.credit).toFixed(2) : '-') + '</td>' +
        '<td style="padding:7px 10px;border-bottom:1px solid #eee;font-size:12px;text-align:right;font-weight:700">' + parseFloat(t.balance).toFixed(2) + '</td></tr>';
    });

    const period = (dateFrom || dateTo) ? (dateFrom || 'Start') + ' to ' + (dateTo || 'Now') : 'All Time';
    const html = '<div style="font-family:Arial,sans-serif;max-width:650px;margin:0 auto">' +
      '<div style="background:#001f3f;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Account Statement</h1><p style="color:rgba(255,255,255,0.7);margin:4px 0 0;font-size:12px">' + period + '</p></div>' +
      '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="font-size:14px;color:#333">Dear <strong>' + sanitizeHtml(cust.name) + '</strong>,</p>' +
      '<p style="font-size:14px;color:#555">Please find your account statement below:</p>' +
      '<div style="display:flex;gap:10px;margin:15px 0;flex-wrap:wrap">' +
      '<div style="flex:1;min-width:100px;padding:10px;background:#f5f5f5;border-left:3px solid #001f3f"><div style="font-size:10px;color:#888">INVOICED</div><div style="font-size:16px;font-weight:700;color:#001f3f">' + parseFloat(s.totalInvoiced).toFixed(2) + '</div></div>' +
      '<div style="flex:1;min-width:100px;padding:10px;background:#f5f5f5;border-left:3px solid #34a853"><div style="font-size:10px;color:#888">PAID</div><div style="font-size:16px;font-weight:700;color:#34a853">' + parseFloat(s.totalPaid).toFixed(2) + '</div></div>' +
      '<div style="flex:1;min-width:100px;padding:10px;background:#f5f5f5;border-left:3px solid ' + (s.balance > 0 ? '#ea4335' : '#34a853') + '"><div style="font-size:10px;color:#888">BALANCE</div><div style="font-size:16px;font-weight:700;color:' + (s.balance > 0 ? '#ea4335' : '#34a853') + '">' + parseFloat(s.balance).toFixed(2) + '</div></div></div>' +
      '<table style="width:100%;border-collapse:collapse;margin:15px 0"><thead><tr>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:left;font-size:11px">Date</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:left;font-size:11px">Type</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:left;font-size:11px">Ref</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:right;font-size:11px">Debit</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:right;font-size:11px">Credit</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 10px;text-align:right;font-size:11px">Balance</th>' +
      '</tr></thead><tbody>' + rows + '</tbody></table>' +
      '<div style="text-align:right;font-size:16px;font-weight:700;color:#001f3f;padding:10px 0;border-top:2px solid #001f3f">Balance Due: ' + parseFloat(s.balance).toFixed(2) + '</div>' +
      '</div></div>';

    MailApp.sendEmail({ to: cust.email, subject: 'Account Statement - ' + sanitizeHtml(cust.name), htmlBody: html });
    logActivity(userId, 'EMAIL', 'Customers', parseInt(customerId));
    return { success: true, message: 'Statement emailed to ' + cust.email };
  } catch (error) {
    console.error('emailCustomerStatement:', error);
    return { success: false, message: 'Failed to send statement' };
  }
}

// ==================== DAILY SALES SUMMARY ====================

function sendDailySummary() {
  try {
    const today = new Date();
    const todayStr = dateOnly_(today);
    const isToday = (d) => dateOnly_(d) === todayStr;

    const invoices = getSheetData(SHEETS.INVOICES);
    const payments = getSheetData(SHEETS.PAYMENTS);
    const products = getSheetData(SHEETS.PRODUCTS);
    const serviceCategories = serviceCategoryIds_();

    const todayInvoices = invoices.filter(r => isToday(r[INV_COLS.DATE]));
    const todaySales = todayInvoices.reduce((s, r) => s + (parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0), 0);
    const todayPayments = payments.filter(r => isToday(r[PAYMENT_COLS.DATE]) && r[PAYMENT_COLS.TYPE] === 'customer');
    const todayCollected = todayPayments.reduce((s, r) => s + (parseFloat(r[PAYMENT_COLS.AMOUNT]) || 0), 0);
    const totalReceivables = invoices.reduce((s, r) => s + (parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0), 0);
    const lowStock = products.filter(r => r[PROD_COLS.IS_ACTIVE] == 1 && !isServiceProductRow_(r, serviceCategories) && (parseFloat(r[PROD_COLS.STOCK_QTY]) || 0) <= (parseFloat(r[PROD_COLS.REORDER_LEVEL]) || 0));

    const fmtD = today.toLocaleDateString('en-US', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
    let lowStockRows = '';
    if (lowStock.length > 0) {
      lowStockRows = '<h3 style="color:#ea4335;margin:20px 0 10px;font-size:14px">Low Stock Items (' + lowStock.length + ')</h3><table style="width:100%;border-collapse:collapse">';
      lowStock.forEach(r => { lowStockRows += '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee;font-size:12px">' + sanitizeHtml(r[PROD_COLS.NAME]) + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:center;color:#ea4335;font-weight:700;font-size:12px">' + (parseFloat(r[PROD_COLS.STOCK_QTY]) || 0) + '</td></tr>'; });
      lowStockRows += '</table>';
    }

    const html = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
      '<div style="background:#001f3f;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Daily Summary</h1><p style="color:rgba(255,255,255,0.7);margin:4px 0 0;font-size:12px">' + fmtD + '</p></div>' +
      '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<div style="display:flex;gap:10px;margin-bottom:15px;flex-wrap:wrap">' +
      '<div style="flex:1;min-width:120px;padding:15px;background:#e8f5e9;border-radius:3px;text-align:center"><div style="font-size:11px;color:#666">TODAY\'S SALES</div><div style="font-size:22px;font-weight:700;color:#34a853">' + todaySales.toFixed(2) + '</div><div style="font-size:11px;color:#888">' + todayInvoices.length + ' invoice(s)</div></div>' +
      '<div style="flex:1;min-width:120px;padding:15px;background:#e3f2fd;border-radius:3px;text-align:center"><div style="font-size:11px;color:#666">COLLECTED</div><div style="font-size:22px;font-weight:700;color:#0077b6">' + todayCollected.toFixed(2) + '</div><div style="font-size:11px;color:#888">' + todayPayments.length + ' payment(s)</div></div></div>' +
      '<div style="padding:12px;background:#f9f9f9;border-radius:3px;border-left:3px solid #001f3f;margin-bottom:15px"><div style="font-size:11px;color:#666">TOTAL RECEIVABLES</div><div style="font-size:18px;font-weight:700;color:#001f3f">' + totalReceivables.toFixed(2) + '</div></div>' +
      lowStockRows +
      '</div></div>';

    const users = getSheetData(SHEETS.USERS);
    const adminEmails = users.filter(r => r[USER_COLS.ROLE] === 'admin' && r[USER_COLS.IS_ACTIVE] == 1 && r[USER_COLS.EMAIL]).map(r => r[USER_COLS.EMAIL]);
    if (adminEmails.length > 0) {
      MailApp.sendEmail({ to: adminEmails.join(','), subject: 'Daily Summary - ' + todayStr, htmlBody: html });
    }
    return 'Daily summary sent to ' + adminEmails.length + ' admin(s)';
  } catch (error) {
    console.error('sendDailySummary:', error);
    return 'Failed: ' + error.message;
  }
}

// ==================== LOW STOCK ALERTS ====================

function checkLowStockAlerts() {
  try {
    const products = getSheetData(SHEETS.PRODUCTS);
    const serviceCategories = serviceCategoryIds_();
    const lowItems = products.filter(r => r[PROD_COLS.IS_ACTIVE] == 1 && !isServiceProductRow_(r, serviceCategories) && (parseFloat(r[PROD_COLS.STOCK_QTY]) || 0) <= (parseFloat(r[PROD_COLS.REORDER_LEVEL]) || 0));
    if (lowItems.length === 0) return 'No low stock items';

    let rows = '';
    lowItems.forEach(r => {
      rows += '<tr><td style="padding:8px 12px;border-bottom:1px solid #eee">' + sanitizeHtml(r[PROD_COLS.NAME]) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center;color:#ea4335;font-weight:700">' + (parseFloat(r[PROD_COLS.STOCK_QTY]) || 0) + '</td>' +
        '<td style="padding:8px 12px;border-bottom:1px solid #eee;text-align:center">' + (parseFloat(r[PROD_COLS.REORDER_LEVEL]) || 0) + '</td></tr>';
    });

    const html = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
      '<div style="background:#ea4335;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Low Stock Alert</h1></div>' +
      '<div style="padding:20px;background:white;border:1px solid #e0e0e0;border-top:none">' +
      '<p style="color:#333;font-size:14px"><strong>' + lowItems.length + '</strong> product(s) need restocking:</p>' +
      '<table style="width:100%;border-collapse:collapse;margin:15px 0"><thead><tr>' +
      '<th style="background:#001f3f;color:white;padding:8px 12px;text-align:left;font-size:12px">Product</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 12px;text-align:center;font-size:12px">Stock</th>' +
      '<th style="background:#001f3f;color:white;padding:8px 12px;text-align:center;font-size:12px">Reorder Level</th>' +
      '</tr></thead><tbody>' + rows + '</tbody></table></div></div>';

    // send to all admin users
    const users = getSheetData(SHEETS.USERS);
    const adminEmails = users.filter(r => r[USER_COLS.ROLE] === 'admin' && r[USER_COLS.IS_ACTIVE] == 1 && r[USER_COLS.EMAIL]).map(r => r[USER_COLS.EMAIL]);
    if (adminEmails.length > 0) {
      MailApp.sendEmail({ to: adminEmails.join(','), subject: 'Low Stock Alert - ' + lowItems.length + ' items', htmlBody: html });
    }
    return 'Alert sent for ' + lowItems.length + ' items to ' + adminEmails.length + ' admin(s)';
  } catch (error) {
    console.error('checkLowStockAlerts error:', error);
    return 'Failed: ' + error.message;
  }
}

// ==================== REPORTS ====================

function getReportData_(reportType, dateFrom, dateTo, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const from = dateFrom ? dateOnly_(dateFrom) : '';
    const to = dateTo ? dateOnly_(dateTo) : '';
    const byDate = (rows, col) => rows.filter(r => { const d = dateOnly_(r[col]); return !!d && (!from || d >= from) && (!to || d <= to); });
    const openingRecords = moneyOpeningRecords_(CTX.br || 0);
    const startupAmount = openingRecords.reduce((sum, record) => sum + record.amounts.reduce((branchSum, x) => branchSum + x.amount, 0), 0);

    if (reportType === 'sales') {
      let invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
      if (from || to) invoices = byDate(invoices, INV_COLS.DATE);
      const custMap = {}; getSheetData(SHEETS.CUSTOMERS).forEach(r => { custMap[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
      const data = invoices.map(r => ({ inv_number: r[INV_COLS.INV_NUMBER], customer: custMap[r[INV_COLS.CUSTOMER_ID]] || 'Unknown', date: dateOnly_(r[INV_COLS.DATE]), status: r[INV_COLS.STATUS], total: parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0, paid: parseFloat(r[INV_COLS.PAID_AMOUNT]) || 0, due: parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0 }));
      return { success: true, startupAmount, data, summary: { total: data.reduce((s, r) => s + r.total, 0), paid: data.reduce((s, r) => s + r.paid, 0), due: data.reduce((s, r) => s + r.due, 0), creditApproved: customerCreditTotal_(from, to), count: data.length } };
    }

    if (reportType === 'purchases') {
      let pos = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => inBr_(r[PO_COLS.BRANCH_ID]));
      if (from || to) pos = byDate(pos, PO_COLS.DATE);
      const supMap = {}; getSheetData(SHEETS.SUPPLIERS).forEach(r => { supMap[r[SUP_COLS.ID]] = r[SUP_COLS.NAME]; });
      const data = pos.map(r => ({ po_number: r[PO_COLS.PO_NUMBER], supplier: supMap[r[PO_COLS.SUPPLIER_ID]] || 'Unknown', date: dateOnly_(r[PO_COLS.DATE]), status: r[PO_COLS.STATUS], total: parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0, paid: parseFloat(r[PO_COLS.PAID_AMOUNT]) || 0, due: parseFloat(r[PO_COLS.DUE_AMOUNT]) || 0 }));
      return { success: true, startupAmount, data, summary: { total: data.reduce((s, r) => s + r.total, 0), paid: data.reduce((s, r) => s + r.paid, 0), due: data.reduce((s, r) => s + r.due, 0), count: data.length } };
    }

    if (reportType === 'productSales') {
      let invoiceItems = getSheetData(SHEETS.INVOICE_ITEMS);
      const invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
      // items of invoices in range + branch
      const validInvIds = {};
      ((from || to) ? byDate(invoices, INV_COLS.DATE) : invoices).forEach(r => { validInvIds[r[INV_COLS.ID]] = true; });
      invoiceItems = invoiceItems.filter(r => validInvIds[r[INV_ITEM_COLS.INVOICE_ID]]);
      const prodMap = {}; getSheetData(SHEETS.PRODUCTS).forEach(r => { prodMap[r[PROD_COLS.ID]] = r[PROD_COLS.NAME]; });
      const agg = {};
      invoiceItems.forEach(r => {
        const pid = r[INV_ITEM_COLS.PRODUCT_ID], name = prodMap[pid] || 'Unknown';
        if (!agg[pid]) agg[pid] = { name, qty: 0, revenue: 0 };
        agg[pid].qty += baseQty_(r[INV_ITEM_COLS.QTY], r[INV_ITEM_COLS.UNIT_FACTOR]); // boxes counted as base units
        agg[pid].revenue += parseFloat(r[INV_ITEM_COLS.TOTAL]) || 0;
      });
      const data = Object.values(agg).sort((a, b) => b.revenue - a.revenue);
      return { success: true, startupAmount, data, summary: { totalQty: data.reduce((s, r) => s + r.qty, 0), totalRevenue: data.reduce((s, r) => s + r.revenue, 0), count: data.length } };
    }

    if (reportType === 'customerSales') {
      let invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
      if (from || to) invoices = byDate(invoices, INV_COLS.DATE);
      const custMap = {}; getSheetData(SHEETS.CUSTOMERS).forEach(r => { custMap[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
      const agg = {};
      invoices.forEach(r => {
        const cid = r[INV_COLS.CUSTOMER_ID], name = custMap[cid] || 'Unknown';
        if (!agg[cid]) agg[cid] = { name, invoices: 0, total: 0, paid: 0, due: 0 };
        agg[cid].invoices++;
        agg[cid].total += parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0;
        agg[cid].paid += parseFloat(r[INV_COLS.PAID_AMOUNT]) || 0;
        agg[cid].due += parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0;
      });
      const data = Object.values(agg).sort((a, b) => b.total - a.total);
      return { success: true, startupAmount, data, summary: { totalSales: data.reduce((s, r) => s + r.total, 0), totalDue: data.reduce((s, r) => s + r.due, 0), creditApproved: customerCreditTotal_(from, to), count: data.length } };
    }

    if (reportType === 'profitLoss') {
      let invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
      let pos = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => inBr_(r[PO_COLS.BRANCH_ID]));
      if (from || to) { invoices = byDate(invoices, INV_COLS.DATE); pos = byDate(pos, PO_COLS.DATE); }
      const totalSales = invoices.reduce((s, r) => s + (parseFloat(r[INV_COLS.TOTAL_AMOUNT]) || 0), 0);
      const totalPurchases = pos.reduce((s, r) => s + (parseFloat(r[PO_COLS.TOTAL_AMOUNT]) || 0), 0);
      const grossProfit = totalSales - totalPurchases + startupAmount;
      const receivables = invoices.reduce((s, r) => s + (parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0), 0);
      const payables = pos.reduce((s, r) => s + (parseFloat(r[PO_COLS.DUE_AMOUNT]) || 0), 0);
      return { success: true, startupAmount, data: { totalSales, totalPurchases, startupAmount, grossProfit, margin: totalSales > 0 ? (grossProfit / totalSales * 100).toFixed(1) : '0.0', receivables, creditApproved: customerCreditTotal_(from, to), payables, netPosition: receivables - payables, invoiceCount: invoices.length, poCount: pos.length } };
    }

    // Cash position by method: startup amount + all money movements through the report end date.
    if (reportType === 'money') {
      const db = CTX.br ? docBranches_() : null, agg = new Map(), key = m => String(m || 'cash').trim().toLowerCase();
      const row = (k, label) => agg.get(k) || agg.set(k, { method: label, startup: 0, openingBalance: 0, received: 0, expense: 0, supplier: 0, refundOut: 0, refundIn: 0, transferIn: 0, transferOut: 0, periodNet: 0 }).get(k);
      payMethods_().forEach(m => row(key(m), m));
      openingRecords.forEach(record => record.amounts.forEach(x => {
        const opening = row(key(x.method), x.method), amount = parseFloat(x.amount) || 0;
        opening.startup += amount;
        opening.openingBalance += amount;
      }));
      const add = (m, f, v, date, direction) => {
        const k = key(m), target = row(k, k.charAt(0).toUpperCase() + k.slice(1));
        const amount = parseFloat(v) || 0, day = dateOnly_(date);
        if (!day) {
          if (!from && !to) { target[f] += amount; target.periodNet += direction * amount; }
          return;
        }
        if (from && day < from) { target.openingBalance += direction * amount; return; }
        if (to && day > to) return;
        target[f] += amount;
        target.periodNet += direction * amount;
      };
      getSheetData(SHEETS.PAYMENTS).filter(r => r[PAYMENT_COLS.ID] !== '' && !isAdv_(r)).forEach(r => {
        const cust = r[PAYMENT_COLS.TYPE] === 'customer';
        if (!db || (cust ? db.payment_in : db.payment_out)[r[PAYMENT_COLS.ID]] === CTX.br) {
          add(r[PAYMENT_COLS.METHOD], cust ? 'received' : 'supplier', r[PAYMENT_COLS.AMOUNT], r[PAYMENT_COLS.DATE], cust ? 1 : -1);
          const returned = parseFloat(r[PAYMENT_COLS.RETURN_AMOUNT]) || 0;
          if (returned > 0) add(r[PAYMENT_COLS.RETURN_METHOD], cust ? 'refundOut' : 'refundIn', returned, r[PAYMENT_COLS.DATE], cust ? -1 : 1);
        }
      });
      getSheetData(SHEETS.EXPENSES).filter(r => r[EXP_COLS.ID] !== '' && inBr_(r[EXP_COLS.BRANCH_ID])).forEach(r => {
        add(r[EXP_COLS.METHOD], 'expense', r[EXP_COLS.AMOUNT], r[EXP_COLS.DATE], -1);
      });
      getSheetData(SHEETS.MONEY_TRANSFERS).filter(r => r[0] !== '' && inBr_(r[3])).forEach(r => {
        add(r[4], 'transferOut', r[6], r[2], -1);
        add(r[5], 'transferIn', r[6], r[2], 1);
      });
      const data = Array.from(agg.values()).map(x => {
        x.net = x.openingBalance + x.periodNet;
        delete x.periodNet;
        return x;
      });
      const sum = f => data.reduce((t, x) => t + x[f], 0);
      return { success: true, startupAmount, data, summary: { startup: sum('startup'), openingBalance: sum('openingBalance'), received: sum('received'), expense: sum('expense'), supplier: sum('supplier'), refundOut: sum('refundOut'), refundIn: sum('refundIn'), transferIn: sum('transferIn'), transferOut: sum('transferOut'), creditApproved: customerCreditTotal_(from, to), net: sum('net') } };
    }

    const r3 = v => Math.round(v * 1000) / 1000;
    // real invoices in branch + range, keyed by id
    const saleInvs = () => new Map(((from || to) ? byDate : (x => x))(getSheetData(SHEETS.INVOICES).filter(r => r[INV_COLS.ID] !== '' && (r[INV_COLS.INV_TYPE] || 'invoice') === 'invoice' && inBr_(r[INV_COLS.BRANCH_ID])), INV_COLS.DATE).map(r => [String(r[INV_COLS.ID]), r]));

    // stock per product: opening + purchases + imports - sales + returns +/- adjustments/transfers = closing
    if (reportType === 'stockProduct') {
      const F = from || '', T = to || '', mv = [];
      const put = (pid, bid, d, k, q) => { const day = dateOnly_(d); if (q && day && inBr_(bid)) mv.push({ pid: Number(pid), t: day, k, q }); };
      const byId = (name, C, ok) => new Map(getSheetData(name).filter(r => r[C.ID] !== '' && (!ok || ok(r))).map(r => [String(r[C.ID]), r]));
      const serviceCategories = serviceCategoryIds_();
      const stockableProducts = new Set(getSheetData(SHEETS.PRODUCTS)
        .filter(r => r[PROD_COLS.ID] !== '' && !isServiceProductRow_(r, serviceCategories))
        .map(r => String(r[PROD_COLS.ID])));
      const invs = byId(SHEETS.INVOICES, INV_COLS, r => (r[INV_COLS.INV_TYPE] || 'invoice') === 'invoice');
      const pos = byId(SHEETS.PURCHASE_ORDERS, PO_COLS, r => r[PO_COLS.STATUS] === 'received'), rets = byId(SHEETS.RETURNS, RET_COLS);
      getSheetData(SHEETS.INVOICE_ITEMS).forEach(r => { const v = invs.get(String(r[INV_ITEM_COLS.INVOICE_ID])); if (v && stockableProducts.has(String(r[INV_ITEM_COLS.PRODUCT_ID]))) put(r[INV_ITEM_COLS.PRODUCT_ID], v[INV_COLS.BRANCH_ID], v[INV_COLS.DATE], 'sold', -baseQty_(r[INV_ITEM_COLS.QTY], r[INV_ITEM_COLS.UNIT_FACTOR])); });
      getSheetData(SHEETS.PO_ITEMS).forEach(r => { const v = pos.get(String(r[PO_ITEM_COLS.PO_ID])); if (v) put(r[PO_ITEM_COLS.PRODUCT_ID], v[PO_COLS.BRANCH_ID], v[PO_COLS.DATE], 'purchased', baseQty_(r[PO_ITEM_COLS.QTY], r[PO_ITEM_COLS.UNIT_FACTOR])); });
      getSheetData(SHEETS.RETURN_ITEMS).forEach(r => { const v = rets.get(String(r[RET_ITEM_COLS.RETURN_ID])); if (v) put(r[RET_ITEM_COLS.PRODUCT_ID], v[RET_COLS.BRANCH_ID], v[RET_COLS.DATE], 'returned', baseQty_(r[RET_ITEM_COLS.QTY], r[RET_ITEM_COLS.UNIT_FACTOR])); });
      getSheetData(SHEETS.DMC_RECORDS).forEach(r => {
        const productId = Number(r[DMC_COLS.PRODUCT_ID]);
        if (r[DMC_COLS.ID] === '' || !stockableProducts.has(String(productId))) return;
        let exits = [];
        try { exits = JSON.parse(r[DMC_COLS.EXIT_ROWS] || '[]'); } catch (e) { exits = []; }
        const importedQty = (parseFloat(r[DMC_COLS.MEASURED_QTY]) || 0) +
          exits.slice(1).reduce((sum, exit) => sum + (parseFloat(exit.measured_qty) || 0), 0);
        put(productId, r[DMC_COLS.BRANCH_ID], r[DMC_COLS.DATE], 'imported', importedQty);
      });
      getSheetData(SHEETS.STOCK_ADJUSTMENTS).forEach(r => put(r[STOCK_ADJ_COLS.PRODUCT_ID], r[STOCK_ADJ_COLS.BRANCH_ID], r[STOCK_ADJ_COLS.CREATED], 'adjusted', (r[STOCK_ADJ_COLS.TYPE] === 'add' ? 1 : -1) * (parseFloat(r[STOCK_ADJ_COLS.QTY]) || 0)));
      getSheetData(SHEETS.TRANSFERS).forEach(r => {
        const st = trStatus_(r);
        if (r[TR_COLS.ID] === '' || st === 'rejected') return; // rejected = out and back
        let items = []; try { items = JSON.parse(r[TR_COLS.ITEMS] || '[]'); } catch (e) {}
        items.forEach(i => {
          const q = baseQty_(i.qty, i.unit_factor);
          put(i.product_id, r[TR_COLS.FROM_BRANCH], r[TR_COLS.DATE], 'transfer', -q);
          if (st === 'received') put(i.product_id, r[TR_COLS.TO_BRANCH], r[TR_COLS.RECEIVED_AT] || r[TR_COLS.DATE], 'transfer', q);
        });
      });
      const bs = bsRead_(), agg = new Map();
      getSheetData(SHEETS.PRODUCTS).filter(r => r[PROD_COLS.ID] !== '' && !isServiceProductRow_(r, serviceCategories)).forEach(r => agg.set(Number(r[PROD_COLS.ID]),
        { name: r[PROD_COLS.NAME], unit: r[PROD_COLS.UNIT] || 'pcs', active: r[PROD_COLS.IS_ACTIVE] == 1, purchased: 0, imported: 0, sold: 0, returned: 0, adjusted: 0, transfer: 0, after: 0, closing: viewQty_(bs, r) }));
      mv.forEach(x => { const a = agg.get(x.pid); if (!a) return; if (T && x.t > T) a.after += x.q; else if (!F || x.t >= F) a[x.k] += x.q; });
      const data = [];
      agg.forEach(a => {
        a.closing = r3(a.closing - a.after); // stock on the To date
        a.opening = r3(a.closing - a.purchased - a.imported - a.sold - a.returned - a.adjusted - a.transfer);
        a.sold = r3(-a.sold);
        if (a.active || a.opening || a.closing || a.sold || a.purchased || a.imported) { delete a.after; delete a.active; data.push(a); }
      });
      data.sort((a, b) => b.sold - a.sold || String(a.name).localeCompare(String(b.name)));
      const sum = f => r3(data.reduce((t, x) => t + x[f], 0));
      return { success: true, startupAmount, data, summary: { count: data.length, opening: sum('opening'), purchased: sum('purchased'), imported: sum('imported'), sold: sum('sold'), closing: sum('closing') } };
    }

    // stock out by invoice: every sold line
    if (reportType === 'stockInvoice') {
      const invs = saleInvs(), pm = prodMap_(), custMap = {}, used = new Set();
      getSheetData(SHEETS.CUSTOMERS).forEach(r => { custMap[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
      const data = getSheetData(SHEETS.INVOICE_ITEMS).filter(r => invs.has(String(r[INV_ITEM_COLS.INVOICE_ID]))).map(r => {
        const v = invs.get(String(r[INV_ITEM_COLS.INVOICE_ID])), p = pm.get(Number(r[INV_ITEM_COLS.PRODUCT_ID])), base = (p && p[PROD_COLS.UNIT]) || 'pcs';
        used.add(v[INV_COLS.ID]);
        return { inv_number: v[INV_COLS.INV_NUMBER], date: dateOnly_(v[INV_COLS.DATE]), customer: custMap[v[INV_COLS.CUSTOMER_ID]] || 'Unknown', status: v[INV_COLS.STATUS],
          product: p ? p[PROD_COLS.NAME] : 'Unknown', qty: parseFloat(r[INV_ITEM_COLS.QTY]) || 0, unit: r[INV_ITEM_COLS.UNIT] || base,
          base_qty: r3(baseQty_(r[INV_ITEM_COLS.QTY], r[INV_ITEM_COLS.UNIT_FACTOR])), base_unit: base, total: parseFloat(r[INV_ITEM_COLS.TOTAL]) || 0 };
      }).sort((a, b) => b.date.localeCompare(a.date) || String(b.inv_number).localeCompare(String(a.inv_number)));
      return { success: true, startupAmount, data, summary: { invoices: used.size, lines: data.length, qty: r3(data.reduce((t, x) => t + x.base_qty, 0)), total: data.reduce((t, x) => t + x.total, 0) } };
    }

    // stock sold per day per product
    if (reportType === 'stockSalesDate') {
      const invs = saleInvs(), pm = prodMap_(), agg = new Map();
      const day = v => dateOnly_(v);
      getSheetData(SHEETS.INVOICE_ITEMS).forEach(r => {
        const v = invs.get(String(r[INV_ITEM_COLS.INVOICE_ID]));
        if (!v) return;
        const pid = Number(r[INV_ITEM_COLS.PRODUCT_ID]), p = pm.get(pid), k = day(v[INV_COLS.DATE]) + '|' + pid;
        const a = agg.get(k) || agg.set(k, { date: day(v[INV_COLS.DATE]), product: p ? p[PROD_COLS.NAME] : 'Unknown', unit: (p && p[PROD_COLS.UNIT]) || 'pcs', qty: 0, amount: 0, invoices: new Set() }).get(k);
        a.qty += baseQty_(r[INV_ITEM_COLS.QTY], r[INV_ITEM_COLS.UNIT_FACTOR]); a.amount += parseFloat(r[INV_ITEM_COLS.TOTAL]) || 0; a.invoices.add(v[INV_COLS.ID]);
      });
      const data = Array.from(agg.values()).map(a => Object.assign(a, { qty: r3(a.qty), invoices: a.invoices.size }))
        .sort((a, b) => b.date.localeCompare(a.date) || b.qty - a.qty);
      return { success: true, startupAmount, data, summary: { days: new Set(data.map(x => x.date)).size, qty: r3(data.reduce((t, x) => t + x.qty, 0)), amount: data.reduce((t, x) => t + x.amount, 0) } };
    }

    return { success: false, message: 'Invalid report type' };
  } catch (error) {
    console.error('getReportData: ' + (error && error.stack || error));
    return { success: false, message: 'Failed to generate report' };
  }
}

// ==================== RETURNS / CREDIT NOTES ====================

function getReturns_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const data = getSheetData(SHEETS.RETURNS);
    const custMap = {}; getSheetData(SHEETS.CUSTOMERS).forEach(r => { custMap[r[CUST_COLS.ID]] = r[CUST_COLS.NAME]; });
    const userMap = {}; getSheetData(SHEETS.USERS).forEach(r => { userMap[r[USER_COLS.ID]] = r[USER_COLS.NAME]; });
    const bm = branchMap_();
    const returns = data.filter(r => inBr_(r[RET_COLS.BRANCH_ID])).map(r => ({
      id: r[RET_COLS.ID], ret_number: r[RET_COLS.RET_NUMBER], invoice_id: r[RET_COLS.INVOICE_ID],
      customer_id: r[RET_COLS.CUSTOMER_ID], customer_name: custMap[r[RET_COLS.CUSTOMER_ID]] || 'Unknown',
      date: dateOnly_(r[RET_COLS.DATE]),
      total_amount: r[RET_COLS.TOTAL_AMOUNT], reason: r[RET_COLS.REASON],
      created_by_name: userMap[r[RET_COLS.CREATED_BY]] || 'Unknown',
      branch_id: brOf_(r[RET_COLS.BRANCH_ID]), branch_name: brName_(bm, r[RET_COLS.BRANCH_ID]),
      created_at: r[RET_COLS.CREATED] instanceof Date ? r[RET_COLS.CREATED].toISOString() : r[RET_COLS.CREATED],
      subtotal: r[RET_COLS.SUBTOTAL] || 0, tax_amount: r[RET_COLS.TAX_AMOUNT] || 0,
      sgst_amount: r[RET_COLS.SGST_AMOUNT] || 0, cgst_amount: r[RET_COLS.CGST_AMOUNT] || 0, igst_amount: r[RET_COLS.IGST_AMOUNT] || 0
    }));
    return { success: true, data: returns.reverse() };
  } catch (error) { return { success: false, message: 'Failed to load returns' }; }
}

function getReturnItems_(returnId) {
  try {
    const items = findAllRowsByValue(SHEETS.RETURN_ITEMS, RET_ITEM_COLS.RETURN_ID, parseInt(returnId));
    return { success: true, data: items.map(r => ({
      id: r.data[0], product_name: getProductNameById(r.data[RET_ITEM_COLS.PRODUCT_ID]),
      qty: r.data[RET_ITEM_COLS.QTY], unit_price: r.data[RET_ITEM_COLS.UNIT_PRICE], total: r.data[RET_ITEM_COLS.TOTAL],
      hsn_code: r.data[RET_ITEM_COLS.HSN_CODE] || '', tax_rate: r.data[RET_ITEM_COLS.TAX_RATE] || 0,
      tax_amount: r.data[RET_ITEM_COLS.TAX_AMOUNT] || 0,
      sgst_rate: r.data[RET_ITEM_COLS.SGST_RATE] || 0, sgst_amt: r.data[RET_ITEM_COLS.SGST_AMT] || 0,
      cgst_rate: r.data[RET_ITEM_COLS.CGST_RATE] || 0, cgst_amt: r.data[RET_ITEM_COLS.CGST_AMT] || 0,
      igst_rate: r.data[RET_ITEM_COLS.IGST_RATE] || 0, igst_amt: r.data[RET_ITEM_COLS.IGST_AMT] || 0,
      unit: r.data[RET_ITEM_COLS.UNIT] || ''
    })) };
  } catch (error) { return { success: false, message: 'Failed to load return items' }; }
}

function addReturn_(retData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    const { invoice_id, reason, items } = retData;
    if (!invoice_id || !items || items.length === 0) return { success: false, message: 'Invoice and at least one item are required' };

    const inv = findRowByValue(SHEETS.INVOICES, INV_COLS.ID, parseInt(invoice_id));
    if (!inv) return { success: false, message: 'Invoice not found' };
    if (!inBr_(inv.data[INV_COLS.BRANCH_ID])) return deny_();

    const validItems = normLines_(items.filter(i => i.product_id && parseFloat(i.qty) > 0), prodMap_());
    if (!validItems || validItems.length === 0) return { success: false, message: 'Add at least one return item' };
    const bid = brOf_(inv.data[INV_COLS.BRANCH_ID]); // goods go back to the selling branch

    // get customer state for GST
    const custResult2 = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(inv.data[INV_COLS.CUSTOMER_ID]));
    const custState = custResult2 ? (custResult2.data[CUST_COLS.STATE] || '') : '';

    const sheet = getSheet(SHEETS.RETURNS);
    const itemSheet = getSheet(SHEETS.RETURN_ITEMS);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const retId = getNextId(SHEETS.RETURNS);
      const retNumber = getNextAutoNumber(SHEETS.RETURNS, RET_COLS.RET_NUMBER, 'RET');

      const t = docLines_(validItems, retId, custState, SHEETS.RETURN_ITEMS);
      const totalAmount = t.subtotal + t.tax;

      sheet.appendRow([retId, retNumber, parseInt(invoice_id), parseInt(inv.data[INV_COLS.CUSTOMER_ID]), getCurrentTimestamp(), totalAmount, reason || '', parseInt(userId), getCurrentTimestamp(), t.subtotal, t.tax, t.sgst, t.cgst, t.igst, bid]);
      if (t.rows.length > 0) itemSheet.getRange(itemSheet.getLastRow() + 1, 1, t.rows.length, t.rows[0].length).setValues(t.rows);

      // restore stock in base units
      moveStock_(movesOf_(qtyByProd_(t.rows, RET_ITEM_COLS.PRODUCT_ID, RET_ITEM_COLS.QTY, RET_ITEM_COLS.UNIT_FACTOR), bid, 1));

      // ledger: debit (reverse credit)
      const customerName = getCustomerNameById(inv.data[INV_COLS.CUSTOMER_ID]);
      createLedgerEntry('return', retId, retNumber, customerName, totalAmount, 0, 'Return / Credit Note');

      logActivity(userId, 'CREATE', 'Returns', retId);
      // return confirmation email
      try {
        const custResult = findRowByValue(SHEETS.CUSTOMERS, CUST_COLS.ID, parseInt(inv.data[INV_COLS.CUSTOMER_ID]));
        if (custResult && custResult.data[CUST_COLS.EMAIL]) {
          let retRows = '';
          validItems.forEach((i, idx) => { retRows += '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee;font-size:12px">' + sanitizeHtml(getProductNameById(i.product_id)) + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:center;font-size:12px">' + i.qty + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right;font-size:12px">' + (parseFloat(i.qty) * parseFloat(i.unit_price)).toFixed(2) + '</td></tr>'; });
          const retHtml = '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
            '<div style="background:#e65100;padding:20px;text-align:center"><h1 style="color:white;margin:0;font-size:18px">Return Confirmation</h1></div>' +
            '<div style="padding:24px;background:white;border:1px solid #e0e0e0;border-top:none">' +
            '<p style="font-size:14px;color:#333">Dear <strong>' + sanitizeHtml(custResult.data[CUST_COLS.NAME]) + '</strong>,</p>' +
            '<p style="font-size:14px;color:#555">Your return <strong>' + retNumber + '</strong> has been processed:</p>' +
            '<table style="width:100%;border-collapse:collapse;margin:15px 0"><thead><tr><th style="background:#001f3f;color:white;padding:8px 10px;text-align:left;font-size:11px">Product</th><th style="background:#001f3f;color:white;padding:8px 10px;text-align:center;font-size:11px">Qty</th><th style="background:#001f3f;color:white;padding:8px 10px;text-align:right;font-size:11px">Amount</th></tr></thead><tbody>' + retRows + '</tbody></table>' +
            '<div style="text-align:right;font-size:16px;font-weight:700;color:#e65100;padding:10px 0;border-top:2px solid #e65100">Credit Amount: ' + totalAmount.toFixed(2) + '</div>' +
            (reason ? '<div style="margin-top:10px;padding:10px;background:#f9f9f9;border-radius:3px;font-size:13px"><strong>Reason:</strong> ' + sanitizeHtml(reason) + '</div>' : '') +
            '</div></div>';
          MailApp.sendEmail({ to: custResult.data[CUST_COLS.EMAIL], subject: 'Return Confirmation - ' + retNumber, htmlBody: retHtml });
        }
      } catch(e) { /* email fail shouldn't block return */ }
      return { success: true, message: 'Return ' + retNumber + ' created. Stock restored.' };
    } finally { lock.releaseLock(); }
  } catch (error) { return { success: false, message: 'Failed to create return' }; }
}

// ==================== SIDEBAR COUNTS ====================

function getSidebarCounts_(_u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    // same scope as the pages they badge
    syncAutoOverpaymentInvoiceStatuses_();
    const invoices = getSheetData(SHEETS.INVOICES).filter(r => inBr_(r[INV_COLS.BRANCH_ID]));
    const products = getSheetData(SHEETS.PRODUCTS), bs = bsRead_();
    const pendingInvoices = invoices.filter(r => r[INV_COLS.STATUS] === 'pending' || r[INV_COLS.STATUS] === 'partial').length;
    const serviceCategories = serviceCategoryIds_();
    const lowStock = products.filter(r => r[PROD_COLS.IS_ACTIVE] == 1 && !isServiceProductRow_(r, serviceCategories) && viewQty_(bs, r) <= (parseFloat(r[PROD_COLS.REORDER_LEVEL]) || 0)).length;
    let pendingPOs = 0, pendingPayments = 0;
    const now = new Date();
    const overdue = invoices.filter(r => {
      if (r[INV_COLS.STATUS] === 'paid' || r[INV_COLS.STATUS] === 'cancelled') return false;
      if ((parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0) <= 0) return false;
      const dueDate = dateOnly_(r[INV_COLS.DUE_DATE]), invoiceDate = dateOnly_(r[INV_COLS.DATE]);
      const today = dateOnly_(now);
      return dueDate ? dueDate < today : (!!invoiceDate && (Date.parse(today + 'T00:00:00Z') - Date.parse(invoiceDate + 'T00:00:00Z')) > 30 * 86400000);
    }).length;
    if (can_('purchaseOrders', 'v')) pendingPOs = getSheetData(SHEETS.PURCHASE_ORDERS).filter(r => inBr_(r[PO_COLS.BRANCH_ID]) && r[PO_COLS.STATUS] === 'pending').length;
    if (can_('payments', 'v')) pendingPayments = invoices.filter(r => (parseFloat(r[INV_COLS.DUE_AMOUNT]) || 0) > 0).length;
    // transfers waiting for this branch to confirm
    const pendingTransfers = can_('transfers', 'v') ? getSheetData(SHEETS.TRANSFERS).filter(r => r[TR_COLS.ID] !== '' && trStatus_(r) === 'in_transit' && inBr_(r[TR_COLS.TO_BRANCH])).length : 0;
    return { success: true, data: { pendingInvoices, pendingPOs, pendingPayments, lowStock, overdue, pendingTransfers } };
  } catch (error) {
    return { success: true, data: { pendingInvoices: 0, pendingPOs: 0, pendingPayments: 0, lowStock: 0, overdue: 0, pendingTransfers: 0 } };
  }
}

// ==================== APP SETTINGS ====================

function getSettings_() {
  try {
    const data = getSheetData(SHEETS.SETTINGS);
    const settings = {};
    data.forEach(r => { if (r[0]) settings[r[0]] = r[1] || ''; });
    return { success: true, data: settings };
  } catch (error) {
    return { success: false, message: 'Failed to load settings' };
  }
}

// own page, own right; only the one key
function savePaymentMethods_(list) { return updateSettings_({ payment_methods: list }); }

function updateSettings_(settingsData, _u, _r) { let userId = CTX.id, role = CTX.role;
  try {
    if (!settingsData || typeof settingsData !== 'object') return { success: false, message: 'Nothing to save' };
    if ('payment_methods' in settingsData) {
      const l = cleanMethods_(settingsData.payment_methods);
      if (!l.length) return { success: false, message: 'Keep at least one payment method' };
      settingsData = Object.assign({}, settingsData, { payment_methods: l.join('\n') });
    }
    const sheet = getSheet(SHEETS.SETTINGS);
    const data = getSheetData(SHEETS.SETTINGS);

    Object.entries(settingsData).forEach(([key, value]) => {
      const idx = data.findIndex(r => r[0] === key);
      if (idx >= 0) { sheet.getRange(idx + 2, 2).setValue(value); }
      else { sheet.appendRow([key, value]); }
    });

    logActivity(userId, 'UPDATE', 'App_Settings', 0);
    return { success: true, message: 'Settings updated successfully', data: settingsData };
  } catch (error) {
    return { success: false, message: 'Failed to save settings' };
  }
}

// ==================== SETUP ====================

/**
 * Run this once to create all sheets with headers and demo data
 */
function setupDemoData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // dates spread sep 2025 - mar 2026
  const sep = '2025-09-15T10:00:00Z', oct = '2025-10-12T14:30:00Z', nov = '2025-11-18T11:00:00Z';
  const dec = '2025-12-10T09:00:00Z', jan = '2026-01-14T13:00:00Z', feb = '2026-02-20T15:00:00Z', mar = '2026-03-08T10:00:00Z';

  let tempSheet = ss.insertSheet('_TEMP_SETUP_');
  const allSheets = ss.getSheets();
  for (let i = 0; i < allSheets.length; i++) { if (allSheets[i].getName() !== '_TEMP_SETUP_') ss.deleteSheet(allSheets[i]); }

  function createSheet(name, headers, data) {
    const sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#001f3f').setFontColor('white');
    if (data && data.length > 0) sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    return sheet;
  }

  createSheet(SHEETS.USERS,
    ['ID', 'Name', 'Email', 'Password', 'Role', 'Is Active', 'Created At', 'Reset OTP'],
    [
      [1, 'Admin User', 'admin@demo.com', 'admin123', 'admin', 1, sep, ''],
      [2, 'User 1', 'user1@demo.com', 'user123', 'user', 1, sep, ''],
      [3, 'User 2', 'user2@demo.com', 'user123', 'user', 1, oct, '']
    ]
  );

  createSheet(SHEETS.CATEGORIES,
    ['ID', 'Name', 'Description', 'Is Active', 'Created At'],
    [
      [1, 'Category 1', 'Description for Category 1', 1, sep],
      [2, 'Category 2', 'Description for Category 2', 1, sep],
      [3, 'Category 3', 'Description for Category 3', 1, sep],
      [4, 'Service', 'Non-stock services', 1, sep]
    ]
  );

  createSheet(SHEETS.SUPPLIERS,
    ['ID', 'Name', 'Phone', 'Email', 'Address', 'Opening Balance', 'Is Active', 'Created At', 'State'],
    [
      [1, 'Supplier 1', '03001000001', 'supplier1@demo.com', 'House 1, Street 1, Demo City', 5000, 1, sep, 'Maharashtra'],
      [2, 'Supplier 2', '03001000002', 'supplier2@demo.com', 'House 2, Street 2, Demo City', 3000, 1, sep, 'Gujarat']
    ]
  );

  createSheet(SHEETS.PRODUCTS,
    ['ID', 'Name', 'Category ID', 'Supplier ID', 'SKU', 'Purchase Price', 'Sale Price', 'Stock Qty', 'Reorder Level', 'Unit', 'Is Active', 'Created At', 'Description', 'Image', 'Brand', 'HSN Code', 'Tax Rate', 'Discount %', 'Min Sale Price', 'Expiry Date', 'Location', 'Weight'],
    [
      [1, 'Product 1', 1, 1, 'SKU-001', 100, 150, 50, 10, 'pcs', 1, sep, 'Description for Product 1', 'https://picsum.photos/seed/prod1/200', 'Brand 1', '', 0, 0, 90, '', 'Rack A1', '500g'],
      [2, 'Product 2', 1, 2, 'SKU-002', 200, 300, 30, 5, 'pcs', 1, sep, 'Description for Product 2', 'https://picsum.photos/seed/prod2/200', 'Brand 2', '', 0, 5, 180, '', 'Rack B2', '1kg'],
      [3, 'Product 3', 2, 1, 'SKU-003', 50, 80, 100, 20, 'kg', 1, sep, 'Description for Product 3', 'https://picsum.photos/seed/prod3/200', 'Brand 1', '', 0, 0, 45, '', 'Rack C1', ''],
      [4, 'Product 4', 2, 2, 'SKU-004', 500, 700, 8, 10, 'pcs', 1, sep, 'Description for Product 4', 'https://picsum.photos/seed/prod4/200', 'Brand 3', '', 0, 10, 450, '', 'Rack A3', '2kg'],
      [5, 'Product 5', 3, 1, 'SKU-005', 75, 120, 60, 15, 'litre', 1, sep, 'Description for Product 5', 'https://picsum.photos/seed/prod5/200', 'Brand 2', '', 0, 0, 65, '', 'Rack D1', '1L']
    ]
  );

  createSheet(SHEETS.CUSTOMERS,
    ['ID', 'Name', 'Phone', 'Email', 'Address', 'Opening Balance', 'Is Active', 'Created At', 'State'],
    [
      [1, 'Customer 1', '03001000001', 'customer1@demo.com', 'House 1, Street 1, Demo City', 0, 1, sep, 'Maharashtra'],
      [2, 'Customer 2', '03001000002', 'customer2@demo.com', 'House 2, Street 2, Demo City', 1000, 1, sep, 'Gujarat'],
      [3, 'Customer 3', '03001000003', 'customer3@demo.com', 'House 3, Street 3, Demo City', 0, 1, sep, 'Maharashtra']
    ]
  );

  // POs: Sep (received+paid), Nov (received+paid Dec), Feb (pending)
  createSheet(SHEETS.PURCHASE_ORDERS,
    ['ID', 'PO Number', 'Supplier ID', 'Date', 'Status', 'Total Amount', 'Paid Amount', 'Due Amount', 'Notes', 'Created By', 'Created At', 'Subtotal', 'Tax Amount', 'SGST Amount', 'CGST Amount', 'IGST Amount'],
    [
      [1, 'PO-0001', 1, sep, 'received', 2500, 2500, 0, 'Sample note for PO 1', 1, sep, 2500, 0, 0, 0, 0],
      [2, 'PO-0002', 2, nov, 'received', 4000, 4000, 0, 'Sample note for PO 2', 1, nov, 4000, 0, 0, 0, 0],
      [3, 'PO-0003', 1, feb, 'pending', 3000, 0, 3000, 'Sample note for PO 3', 1, feb, 3000, 0, 0, 0, 0]
    ]
  );

  createSheet(SHEETS.PO_ITEMS,
    ['ID', 'PO ID', 'Product ID', 'Qty', 'Unit Price', 'Total', 'HSN Code', 'Tax Rate', 'Tax Amount', 'SGST Rate', 'SGST Amt', 'CGST Rate', 'CGST Amt', 'IGST Rate', 'IGST Amt'],
    [
      [1, 1, 1, 10, 100, 1000, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [2, 1, 3, 30, 50, 1500, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [3, 2, 2, 10, 200, 2000, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [4, 2, 4, 4, 500, 2000, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [5, 3, 5, 20, 75, 1500, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [6, 3, 3, 30, 50, 1500, '', 0, 0, 0, 0, 0, 0, 0, 0]
    ]
  );

  // Invoices: Oct(paid), Nov(paid), Dec(partial), Jan(paid), Feb(pending), Mar(pending)
  createSheet(SHEETS.INVOICES,
    ['ID', 'Invoice Number', 'Customer ID', 'Date', 'Status', 'Subtotal', 'Discount', 'Total Amount', 'Paid Amount', 'Due Amount', 'Notes', 'Created By', 'Created At', 'Due Date', 'Payment Terms', 'Tax Amount', 'Shipping', 'Reference', 'Type', 'Billing Address', 'SGST Amount', 'CGST Amount', 'IGST Amount'],
    [
      [1, 'INV-0001', 1, oct, 'paid', 1500, 0, 1500, 1500, 0, 'Sample note for Invoice 1', 1, oct, '2025-11-11T00:00:00Z', 'net_30', 0, 0, '', 'invoice', 'House 1, Street 1, Demo City', 0, 0, 0],
      [2, 'INV-0002', 2, nov, 'paid', 2100, 100, 2000, 2000, 0, 'Sample note for Invoice 2', 1, nov, '2025-12-03T00:00:00Z', 'net_15', 0, 0, '', 'invoice', 'House 2, Street 2, Demo City', 0, 0, 0],
      [3, 'INV-0003', 3, dec, 'partial', 1400, 0, 1400, 800, 600, 'Sample note for Invoice 3', 1, dec, '2026-01-09T00:00:00Z', 'net_30', 0, 0, '', 'invoice', 'House 3, Street 3, Demo City', 0, 0, 0],
      [4, 'INV-0004', 1, jan, 'paid', 1100, 0, 1100, 1100, 0, 'Sample note for Invoice 4', 1, jan, '2026-02-13T00:00:00Z', 'net_30', 0, 0, '', 'invoice', 'House 1, Street 1, Demo City', 0, 0, 0],
      [5, 'INV-0005', 2, feb, 'pending', 1600, 0, 1700, 0, 1700, 'Sample note for Invoice 5', 1, feb, '2026-03-22T00:00:00Z', 'net_30', 0, 100, '', 'invoice', 'House 2, Street 2, Demo City', 0, 0, 0],
      [6, 'INV-0006', 3, mar, 'pending', 600, 0, 600, 0, 600, 'Sample note for Invoice 6', 1, mar, '', '', 0, 0, '', 'invoice', '', 0, 0, 0]
    ]
  );

  createSheet(SHEETS.INVOICE_ITEMS,
    ['ID', 'Invoice ID', 'Product ID', 'Qty', 'Unit Price', 'Discount', 'Total', 'Tax Rate', 'Tax Amount', 'HSN Code', 'SGST Rate', 'SGST Amt', 'CGST Rate', 'CGST Amt', 'IGST Rate', 'IGST Amt'],
    [
      [1, 1, 1, 5, 150, 0, 750, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [2, 1, 3, 10, 80, 50, 750, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [3, 2, 2, 5, 300, 0, 1500, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [4, 2, 5, 5, 120, 0, 600, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [5, 3, 4, 2, 700, 0, 1400, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [6, 4, 3, 10, 80, 0, 800, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [7, 4, 1, 2, 150, 0, 300, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [8, 5, 2, 3, 300, 0, 900, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [9, 5, 4, 1, 700, 0, 700, 0, 0, '', 0, 0, 0, 0, 0, 0],
      [10, 6, 5, 5, 120, 0, 600, 0, 0, '', 0, 0, 0, 0, 0, 0]
    ]
  );

  // Payments: cash/bank/online mix
  createSheet(SHEETS.PAYMENTS,
    ['ID', 'Type', 'Reference ID', 'Reference Number', 'Amount', 'Method', 'Date', 'Notes', 'Created By', 'Created At', 'Return Amount', 'Return Reason', 'Return Method'],
    [
      [1, 'customer', 1, 'INV-0001', 1500, 'cash', oct, 'Full payment', 1, oct],
      [2, 'customer', 2, 'INV-0002', 2000, 'bank', nov, 'Full payment', 1, nov],
      [3, 'customer', 3, 'INV-0003', 800, 'online', dec, 'Partial payment', 1, dec],
      [4, 'customer', 4, 'INV-0004', 1100, 'cash', jan, 'Full payment', 1, jan],
      [5, 'supplier', 1, 'PO-0001', 2500, 'bank', sep, 'Full payment to supplier', 1, sep],
      [6, 'supplier', 2, 'PO-0002', 4000, 'bank', dec, 'Full payment to supplier', 1, dec]
    ]
  );

  // Ledger: chronological running balance
  createSheet(SHEETS.LEDGER,
    ['ID', 'Date', 'Type', 'Reference ID', 'Reference Number', 'Party Name', 'Debit', 'Credit', 'Balance', 'Notes', 'Created At'],
    [
      [1,  sep, 'purchase',    1, 'PO-0001',  'Supplier 1',  2500, 0,    2500,   'Purchase Order created',   sep],
      [2,  sep, 'payment_out', 5, 'PO-0001',  'Supplier 1',  2500, 0,    5000,   'Payment made to supplier', sep],
      [3,  sep, 'expense',     1, 'EXP-0001', 'Landlord',    15000,0,    20000,  'Rent expense',             sep],
      [4,  oct, 'invoice',     1, 'INV-0001', 'Customer 1',  0,    1500, 18500,  'Invoice created',          oct],
      [5,  oct, 'payment_in',  1, 'INV-0001', 'Customer 1',  0,    1500, 17000,  'Payment received',         oct],
      [6,  oct, 'expense',     2, 'EXP-0002', 'Power Company',2500,0,    19500,  'Utilities expense',        oct],
      [7,  nov, 'purchase',    2, 'PO-0002',  'Supplier 2',  4000, 0,    23500,  'Purchase Order created',   nov],
      [8,  nov, 'invoice',     2, 'INV-0002', 'Customer 2',  0,    2000, 21500,  'Invoice created',          nov],
      [9,  nov, 'payment_in',  2, 'INV-0002', 'Customer 2',  0,    2000, 19500,  'Payment received',         nov],
      [10, nov, 'expense',     3, 'EXP-0003', 'Courier',     800,  0,    20300,  'Transport expense',        nov],
      [11, dec, 'invoice',     3, 'INV-0003', 'Customer 3',  0,    1400, 18900,  'Invoice created',          dec],
      [12, dec, 'payment_in',  3, 'INV-0003', 'Customer 3',  0,    800,  18100,  'Payment received',         dec],
      [13, dec, 'payment_out', 6, 'PO-0002',  'Supplier 2',  4000, 0,    22100,  'Payment made to supplier', dec],
      [14, dec, 'expense',     4, 'EXP-0004', 'Employee 1',  25000,0,    47100,  'Salary expense',           dec],
      [15, dec, 'return',      1, 'RET-0001', 'Customer 1',  150,  0,    47250,  'Return / Credit Note',     dec],
      [16, jan, 'invoice',     4, 'INV-0004', 'Customer 1',  0,    1100, 46150,  'Invoice created',          jan],
      [17, jan, 'payment_in',  4, 'INV-0004', 'Customer 1',  0,    1100, 45050,  'Payment received',         jan],
      [18, jan, 'expense',     5, 'EXP-0005', 'ISP',         3000, 0,    48050,  'Utilities expense',        jan],
      [19, feb, 'purchase',    3, 'PO-0003',  'Supplier 1',  3000, 0,    51050,  'Purchase Order created',   feb],
      [20, feb, 'invoice',     5, 'INV-0005', 'Customer 2',  0,    1700, 49350,  'Invoice created',          feb],
      [21, feb, 'expense',     6, 'EXP-0006', 'Technician',  1500, 0,    50850,  'Maintenance expense',      feb],
      [22, feb, 'return',      2, 'RET-0002', 'Customer 3',  700,  0,    51550,  'Return / Credit Note',     feb],
      [23, mar, 'invoice',     6, 'INV-0006', 'Customer 3',  0,    600,  50950,  'Invoice created',          mar]
    ]
  );

  createSheet(SHEETS.STOCK_ADJUSTMENTS,
    ['ID', 'Product ID', 'Type', 'Qty', 'Reason', 'Adjusted By', 'Created At'],
    [
      [1, 4, 'add', 5, 'Sample note for adjustment 1', 1, jan]
    ]
  );

  createSheet(SHEETS.LOGS,
    ['ID', 'User ID', 'Username', 'Action', 'Table', 'Record ID', 'Created'],
    [
      [1, 1, 'Admin User', 'LOGIN', 'Users', 1, sep],
      [2, 1, 'Admin User', 'CREATE', 'Products', 1, sep],
      [3, 1, 'Admin User', 'CREATE', 'Purchase_Orders', 1, sep],
      [4, 1, 'Admin User', 'CREATE', 'Invoices', 1, oct],
      [5, 1, 'Admin User', 'CREATE', 'Payments', 1, oct],
      [6, 1, 'Admin User', 'CREATE', 'Purchase_Orders', 2, nov],
      [7, 1, 'Admin User', 'CREATE', 'Invoices', 2, nov],
      [8, 1, 'Admin User', 'CREATE', 'Invoices', 3, dec],
      [9, 1, 'Admin User', 'CREATE', 'Invoices', 4, jan],
      [10, 1, 'Admin User', 'CREATE', 'Returns', 1, dec],
      [11, 1, 'Admin User', 'CREATE', 'Expenses', 1, sep],
      [12, 2, 'User 1', 'LOGIN', 'Users', 2, feb],
      [13, 1, 'Admin User', 'CREATE', 'Invoices', 5, feb],
      [14, 1, 'Admin User', 'CREATE', 'Returns', 2, feb],
      [15, 1, 'Admin User', 'CREATE', 'Invoices', 6, mar]
    ]
  );

  createSheet(SHEETS.EXPENSES,
    ['ID', 'Date', 'Category', 'Amount', 'Description', 'Paid To', 'Payment Method', 'Created By', 'Created At'],
    [
      [1, sep, 'Rent', 15000, 'Monthly shop rent', 'Landlord', 'bank', 1, sep],
      [2, oct, 'Utilities', 2500, 'Electricity bill', 'Power Company', 'cash', 1, oct],
      [3, nov, 'Transport', 800, 'Delivery charges', 'Courier', 'cash', 1, nov],
      [4, dec, 'Salary', 25000, 'Staff salary', 'Employee 1', 'bank', 1, dec],
      [5, jan, 'Utilities', 3000, 'Internet bill', 'ISP', 'online', 1, jan],
      [6, feb, 'Maintenance', 1500, 'AC repair', 'Technician', 'cash', 1, feb]
    ]
  );

  createSheet(SHEETS.RETURNS,
    ['ID', 'Return Number', 'Invoice ID', 'Customer ID', 'Date', 'Total Amount', 'Reason', 'Created By', 'Created At', 'Subtotal', 'Tax Amount', 'SGST Amount', 'CGST Amount', 'IGST Amount'],
    [
      [1, 'RET-0001', 1, 1, dec, 150, 'Damaged product', 1, dec, 150, 0, 0, 0, 0],
      [2, 'RET-0002', 3, 3, feb, 700, 'Wrong item delivered', 1, feb, 700, 0, 0, 0, 0]
    ]
  );

  createSheet(SHEETS.RETURN_ITEMS,
    ['ID', 'Return ID', 'Product ID', 'Qty', 'Unit Price', 'Total', 'HSN Code', 'Tax Rate', 'Tax Amount', 'SGST Rate', 'SGST Amt', 'CGST Rate', 'CGST Amt', 'IGST Rate', 'IGST Amt'],
    [
      [1, 1, 1, 1, 150, 150, '', 0, 0, 0, 0, 0, 0, 0, 0],
      [2, 2, 4, 1, 700, 700, '', 0, 0, 0, 0, 0, 0, 0, 0]
    ]
  );

  createSheet(SHEETS.SETTINGS,
    ['Key', 'Value'],
    [
      ['currency', 'Rs'],
      ['app_name', 'Billing & Inventory'],
      ['logo', ''],
      ['business_state', 'Maharashtra'],
      ['gstin', ''],
      ['business_address', ''],
      ['business_phone', '']
    ]
  );

  // branches, branch stock, transfers, roles on the fresh sheets
  PropertiesService.getScriptProperties().deleteProperty('SCHEMA_V');
  CacheService.getScriptCache().removeAll(['schema_v', 'rbac_roles']);
  ensureSchema_();

  tempSheet = ss.getSheetByName('_TEMP_SETUP_');
  if (tempSheet) ss.deleteSheet(tempSheet);

  return 'Demo data setup complete! Admin: admin@demo.com / admin123 | User: user1@demo.com / user123';
}
