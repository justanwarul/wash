/**
 * =========================================================================
 * WASH & PRINT STATUS PORTAL — COMBINED SINGLE BACKEND FILE (Code.gs)
 * Contains: 01_Config, 02_Setup, 03_Router, 04_Auth, 05_Orders,
 *           06_Transactions, 07_Summary, 08_Utils
 * Deploy with: Single_File_Bundle/Index.html
 * =========================================================================
 */


/* =========================================================================
 * SECTION: 01_Config.gs
 * ========================================================================= */
/**
 * 01_Config.gs
 * Wash & Print Portal — Central Configuration (32-Column Single-Row Schema)
 */
const CONFIG = {
  APP_VERSION: 'v2.0.0',
  SHEETS: {
    USERS: 'Users',
    ORDERS: 'Orders',
    TRANSACTIONS: 'Transactions',
    SUMMARY: 'Summary',
    AUDIT: 'AuditLog'
  },

  HEADERS: {
    USERS: ['UserID', 'Name', 'PIN', 'Role', 'Status', 'Can Add Entry', 'Can Edit Own Entries', 'Can Edit All Entries', 'Can Delete Entries', 'Can Export and Share', 'Can View Alerts', 'Can Manage Users'],
    ORDERS: [
      'Buyer', 'Internal Ref', 'Style', 'Color',
      'Order Qty', 'Wash Location', 'Line', 'Status'
    ],
    TRANSACTIONS: [
      'TxID', 'Date', 'Buyer', 'Internal Ref', 'Style', 'Color', 'Line No',
      'Sewing Input', 'Sewing Output', 'Sewing Reject',
      'Wash Location', 'Wash Send', 'Wash Send Challan No', 'Wash Receive', 'Wash Receive Challan No',
      'Wash Practical Qty', 'Wash Short/Excess',
      'Print Location', 'Print Send', 'Print Send Challan No', 'Print Receive', 'Print Receive Challan No',
      'Print Practical Qty', 'Print Short/Excess',
      'Heat Seal Send', 'Heat Seal Receive',
      'Finishing Send', 'Finishing Send Challan No',
      'Remarks', 'Entered By', 'Updated By', 'Timestamp'
    ],
    SUMMARY: [
      'Buyer', 'Internal Ref', 'Style', 'Color', 'Order Qty', 'Line',
      'Sewing Input', 'Sewing Output', 'Sewing Reject', 'Sewing Balance',
      'Wash Send', 'Wash Receive', 'Wash Balance', 'Wash Short/Excess',
      'Print Send', 'Print Receive', 'Print Direct', 'Print Short/Excess',
      'Heat Seal Send', 'Heat Seal Receive',
      'Finishing Send', 'Status'
    ],
    AUDIT: ['Timestamp', 'User', 'Action', 'Target / Ref', 'Details']
  },

  // Clean Deep Green Theme (Original)
  THEME: {
    HEADER_DARK: '#037053',   // Deep Green
    HEADER_MAIN: '#048A66',   // Medium Green
    ACCENT_ORANGE: '#0F766E', // Clean Teal Accent
    TOTAL_BG: '#E6F4F1',      // Soft Green Tint
    ROW_ALT: '#F1F5F9',       // Clean Light Slate
    TEXT_DARK: '#1E293B',
    DANGER: '#DC2626',
    SUCCESS: '#047857'
  },

  TAGS: {
    DIRECT_FINISH: '[DIRECT TO FINISHING]'
  },

  // নতুন ভ্যালিডেশন নিয়ম (Centralized Flags)
  VALIDATION: {
    REQUIRE_WASH_SEND_CHALLAN: true,
    REQUIRE_WASH_RECEIVE_CHALLAN: true,
    REQUIRE_PRINT_SEND_CHALLAN: true,
    REQUIRE_PRINT_RECEIVE_CHALLAN: true,
    REQUIRE_HEATSEAL_CHALLAN: false,
    REQUIRE_FINISHING_SEND_CHALLAN: true,
    ALLOW_DIRECT_FINISH_NO_CHALLAN: true
  },

  DEFAULTS: {
    WASH_LOC: 'LKL',
    PRINT_LOC: 'IN-HOUSE'
  },

  ROLES: {
    OWNER: 'OWNER',
    SUB_OWNER: 'SUB_OWNER',
    ADMIN: 'ADMIN',
    USER: 'USER'
  },
  USER_PERMISSIONS: [
    { key: 'addEntry', header: 'Can Add Entry' },
    { key: 'editOwn', header: 'Can Edit Own Entries' },
    { key: 'editAll', header: 'Can Edit All Entries' },
    { key: 'deleteEntries', header: 'Can Delete Entries' },
    { key: 'exportShare', header: 'Can Export and Share' },
    { key: 'viewAlerts', header: 'Can View Alerts' },
    { key: 'manageUsers', header: 'Can Manage Users' }
  ],

  // Protected Owner Account (Cannot be deleted or edited by anyone else)
  DEFAULT_OWNER: {
    USER_ID: 'OWN-001',
    NAME: 'MD ANWARUL ISLAM',
    PIN: '1234',
    ROLE: 'OWNER',
    STATUS: 'Active'
  },

  CACHE: {
    SUMMARY_KEY: 'WP_PORTAL_SUMMARY_V4',
    META_KEY: 'WP_PORTAL_META_V4',
    TTL_SECONDS: 180
  },

  TIMEZONE: 'Asia/Dhaka'
};

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function apiAuthorizePermission(pin, permission) {
  return safeCall_(() => {
    requirePermission_(pin, permission);
    return { ok: true };
  });
}

function normalizeUserPermissions_(requested, role) {
  const defaults = defaultUserPermissions_(role);
  const source = requested && typeof requested === 'object' ? requested : {};
  return CONFIG.USER_PERMISSIONS.reduce((permissions, p) => {
    permissions[p.key] = source[p.key] === undefined ? defaults[p.key] : source[p.key] === true;
    return permissions;
  }, {});
}

function getSheetByName_(name) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet not found: ' + name + '. Please run setup() first.');
  }
  return sheet;
}


/* =========================================================================
 * SECTION: 02_Setup.gs
 * ========================================================================= */
/**
- 02_Setup.gs
- Run setup() once to initialize sheets, headers, Owner account, center alignment & cleanup.
- Includes safe Unlock -> Import -> Auto Re-lock helpers for protected sheets.
 */
function setup() {
  const ss = getSpreadsheet_();
  const headerBg = (CONFIG.THEME && CONFIG.THEME.HEADER_DARK) ? CONFIG.THEME.HEADER_DARK : '#037053';

  Object.keys(CONFIG.SHEETS).forEach(key => {
    const name = CONFIG.SHEETS[key];
    const headers = CONFIG.HEADERS[key];
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);

    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground(headerBg)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(true);
    sheet.setFrozenRows(1);

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, headers.length)
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
    }
  });

  ensureOwnerExists_();
  ensureUserPermissionColumns_();
  removeUnneededSheets_();
  protectPortalSheets_();
}

/** Custom Google Sheet menu for quick Owner control */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Wash & Print Admin')
      .addItem('Re-lock All Portal Sheets', 'protectPortalSheets_')
      .addItem('Unlock Sheets for Manual Edit', 'unprotectPortalSheets_')
      .addSeparator()
      .addItem('Fix Text Numbers in Transactions', 'fixTransactionTextNumbers')
      .addToUi();
  } catch (e) {}
}

/** Converts comma-formatted text numbers in Transactions sheet into real numbers (#,##0) */
function fixTransactionTextNumbers() {
  return withUnlockedSheets_(() => {
    const sh = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return;

    // H=8, I=9, J=10, L=12, N=14, P=16, Q=17, S=19, U=21, W=23, X=24, Y=25, Z=26, AA=27
    const numCols = [8, 9, 10, 12, 14, 16, 17, 19, 21, 23, 24, 25, 26, 27];
    const range = sh.getRange(2, 1, lastRow - 1, CONFIG.HEADERS.TRANSACTIONS.length);
    const values = range.getValues();

    for (let r = 0; r < values.length; r++) {
      for (const col of numCols) {
        const idx = col - 1;
        const raw = values[r][idx];
        if (typeof raw === 'string') {
          const cleaned = raw.replace(/,/g, '').trim();
          values[r][idx] = cleaned === '' ? 0 : (Number(cleaned) || 0);
        }
      }
    }
    range.setValues(values);

    numCols.forEach(col => {
      sh.getRange(2, col, lastRow - 1, 1).setNumberFormat('#,##0');
    });

    try { CacheService.getScriptCache().remove(CONFIG.CACHE.SUMMARY_KEY); } catch (e) {}
    try { CacheService.getScriptCache().remove(CONFIG.CACHE.META_KEY); } catch (e) {}
    if (typeof rebuildSummarySheet_ === 'function') rebuildSummarySheet_();
  });
}

/** Deletes any extra/unused tabs not listed in CONFIG.SHEETS */
function removeUnneededSheets_() {
  const ss = getSpreadsheet_();
  const keep = new Set(Object.keys(CONFIG.SHEETS).map(k => CONFIG.SHEETS[k]));
  ss.getSheets().forEach(sh => {
    if (!keep.has(sh.getName()) && ss.getSheets().length > 1) {
      ss.deleteSheet(sh);
    }
  });
}

/** Adds warning protection to prevent accidental edits/deletes directly from Google Sheet */
function protectPortalSheets_() {
  const ss = getSpreadsheet_();
  const ownerEmail = Session.getEffectiveUser().getEmail();
  Object.keys(CONFIG.SHEETS).forEach(key => {
    const sh = ss.getSheetByName(CONFIG.SHEETS[key]);
    if (!sh) return;
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
    const protection = sh.protect().setDescription('Managed by Wash & Print Portal');
    if (ownerEmail) {
      protection.addEditor(ownerEmail);
      protection.removeEditors(protection.getEditors().filter(u => u.getEmail() !== ownerEmail));
    }
    // সরাসরি গুগল শিটে কিছু ডিলিট/এডিট করতে গেলে সতর্কতা পপ-আপ দেখাবে
    protection.setWarningOnly(true);
  });
}

/** Temporarily removes sheet protections managed by this portal */
function unprotectPortalSheets_() {
  const ss = getSpreadsheet_();
  Object.keys(CONFIG.SHEETS).forEach(key => {
    const sh = ss.getSheetByName(CONFIG.SHEETS[key]);
    if (!sh) return;
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => {
      if (p.getDescription() === 'Managed by Wash & Print Portal') {
        p.remove();
      }
    });
  });
}

/**
- Safely runs any import/maintenance callback with sheets unlocked,
- then ALWAYS re-locks them afterward.
 */
function withUnlockedSheets_(fn) {
  unprotectPortalSheets_();
  try {
    return fn();
  } finally {
    protectPortalSheets_();
  }
}


/* =========================================================================
 * SECTION: 03_Router.gs
 * ========================================================================= */
/**
 * 03_Router.gs
 * Web App Entry Point & API Endpoints for Wash & Print Portal
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.ping === '1') {
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: true,
        service: 'Wash & Print Portal API',
        version: CONFIG.APP_VERSION
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Wash & Print Portal ' + CONFIG.APP_VERSION)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * HTTP POST API Router for GitHub Pages & Android App (CORS-safe via text/plain)
 */
function doPost(e) {
  const out = (obj) => ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const fnName = req && req.fn ? String(req.fn).trim() : '';
    const args = (req && Array.isArray(req.args)) ? req.args : [];

    const API_HANDLERS = {
      apiGetSummary: apiGetSummary,
      apiGetMeta: apiGetMeta,
      apiGetDataVersion: apiGetDataVersion,
      apiGetTransactions: apiGetTransactions,
      apiGetAllTransactions: apiGetAllTransactions,
      apiGetAllTransactionsForAlerts: apiGetAllTransactionsForAlerts,
      apiAuthorizePermission: apiAuthorizePermission,
      apiGetDailySummary: apiGetDailySummary,
      apiLogin: apiLogin,
      apiListUsers: apiListUsers,
      apiAddUser: apiAddUser,
      apiUpdateUser: apiUpdateUser,
      apiDeleteUser: apiDeleteUser,
      apiChangePin: apiChangePin,
      apiAddTx: apiAddTx,
      apiUpdateTx: apiUpdateTx,
      apiDeleteTx: apiDeleteTx,
      apiAddOrder: apiAddOrder,
      apiUpdateOrder: apiUpdateOrder,
      apiUpdateOrderStatus: apiUpdateOrderStatus,
      apiGetAuditLog: apiGetAuditLog,
      apiUnlockSheets: apiUnlockSheets,
      apiLockSheets: apiLockSheets,
      apiBulkImport: apiBulkImport
    };

    if (!fnName || !Object.prototype.hasOwnProperty.call(API_HANDLERS, fnName)) {
      return out({ ok: false, error: 'Unknown or disallowed API function: ' + fnName });
    }

    const result = API_HANDLERS[fnName].apply(null, args);
    return out(result);
  } catch (err) {
    return out({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function safeCall_(fn) {
  try {
    return fn();
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}

/* --- Public Read Endpoints --- */
function apiGetSummary(forceRefresh) {
  return safeCall_(() => getSummaryData_(!!forceRefresh));
}

function apiGetMeta() {
  return safeCall_(() => (typeof getMetaData_ === 'function') ? getMetaData_() : getOrdersMeta_());
}

function apiGetDataVersion() {
  return safeCall_(() => getDataVersion_());
}

function apiGetTransactions(buyer, internalRef, style, color) {
  return safeCall_(() => getStyleTransactions_({ buyer, internalRef, style, color }));
}

function apiGetAllTransactions(limit) {
  return safeCall_(() => getRecentTransactions_({ limit: limit || 5000 }));
}

function apiGetAllTransactionsForAlerts(pin) {
  return safeCall_(() => {
    requirePermission_(pin, 'viewAlerts');
    return getRecentTransactions_({ limit: 5000 });
  });
}

function apiGetDailySummary(dateStr) {
  return safeCall_(() => getDailySummary_(dateStr));
}

/* --- Auth & User Management --- */
function apiLogin(pin) {
  return safeCall_(() => loginWithPin_(pin));
}

function apiListUsers(pin) {
  return safeCall_(() => listUsers_(pin));
}

function apiAddUser(pin, data) {
  return safeCall_(() => addUser_(pin, data));
}

function apiUpdateUser(pin, data) {
  return safeCall_(() => updateUser_(pin, data));
}

function apiDeleteUser(pin, targetUserId) {
  return safeCall_(() => deleteUser_(pin, targetUserId));
}

function apiChangePin(pin, targetUserId, newPin) {
  return safeCall_(() => changePin_(pin, targetUserId, newPin));
}

/* --- Transactions (USER can Add/Edit; only OWNER/ADMIN can Delete) --- */
function apiAddTx(pin, data) {
  return safeCall_(() => addTransaction_(pin, data));
}

function apiUpdateTx(pin, data) {
  return safeCall_(() => updateTransaction_(pin, data));
}

function apiDeleteTx(pin, txId) {
  return safeCall_(() => deleteTransaction_(pin, txId));
}

/* --- Orders & Audit --- */
function apiAddOrder(pin, data) {
  return safeCall_(() => addOrder_(pin, data));
}

function apiUpdateOrder(pin, data) {
  return safeCall_(() => updateOrder_(pin, data));
}

function apiUpdateOrderStatus(pin, data) {
  return safeCall_(() => updateOrderStatus_(pin, data));
}

function apiGetAuditLog(pin) {
  return safeCall_(() => {
    requireAdminOrOwner_(pin);
    return getAuditLog_(250);
  });
}

/* --- Protected Sheet Safe Maintenance (Owner Only) --- */
function apiUnlockSheets(pin) {
  return safeCall_(() => {
    const actor = authenticate_(pin);
    if (actor.role !== CONFIG.ROLES.OWNER) {
      throw new Error('Only the Owner can unlock portal sheets.');
    }
    unprotectPortalSheets_();
    return { ok: true, message: 'All portal sheets unlocked temporarily.' };
  });
}

function apiLockSheets(pin) {
  return safeCall_(() => {
    const actor = authenticate_(pin);
    if (actor.role !== CONFIG.ROLES.OWNER) {
      throw new Error('Only the Owner can lock portal sheets.');
    }
    protectPortalSheets_();
    return { ok: true, message: 'All portal sheets are now locked.' };
  });
}

function apiBulkImport(pin, payload) {
  return safeCall_(() => {
    const actor = authenticate_(pin);
    if (actor.role !== CONFIG.ROLES.OWNER) {
      throw new Error('Only the Owner can run bulk import.');
    }
    return withUnlockedSheets_(() => {
      const ordersSheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
      const txSheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
      let importedOrders = 0;
      let importedTxs = 0;

      if (payload && Array.isArray(payload.orders) && payload.orders.length) {
        ordersSheet.getRange(ordersSheet.getLastRow() + 1, 1, payload.orders.length, CONFIG.HEADERS.ORDERS.length)
          .setValues(payload.orders)
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');
        importedOrders = payload.orders.length;
      }

      if (payload && Array.isArray(payload.transactions) && payload.transactions.length) {
        txSheet.getRange(txSheet.getLastRow() + 1, 1, payload.transactions.length, CONFIG.HEADERS.TRANSACTIONS.length)
          .setValues(payload.transactions)
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');
        importedTxs = payload.transactions.length;
      }

      try { CacheService.getScriptCache().remove(CONFIG.CACHE.SUMMARY_KEY); } catch (e) {}
      try { CacheService.getScriptCache().remove(CONFIG.CACHE.META_KEY); } catch (e) {}
      if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();

      return {
        ok: true,
        message: `Imported ${importedOrders} order(s) & ${importedTxs} transaction(s). Sheets auto-locked!`
      };
    });
  });
}


/* =========================================================================
 * SECTION: 04_Auth.gs
 * ========================================================================= */
/**
 * 04_Auth.gs
 * Role Hierarchy: OWNER > ADMIN/SUB_OWNER > USER
 * - OWNER is completely hidden from User List for anyone except OWNER.
 * - OWNER can change OWNER's, any ADMIN's, and any USER's PIN.
 * - ADMIN can change own PIN and any USER's PIN (NOT another ADMIN or OWNER).
 * - USER can change ONLY their own PIN.
 * - OWNER cannot be deleted, disabled, or modified by anyone else.
 */
function ensureOwnerExists_() {
  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3] || '').trim().toUpperCase() === CONFIG.ROLES.OWNER ||
        String(data[i][0] || '').trim().toUpperCase() === CONFIG.DEFAULT_OWNER.USER_ID) {
      return;
    }
  }
  const o = CONFIG.DEFAULT_OWNER;
  sheet.appendRow([o.USER_ID, o.NAME, "'" + o.PIN, o.ROLE, o.STATUS]);
}

function ensureUserPermissionColumns_() {
  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const current = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
  const headers = current.map(v => String(v || '').trim());
  CONFIG.USER_PERMISSIONS.forEach(p => {
    if (headers.indexOf(p.header) === -1) {
      headers.push(p.header);
      sheet.getRange(1, headers.length).setValue(p.header)
        .setBackground(CONFIG.THEME.HEADER_DARK).setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    }
  });
  return CONFIG.USER_PERMISSIONS.reduce((map, p) => {
    map[p.key] = headers.indexOf(p.header);
    return map;
  }, {});
}

function defaultUserPermissions_(role) {
  const normalizedRole = String(role || CONFIG.ROLES.USER).toUpperCase();
  if (normalizedRole === CONFIG.ROLES.OWNER || normalizedRole === CONFIG.ROLES.ADMIN) {
    return { addEntry: true, editOwn: true, editAll: true, deleteEntries: true, exportShare: true, viewAlerts: true, manageUsers: true };
  }
  if (normalizedRole === CONFIG.ROLES.SUB_OWNER) {
    return { addEntry: true, editOwn: true, editAll: true, deleteEntries: true, exportShare: true, viewAlerts: true, manageUsers: false };
  }
  return { addEntry: true, editOwn: true, editAll: false, deleteEntries: false, exportShare: true, viewAlerts: true, manageUsers: false };
}

function userPermissionsFromRow_(row, columns, role) {
  const defaults = defaultUserPermissions_(role);
  if (String(role || '').toUpperCase() === CONFIG.ROLES.OWNER) return defaults;
  return CONFIG.USER_PERMISSIONS.reduce((permissions, p) => {
    const index = columns[p.key];
    const stored = index >= 0 ? row[index] : '';
    permissions[p.key] = stored === '' || stored === null || stored === undefined
      ? defaults[p.key]
      : stored === true || String(stored).toLowerCase() === 'true' || stored === 1;
    return permissions;
  }, {});
}

function requirePermission_(pin, permission) {
  const user = authenticate_(pin);
  if (!user.permissions[permission]) throw new Error('Access denied. Required permission: ' + permission + '.');
  return user;
}

function authenticate_(pin) {
  const cleanPin = String(pin == null ? '' : pin).trim();
  if (!cleanPin) throw new Error('PIN is required.');

  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const permissionColumns = ensureUserPermissionColumns_();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const rowPin = String(r[2] == null ? '' : r[2]).replace(/^'/, '').trim();
    const status = String(r[4] || 'Active').trim();
    if (rowPin === cleanPin && status.toLowerCase() === 'active') {
      const role = String(r[3] || 'USER').trim().toUpperCase();
      return {
        rowNum: i + 1,
        userId: String(r[0] || '').trim(),
        name: String(r[1] || '').trim().toUpperCase(),
        role: role,
        status: status,
        permissions: userPermissionsFromRow_(r, permissionColumns, role)
      };
    }
  }
  throw new Error('Invalid or inactive PIN.');
}

function requireAdminOrOwner_(pin) {
  const user = authenticate_(pin);
  if (!user.permissions.manageUsers) {
    throw new Error('Access denied. User management permission required.');
  }
  return user;
}

function requireAdmin_(pin) {
  return requireAdminOrOwner_(pin);
}

function loginWithPin_(pin) {
  const user = authenticate_(pin);
  return {
    ok: true,
    user: {
      userId: user.userId,
      name: user.name,
      role: user.role,
      status: user.status,
      permissions: user.permissions
    }
  };
}

function listUsers_(actorPin) {
  const actor = requireAdminOrOwner_(actorPin);
  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const columns = ensureUserPermissionColumns_();
  const data = sheet.getDataRange().getValues();
  const users = [];

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const role = String(data[i][3] || 'USER').trim().toUpperCase();

    // Hide OWNER completely from everyone except OWNER
    if (role === CONFIG.ROLES.OWNER && actor.role !== CONFIG.ROLES.OWNER) {
      continue;
    }

    users.push({
      userId: String(data[i][0] || '').trim(),
      name: String(data[i][1] || '').trim().toUpperCase(),
      role: role,
      status: String(data[i][4] || 'Active').trim(),
      isProtected: role === CONFIG.ROLES.OWNER,
      permissions: userPermissionsFromRow_(data[i], columns, role)
    });
  }

  return { ok: true, users: users, actorRole: actor.role };
}

function addUser_(actorPin, data) {
  const actor = requireAdminOrOwner_(actorPin);
  const name = cleanText_(data && data.name).toUpperCase();
  const newPin = String((data && data.newPin) || '').trim();
  let role = cleanText_(data && data.role).toUpperCase() || CONFIG.ROLES.USER;

  if (!name) return { ok: false, error: 'Name is required.' };
  if (newPin.length < 4) return { ok: false, error: 'PIN must be at least 4 digits.' };

  if (role === CONFIG.ROLES.OWNER) {
    return { ok: false, error: 'Only one Owner account is allowed.' };
  }
  if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.SUB_OWNER].includes(role) && actor.role !== CONFIG.ROLES.OWNER) {
    return { ok: false, error: 'Only the Owner can create elevated accounts.' };
  }
  if (![CONFIG.ROLES.ADMIN, CONFIG.ROLES.SUB_OWNER, CONFIG.ROLES.USER].includes(role)) {
    role = CONFIG.ROLES.USER;
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][2] || '').replace(/^'/, '').trim() === newPin) {
      return { ok: false, error: 'This PIN is already in use. Choose a different PIN.' };
    }
  }

  // Collision-safe sequential User ID (USR-001, USR-002, ...)
  let maxIdNum = 0;
  for (let i = 1; i < rows.length; i++) {
    const m = String(rows[i][0] || '').match(/USR-(\d+)/i);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxIdNum) maxIdNum = n;
    }
  }
  const userId = 'USR-' + String(maxIdNum + 1).padStart(3, '0');
  const columns = ensureUserPermissionColumns_();
  const permissions = actor.role === CONFIG.ROLES.OWNER
    ? normalizeUserPermissions_(data && data.permissions, role)
    : defaultUserPermissions_(role);
  const row = [userId, name, "'" + newPin, role, 'Active'];
  CONFIG.USER_PERMISSIONS.forEach(p => { row[columns[p.key]] = permissions[p.key]; });
  sheet.appendRow(row);
  sheet.getRange(sheet.getLastRow(), 1, 1, row.length)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'ADD_USER', userId, `${name} (${role})`); } catch (e) {}
  return { ok: true, message: role + ' added: ' + name };
}

function updateUser_(actorPin, data) {
  const actor = requireAdminOrOwner_(actorPin);
  const targetId = cleanText_(data && data.userId).toUpperCase();
  const newStatus = cleanText_(data && data.status);

  if (!targetId) return { ok: false, error: 'User ID is required.' };

  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === targetId) {
      const targetRole = String(rows[i][3] || 'USER').trim().toUpperCase();
      if (targetRole === CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'The Owner account is protected and cannot be disabled or modified.' };
      }
      if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.SUB_OWNER].includes(targetRole) && actor.role !== CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'Only the Owner can modify elevated accounts.' };
      }
      if (data && data.permissions && actor.role !== CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'Only the Owner can change user permissions.' };
      }
      if (newStatus) {
        sheet.getRange(i + 1, 5).setValue(newStatus);
      }
      if (data && data.permissions) {
        const columns = ensureUserPermissionColumns_();
        const permissions = normalizeUserPermissions_(data.permissions, targetRole);
        CONFIG.USER_PERMISSIONS.forEach(p => sheet.getRange(i + 1, columns[p.key] + 1).setValue(permissions[p.key]));
      }
      try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'UPDATE_USER', targetId, 'Status -> ' + newStatus); } catch (e) {}
      return { ok: true, message: newStatus ? 'User status updated to ' + newStatus : 'User permissions updated.' };
    }
  }
  return { ok: false, error: 'User not found.' };
}

function deleteUser_(actorPin, targetUserId) {
  const actor = requireAdminOrOwner_(actorPin);
  const targetId = cleanText_(targetUserId).toUpperCase();
  if (!targetId) return { ok: false, error: 'User ID is required.' };

  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === targetId) {
      const targetRole = String(rows[i][3] || 'USER').trim().toUpperCase();
      if (targetRole === CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'The Owner account can never be deleted.' };
      }
      if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.SUB_OWNER].includes(targetRole) && actor.role !== CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'Only the Owner can delete elevated accounts.' };
      }
      sheet.deleteRow(i + 1);
      try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'DELETE_USER', targetId, cleanText_(rows[i][1])); } catch (e) {}
      return { ok: true, message: 'User deleted successfully.' };
    }
  }
  return { ok: false, error: 'User not found.' };
}

function changePin_(actorPin, targetUserId, newPin) {
  // Everyone (OWNER, ADMIN, USER) can authenticate to change their own PIN
  const actor = authenticate_(actorPin);
  const targetId = cleanText_(targetUserId).toUpperCase();
  const cleanNewPin = String(newPin || '').trim();

  if (!targetId) return { ok: false, error: 'User ID is required.' };
  if (cleanNewPin.length < 4) return { ok: false, error: 'PIN must be at least 4 digits.' };

  const isSelf = actor.userId.toUpperCase() === targetId;

  // USER can ONLY change their own PIN
  if (!actor.permissions.manageUsers && !isSelf) {
    return { ok: false, error: 'You can only change your own PIN.' };
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.USERS);
  const rows = sheet.getDataRange().getValues();

  // Check duplicate PIN
  for (let i = 1; i < rows.length; i++) {
    const existingPin = String(rows[i][2] || '').replace(/^'/, '').trim();
    const rowId = String(rows[i][0] || '').trim().toUpperCase();
    if (existingPin === cleanNewPin && rowId !== targetId) {
      return { ok: false, error: 'This PIN is already used by another account.' };
    }
  }

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === targetId) {
      const targetRole = String(rows[i][3] || 'USER').trim().toUpperCase();

      if (targetRole === CONFIG.ROLES.OWNER && actor.role !== CONFIG.ROLES.OWNER) {
        return { ok: false, error: 'Only the Owner can change the Owner PIN.' };
      }
      if (targetRole === CONFIG.ROLES.ADMIN && actor.role !== CONFIG.ROLES.OWNER && !isSelf) {
        return { ok: false, error: 'Admins cannot change another Admin\'s PIN.' };
      }

      sheet.getRange(i + 1, 3).setValue("'" + cleanNewPin);
      try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'CHANGE_PIN', targetId, isSelf ? 'Self PIN change' : 'Admin/Owner PIN reset'); } catch (e) {}
      return { ok: true, message: isSelf ? 'Your PIN has been updated.' : 'PIN updated successfully.' };
    }
  }
  return { ok: false, error: 'User not found.' };
}


/* =========================================================================
 * SECTION: 05_Orders.gs
 * ========================================================================= */
/**
 * 05_Orders.gs (formatLinePad_ provided once in 08_Utils section below)
 * অর্ডার লিস্ট, স্মার্ট সার্চ (Buyer / Ref / Style / Color), নতুন অর্ডার ও স্ট্যাটাস ম্যানেজমেন্ট
 */
function getOrdersMeta_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CONFIG.CACHE.META_KEY);
  if (cached) {
    return JSON.parse(cached);
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  const orders = [];
  const buyerSet = new Set();

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const buyer = cleanText_(r[0]).toUpperCase();
    const ref = cleanText_(r[1]).toUpperCase();
    const style = cleanText_(r[2]).toUpperCase();
    const color = cleanText_(r[3]).toUpperCase();
    if (!buyer && !ref && !style) continue;

    if (buyer) buyerSet.add(buyer);
    orders.push({
      buyer: buyer,
      internalRef: ref,
      style: style,
      color: color,
      orderQty: toNumber_(r[4]),
      washLocation: cleanText_(r[5]).toUpperCase(),
      line: formatLinePad_(cleanText_(r[6])),
      status: cleanText_(r[7]) || 'Running'
    });
  }

  const result = {
    ok: true,
    buyers: Array.from(buyerSet).sort(),
    orders: orders,
    processes: CONFIG.PROCESSES || [],
    types: CONFIG.TYPES || [],
    processTypes: CONFIG.PROCESS_TYPES || {},
    validation: CONFIG.VALIDATION || {}
  };

  try {
    const json = JSON.stringify(result);
    if (json.length < 95000) {
      cache.put(CONFIG.CACHE.META_KEY, json, CONFIG.CACHE.TTL_SECONDS);
    }
  } catch (e) {}

  return result;
}

/**
 * ট্রানজ্যাকশন এন্ট্রির সময় নতুন কম্বিনেশন বা Order Qty ফাঁকা থাকলে Orders শিটে অটোমেটিক নতুন রো যোগ করবে অথবা ফাঁকা Order Qty পূরণ করবে।
 */
function ensureOrderWithQty_(buyer, internalRef, style, color, orderQty, washLocation, line) {
  const b = cleanText_(buyer).toUpperCase();
  const r = cleanText_(internalRef).toUpperCase();
  const s = cleanText_(style).toUpperCase();
  const c = cleanText_(color).toUpperCase();
  const qty = toNumber_(orderQty);
  const loc = cleanText_(washLocation).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC;
  const ln = formatLinePad_(cleanText_(line));

  if (!b || !r || !s || !c) {
    return { updated: false, added: false };
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  const targetKey = buildOrderKey_(b, r, s, c);

  for (let i = 1; i < values.length; i++) {
    const rowKey = buildOrderKey_(values[i][0], values[i][1], values[i][2], values[i][3]);
    if (rowKey === targetKey) {
      const existingQty = toNumber_(values[i][4]);
      let updated = false;

      if (qty > 0 && existingQty <= 0) {
        sheet.getRange(i + 1, 5).setValue(qty); // E কলাম: Order Qty
        updated = true;
      }
      if (ln) {
        const existingLine = formatLinePad_(cleanText_(values[i][6]));
        const mergedLine = formatLinePad_(existingLine ? existingLine + ',' + ln : ln);
        if (mergedLine && mergedLine !== existingLine) {
          sheet.getRange(i + 1, 7).setValue("'" + mergedLine);
          updated = true;
        }
      }
      return { updated: updated, added: false };
    }
  }

  // Orders শিটে আগে থেকে না থাকলে নতুন রো হিসেবে যুক্ত হবে
  sheet.appendRow([
    b,
    r,
    s,
    c,
    qty > 0 ? qty : 0,
    loc,
    "'" + ln,
    'Running'
  ]);

  return { updated: false, added: true };
}

function addOrder_(pin, data) {
  authenticate_(pin);

  const buyer = cleanText_(data && data.buyer).toUpperCase();
  const internalRef = cleanText_(data && data.internalRef).toUpperCase();
  const style = cleanText_(data && data.style).toUpperCase();
  const color = cleanText_(data && data.color).toUpperCase();
  const orderQty = toNumber_(data && data.orderQty);
  const washLocation = cleanText_(data && data.washLocation).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC;
  const line = formatLinePad_(cleanText_(data && data.line));
  const status = cleanText_(data && data.status) || 'Running';

  if (!buyer || !internalRef || !style || !color) {
    throw new Error('Buyer, Internal Ref, Style, and Color are required.');
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  const key = buildOrderKey_(buyer, internalRef, style, color);

  for (let i = 1; i < values.length; i++) {
    const rowKey = buildOrderKey_(values[i][0], values[i][1], values[i][2], values[i][3]);
    if (rowKey === key) {
      throw new Error('This Buyer + Ref + Style + Color already exists in Orders.');
    }
  }

  sheet.appendRow([
    buyer,
    internalRef,
    style,
    color,
    orderQty,
    washLocation,
    "'" + line,
    status
  ]);

  clearAllCaches_();
  if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
  rebuildSummarySheet_();

  return {
    ok: true,
    message: 'New order added successfully.',
    order: { buyer, internalRef, style, color, orderQty, washLocation, line, status }
  };
}

function updateOrder_(pin, data) {
  authenticate_(pin);

  const buyer = cleanText_(data && data.buyer).toUpperCase();
  const internalRef = cleanText_(data && data.internalRef).toUpperCase();
  const style = cleanText_(data && data.style).toUpperCase();
  const color = cleanText_(data && data.color).toUpperCase();

  if (!buyer || !internalRef || !style || !color) {
    throw new Error('Buyer, Internal Ref, Style, and Color are required to update.');
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  const targetKey = buildOrderKey_(buyer, internalRef, style, color);

  for (let i = 1; i < values.length; i++) {
    const rowKey = buildOrderKey_(values[i][0], values[i][1], values[i][2], values[i][3]);
    if (rowKey === targetKey) {
      const rowNum = i + 1;
      if (data.orderQty !== undefined) sheet.getRange(rowNum, 5).setValue(toNumber_(data.orderQty));
      if (data.washLocation !== undefined) sheet.getRange(rowNum, 6).setValue(cleanText_(data.washLocation).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC);
      if (data.line !== undefined) sheet.getRange(rowNum, 7).setValue("'" + formatLinePad_(cleanText_(data.line)));
      if (data.status !== undefined) sheet.getRange(rowNum, 8).setValue(cleanText_(data.status));

      clearAllCaches_();
      if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
      rebuildSummarySheet_();
      return { ok: true, message: 'Order updated successfully.' };
    }
  }

  throw new Error('Order not found.');
}

/**
 * Updates style Status (Running / Pending / Closed).
 */
function updateOrderStatus_(pin, data) {
  if (data === undefined && pin && typeof pin === 'object') {
    data = pin;
  } else {
    authenticate_(pin);
  }

  const buyer = cleanText_(data && data.buyer).toUpperCase();
  const internalRef = cleanText_(data && data.internalRef).toUpperCase();
  const style = cleanText_(data && data.style).toUpperCase();
  const color = cleanText_(data && data.color).toUpperCase();
  const status = cleanText_(data && data.status) || 'Running';

  if (!buyer || !internalRef || !style || !color) {
    throw new Error('Buyer, Internal Ref, Style, and Color are required to update status.');
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  const targetKey = buildOrderKey_(buyer, internalRef, style, color);

  for (let i = 1; i < values.length; i++) {
    const rowKey = buildOrderKey_(values[i][0], values[i][1], values[i][2], values[i][3]);
    if (rowKey === targetKey) {
      sheet.getRange(i + 1, 8).setValue(status);
      clearAllCaches_();
      if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
      rebuildSummarySheet_();
      return { ok: true, message: 'Style status updated to ' + status };
    }
  }

  const orderQty = toNumber_(data && data.orderQty);
  const washLocation = cleanText_(data && data.washLocation).toUpperCase() || 'LKL';
  const line = formatLinePad_(cleanText_(data && data.line));

  sheet.appendRow([
    buyer,
    internalRef,
    style,
    color,
    orderQty,
    washLocation,
    "'" + line,
    status
  ]);

  clearAllCaches_();
  if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
  rebuildSummarySheet_();
  return { ok: true, message: 'Order created and status set to ' + status };
}

/**
 * একবার Run করে Orders শিটের G কলামের ডুপ্লিকেট লাইন (যেমন 95,95,95 -> 95) পরিষ্কার করুন
 */
function cleanOrdersDuplicateLines() {
  const sheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const values = sheet.getDataRange().getValues();
  let fixedCount = 0;

  for (let i = 1; i < values.length; i++) {
    const raw = cleanText_(values[i][6]);
    if (!raw) continue;
    const cleaned = formatLinePad_(raw);
    if (raw !== cleaned) {
      sheet.getRange(i + 1, 7).setValue("'" + cleaned);
      fixedCount++;
    }
  }

  clearAllCaches_();
  rebuildSummarySheet_();
  Logger.log('Cleaned duplicate line rows: ' + fixedCount);
}


/* =========================================================================
 * SECTION: 06_Transactions.gs
 * ========================================================================= */
/**
 * 06_Transactions.gs
 * 32-Column Single-Row Transactions:
 * - Conditional Challan Validation (Wash / Print / Finishing; Heat Seal exempt)
 * - Direct Finishing sync from Print Send (no separate challan required)
 * - Auto-sync new / blank Order Qty via ensureOrderWithQty_()
 * - Default Wash Location: LKL; Print Location: IN-HOUSE (only when section is active)
 * - Duplicate Warning ONLY when Color + Challan No + Qty match in the same section
 * - USER can add & edit ONLY their own entries; OWNER/ADMIN can edit & delete any entry
 * - Middle + Center alignment in Google Sheet
 */
function validateTxChallans_(p) {
  const rules = (typeof CONFIG !== 'undefined' && CONFIG.VALIDATION) ? CONFIG.VALIDATION : {};

  if (rules.REQUIRE_WASH_SEND_CHALLAN !== false && p.washSend > 0 && !p.washSendChallan) {
    throw new Error('Wash Send Challan No is required when Wash Send Qty > 0.');
  }
  if (rules.REQUIRE_WASH_RECEIVE_CHALLAN !== false && p.washReceive > 0 && !p.washReceiveChallan) {
    throw new Error('Wash Receive Challan No is required when Wash Receive Qty > 0.');
  }
  if (rules.REQUIRE_PRINT_SEND_CHALLAN !== false && p.printSend > 0 && !p.printSendChallan) {
    throw new Error('Print Send Challan No is required when Print Send Qty > 0.');
  }
  if (rules.REQUIRE_PRINT_RECEIVE_CHALLAN !== false && p.printReceive > 0 && !p.printReceiveChallan) {
    throw new Error('Print Receive Challan No is required when Print Receive Qty > 0.');
  }
  if (
    rules.REQUIRE_FINISHING_SEND_CHALLAN !== false &&
    p.finishingSend > 0 &&
    !(p.isDirectFinishing && rules.ALLOW_DIRECT_FINISH_NO_CHALLAN !== false) &&
    !p.finishingSendChallan
  ) {
    throw new Error('Finishing Send Challan No is required for regular Finishing Send entries.');
  }
}

function addTransaction_(pin, data) {
  const actor = requirePermission_(pin, 'addEntry');

  const date = normalizeDate_(data && data.date) || todayDate_();
  const buyer = cleanText_(data && data.buyer).toUpperCase();
  const internalRef = cleanText_(data && data.internalRef).toUpperCase();
  const style = cleanText_(data && data.style).toUpperCase();
  const color = cleanText_(data && data.color).toUpperCase();
  const lineNo = formatLinePad_(cleanText_(data && data.lineNo));
  const orderQty = toNumber_(data && data.orderQty);

  if (!buyer || !internalRef || !style || !color) {
    throw new Error('Buyer, Internal Ref, Style, and Color are required.');
  }

  const sewingInput = toNumber_(data && data.sewingInput);
  const sewingOutput = toNumber_(data && data.sewingOutput);
  const sewingReject = toNumber_(data && data.sewingReject);

  const washSend = toNumber_(data && data.washSend);
  const washSendChallan = cleanText_(data && data.washSendChallan).toUpperCase();
  const washReceive = toNumber_(data && data.washReceive);
  const washReceiveChallan = cleanText_(data && data.washReceiveChallan).toUpperCase();
  const washPractical = toNumber_(data && data.washPractical);
  const washShort = (washReceive > 0 && washPractical > 0)
    ? (washPractical - washReceive)
    : toNumber_(data && data.washShort);
  const hasWash = !!(washSend || washReceive || washPractical || washSendChallan || washReceiveChallan);
  const washLocation = hasWash
    ? (cleanText_(data && data.washLocation).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC)
    : '';

  const printSend = toNumber_(data && data.printSend);
  const printSendChallan = cleanText_(data && data.printSendChallan).toUpperCase();
  const printReceive = toNumber_(data && data.printReceive);
  const printReceiveChallan = cleanText_(data && data.printReceiveChallan).toUpperCase();
  const printPractical = toNumber_(data && data.printPractical);
  const printShort = (printReceive > 0 && printPractical > 0)
    ? (printPractical - printReceive)
    : toNumber_(data && data.printShort);
  const hasPrint = !!(printSend || printReceive || printPractical || printSendChallan || printReceiveChallan);
  const printLocation = hasPrint
    ? (cleanText_(data && data.printLocation).toUpperCase() || CONFIG.DEFAULTS.PRINT_LOC)
    : '';

  const heatSealSend = toNumber_(data && data.heatSealSend);
  const heatSealReceive = toNumber_(data && data.heatSealReceive);

  const isDirectFinishing = !!(data && (data.printDirect || data.directFinishing));
  let finishingSend = toNumber_(data && data.finishingSend);
  if (isDirectFinishing && printSend > 0 && finishingSend <= 0) {
    finishingSend = printSend;
  }
  const finishingSendChallan = isDirectFinishing
    ? ''
    : cleanText_(data && data.finishingSendChallan).toUpperCase();

  validateTxChallans_({
    washSend, washSendChallan, washReceive, washReceiveChallan,
    printSend, printSendChallan, printReceive, printReceiveChallan,
    finishingSend, finishingSendChallan, isDirectFinishing
  });

  let remarks = cleanText_(data && data.remarks).toUpperCase();
  const directTag = CONFIG.TAGS.DIRECT_FINISH;
  if (isDirectFinishing && (printSend > 0 || finishingSend > 0) && !remarks.includes(directTag)) {
    remarks = remarks ? (directTag + ' ' + remarks) : directTag;
  }

  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    // Duplicate Check: Same Color + Same Challan No + Same Qty
    if (!(data && data.allowDuplicate)) {
      const dupMsg = checkDuplicateTransaction_(sheet, {
        color,
        washSend, washSendChallan,
        washReceive, washReceiveChallan,
        printSend, printSendChallan,
        printReceive, printReceiveChallan,
        finishingSend, finishingSendChallan
      });
      if (dupMsg) {
        return { ok: false, duplicateWarning: true, error: dupMsg };
      }
    }

    // Orders শিটে নতুন কম্বিনেশন বা ফাঁকা Order Qty আপডেট/সংরক্ষণ
    if (typeof ensureOrderWithQty_ === 'function') {
      ensureOrderWithQty_(
        buyer, internalRef, style, color,
        orderQty, washLocation || CONFIG.DEFAULTS.WASH_LOC, lineNo
      );
    }

    const txId = generateTxId_(sheet);
    const ts = nowTimestamp_();

    const rowValues = [
      txId, date, buyer, internalRef, style, color, "'" + lineNo,
      sewingInput, sewingOutput, sewingReject,
      washLocation, washSend, "'" + washSendChallan, washReceive, "'" + washReceiveChallan,
      washPractical, washShort,
      printLocation, printSend, "'" + printSendChallan, printReceive, "'" + printReceiveChallan,
      printPractical, printShort,
      heatSealSend, heatSealReceive,
      finishingSend, "'" + finishingSendChallan,
      remarks, actor.name, '', ts
    ];

    sheet.appendRow(rowValues);
    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, rowValues.length)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'ADD_TX', txId, `${buyer} | ${internalRef} | ${style} | Line ${lineNo}`); } catch (e) {}

    clearAllCaches_();
    if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
    rebuildSummarySheet_();

    return { ok: true, message: 'Entry saved successfully.', txId: txId };
  } finally {
    lock.releaseLock();
  }
}

function checkDuplicateTransaction_(sheet, entry) {
  const entryColor = cleanText_(entry.color).toUpperCase();

  const checks = [
    { label: 'Wash Send',      qty: toNumber_(entry.washSend),      challan: cleanText_(entry.washSendChallan).toUpperCase(),      qtyCol: 11, chCol: 12 },
    { label: 'Wash Receive',   qty: toNumber_(entry.washReceive),   challan: cleanText_(entry.washReceiveChallan).toUpperCase(),   qtyCol: 13, chCol: 14 },
    { label: 'Print Send',     qty: toNumber_(entry.printSend),     challan: cleanText_(entry.printSendChallan).toUpperCase(),     qtyCol: 18, chCol: 19 },
    { label: 'Print Receive',  qty: toNumber_(entry.printReceive),  challan: cleanText_(entry.printReceiveChallan).toUpperCase(),  qtyCol: 20, chCol: 21 },
    { label: 'Finishing Send', qty: toNumber_(entry.finishingSend), challan: cleanText_(entry.finishingSendChallan).toUpperCase(), qtyCol: 26, chCol: 27 }
  ].filter(c => c.challan && c.qty > 0);

  if (!checks.length) return '';

  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const rowDate = normalizeDate_(r[1]);
    const rowColor = cleanText_(r[5]).toUpperCase();

    if (rowColor !== entryColor) continue;

    for (let j = 0; j < checks.length; j++) {
      const c = checks[j];
      const existingCh = cleanText_(r[c.chCol]).toUpperCase();
      const existingQty = toNumber_(r[c.qtyCol]);

      if (existingCh === c.challan && existingQty === c.qty) {
        return `Duplicate entry found! (${c.label}) Color: "${entryColor}", Challan: "${c.challan}", Qty: ${c.qty} — already recorded in ${r[0]} (${rowDate}).`;
      }
    }
  }
  return '';
}

function updateTransaction_(pin, data) {
  const actor = authenticate_(pin);
  const txId = cleanText_(data && data.txId);
  if (!txId) throw new Error('TxID is required for update.');

  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (cleanText_(values[i][0]) === txId) {
      const enteredBy = cleanText_(values[i][29]);
      const isPrivileged = actor.permissions.editAll;

      // USER শুধু নিজের করা এন্ট্রি এডিট করতে পারবে; OWNER/ADMIN সবার এন্ট্রি এডিট করতে পারবে
      if (isPrivileged) {
        // The permission is checked per operation, independent of the legacy role.
      } else if (!actor.permissions.editOwn || enteredBy.toUpperCase() !== actor.name.toUpperCase()) {
        throw new Error('You can only edit your own entries.');
      }

      const rowNum = i + 1;
      const date = normalizeDate_(data.date) || normalizeDate_(values[i][1]);
      const buyer = cleanText_(data.buyer || values[i][2]).toUpperCase();
      const internalRef = cleanText_(data.internalRef || values[i][3]).toUpperCase();
      const style = cleanText_(data.style || values[i][4]).toUpperCase();
      const color = cleanText_(data.color || values[i][5]).toUpperCase();
      const lineNo = formatLinePad_(cleanText_(data.lineNo !== undefined ? data.lineNo : values[i][6]));
      const orderQty = toNumber_(data && data.orderQty);

      const sewingInput = toNumber_(data.sewingInput);
      const sewingOutput = toNumber_(data.sewingOutput);
      const sewingReject = toNumber_(data.sewingReject);

      const washSend = toNumber_(data.washSend);
      const washSendChallan = cleanText_(data.washSendChallan).toUpperCase();
      const washReceive = toNumber_(data.washReceive);
      const washReceiveChallan = cleanText_(data.washReceiveChallan).toUpperCase();
      const washPractical = toNumber_(data.washPractical);
      const washShort = (washReceive > 0 && washPractical > 0)
        ? (washPractical - washReceive)
        : toNumber_(data.washShort);
      const hasWash = !!(washSend || washReceive || washPractical || washSendChallan || washReceiveChallan);
      const washLocation = hasWash
        ? (cleanText_(data.washLocation).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC)
        : '';

      const printSend = toNumber_(data.printSend);
      const printSendChallan = cleanText_(data.printSendChallan).toUpperCase();
      const printReceive = toNumber_(data.printReceive);
      const printReceiveChallan = cleanText_(data.printReceiveChallan).toUpperCase();
      const printPractical = toNumber_(data.printPractical);
      const printShort = (printReceive > 0 && printPractical > 0)
        ? (printPractical - printReceive)
        : toNumber_(data.printShort);
      const hasPrint = !!(printSend || printReceive || printPractical || printSendChallan || printReceiveChallan);
      const printLocation = hasPrint
        ? (cleanText_(data.printLocation).toUpperCase() || CONFIG.DEFAULTS.PRINT_LOC)
        : '';

      const heatSealSend = toNumber_(data.heatSealSend);
      const heatSealReceive = toNumber_(data.heatSealReceive);

      const isDirectFinishing = !!(data && (data.printDirect || data.directFinishing));
      let finishingSend = toNumber_(data.finishingSend);
      if (isDirectFinishing && printSend > 0 && finishingSend <= 0) {
        finishingSend = printSend;
      }
      const finishingSendChallan = isDirectFinishing
        ? ''
        : cleanText_(data.finishingSendChallan).toUpperCase();

      validateTxChallans_({
        washSend, washSendChallan, washReceive, washReceiveChallan,
        printSend, printSendChallan, printReceive, printReceiveChallan,
        finishingSend, finishingSendChallan, isDirectFinishing
      });

      let remarks = cleanText_(data.remarks).toUpperCase().replace(CONFIG.TAGS.DIRECT_FINISH, '').trim();
      if (isDirectFinishing && (printSend > 0 || finishingSend > 0)) {
        remarks = remarks ? (CONFIG.TAGS.DIRECT_FINISH + ' ' + remarks) : CONFIG.TAGS.DIRECT_FINISH;
      }

      if (orderQty > 0 && typeof ensureOrderWithQty_ === 'function') {
        ensureOrderWithQty_(
          buyer, internalRef, style, color,
          orderQty, washLocation || CONFIG.DEFAULTS.WASH_LOC, lineNo
        );
      }

      const ts = nowTimestamp_();

      const updatedRow = [
        txId, date, buyer, internalRef, style, color, "'" + lineNo,
        sewingInput, sewingOutput, sewingReject,
        washLocation, washSend, "'" + washSendChallan, washReceive, "'" + washReceiveChallan,
        washPractical, washShort,
        printLocation, printSend, "'" + printSendChallan, printReceive, "'" + printReceiveChallan,
        printPractical, printShort,
        heatSealSend, heatSealReceive,
        finishingSend, "'" + finishingSendChallan,
        remarks, enteredBy, actor.name, ts
      ];

      sheet.getRange(rowNum, 1, 1, updatedRow.length)
        .setValues([updatedRow])
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');

      try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'UPDATE_TX', txId, `${buyer} | ${style} | Line ${lineNo}`); } catch (e) {}

      clearAllCaches_();
      if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
      rebuildSummarySheet_();
      return { ok: true, message: 'Entry updated successfully.' };
    }
  }

  throw new Error('Entry not found: ' + txId);
  } finally {
    lock.releaseLock();
  }
}

function deleteTransaction_(pin, txId) {
  const actor = requirePermission_(pin, 'deleteEntries');
  const cleanId = cleanText_(txId);
  if (!cleanId) throw new Error('TxID is required for deletion.');

  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
      if (cleanText_(values[i][0]) === cleanId) {
        sheet.deleteRow(i + 1);
        try { if (typeof logAudit_ === 'function') logAudit_(actor.name, 'DELETE_TX', cleanId, 'Deleted via web panel'); } catch (e) {}
        clearAllCaches_();
        if (typeof bumpDataVersion_ === 'function') bumpDataVersion_();
        rebuildSummarySheet_();
        return { ok: true, message: 'Deleted: ' + cleanId };
      }
    }

    throw new Error('Entry not found: ' + cleanId);
  } finally {
    lock.releaseLock();
  }
}

function getStyleTransactions_(params) {
  const buyer = cleanText_(params && params.buyer);
  const ref = cleanText_(params && params.internalRef);
  const style = cleanText_(params && params.style);
  const color = cleanText_(params && params.color);
  const targetKey = buildOrderKey_(buyer, ref, style, color);

  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const values = sheet.getDataRange().getValues();
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    if (buildOrderKey_(r[2], r[3], r[4], r[5]) === targetKey) {
      rows.push(mapTxRow_(r));
    }
  }

  rows.sort((a, b) => (a.date + a.txId).localeCompare(b.date + b.txId));
  return { ok: true, transactions: rows };
}

function getRecentTransactions_(params) {
  const limit = Math.min(toNumber_(params && params.limit) || 5000, 10000);
  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: true, transactions: [] };

  const startRow = Math.max(2, lastRow - limit + 1);
  const numRows = lastRow - startRow + 1;
  const values = sheet.getRange(startRow, 1, numRows, CONFIG.HEADERS.TRANSACTIONS.length).getValues();
  return { ok: true, transactions: values.filter(r => r[0]).map(mapTxRow_).reverse() };
}

function mapTxRow_(r) {
  const remarks = cleanText_(r[28]).toUpperCase();
  return {
    txId: cleanText_(r[0]),
    date: normalizeDate_(r[1]),
    buyer: cleanText_(r[2]).toUpperCase(),
    internalRef: cleanText_(r[3]).toUpperCase(),
    style: cleanText_(r[4]).toUpperCase(),
    color: cleanText_(r[5]).toUpperCase(),
    lineNo: formatLinePad_(cleanText_(r[6])),
    sewingInput: toNumber_(r[7]),
    sewingOutput: toNumber_(r[8]),
    sewingReject: toNumber_(r[9]),
    washLocation: cleanText_(r[10]).toUpperCase(),
    washSend: toNumber_(r[11]),
    washSendChallan: cleanText_(r[12]).toUpperCase(),
    washReceive: toNumber_(r[13]),
    washReceiveChallan: cleanText_(r[14]).toUpperCase(),
    washPractical: toNumber_(r[15]),
    washShort: toNumber_(r[16]),
    printLocation: cleanText_(r[17]).toUpperCase(),
    printSend: toNumber_(r[18]),
    printSendChallan: cleanText_(r[19]).toUpperCase(),
    printReceive: toNumber_(r[20]),
    printReceiveChallan: cleanText_(r[21]).toUpperCase(),
    printPractical: toNumber_(r[22]),
    printShort: toNumber_(r[23]),
    heatSealSend: toNumber_(r[24]),
    heatSealReceive: toNumber_(r[25]),
    finishingSend: toNumber_(r[26]),
    finishingSendChallan: cleanText_(r[27]).toUpperCase(),
    remarks: remarks,
    printDirect: remarks.includes(CONFIG.TAGS.DIRECT_FINISH),
    enteredBy: cleanText_(r[29]),
    updatedBy: cleanText_(r[30]),
    timestamp: String(r[31] || '')
  };
}


/* =========================================================================
 * SECTION: 07_Summary.gs
 * ========================================================================= */
/**
 * 07_Summary.gs
 * Per-style summary (22 cols), Line-wise daily totals & lastModified metadata
 */
function getSummaryData_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  const cacheKey = CONFIG.CACHE.SUMMARY_KEY;

  if (!forceRefresh) {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  }

  const ordersSheet = getSheetByName_(CONFIG.SHEETS.ORDERS);
  const txSheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);

  const orders = ordersSheet.getDataRange().getValues();
  const txs = txSheet.getDataRange().getValues();
  const directTag = CONFIG.TAGS.DIRECT_FINISH;
  const today = todayDate_();

  const map = {};
  const lineMap = {};
  const lineDetailMap = {};

  for (let i = 1; i < orders.length; i++) {
    const o = orders[i];
    if (!o[0] && !o[1] && !o[2]) continue;

    const buyer = cleanText_(o[0]).toUpperCase();
    const ref = cleanText_(o[1]).toUpperCase();
    const style = cleanText_(o[2]).toUpperCase();
    const color = cleanText_(o[3]).toUpperCase();
    const key = buildOrderKey_(buyer, ref, style, color);

    map[key] = {
      buyer, internalRef: ref, style, color,
      orderQty: toNumber_(o[4]),
      washLocation: cleanText_(o[5]).toUpperCase() || CONFIG.DEFAULTS.WASH_LOC,
      line: formatLinePad_(cleanText_(o[6])),
      status: cleanText_(o[7]) || 'Running',
      sewingInput: 0, sewingOutput: 0, sewingReject: 0, lineBalance: 0,
      washSend: 0, washReceive: 0, washBalance: 0, washShort: 0,
      printSend: 0, printReceive: 0, printDirect: 0, printBalance: 0, printShort: 0,
      heatSealSend: 0, heatSealReceive: 0,
      finishingRegular: 0, finishingDirect: 0, finishingSend: 0,
      floorBalance: 0,
      shortTotal: 0,
      updatedToday: false,
      lastDate: '',
      lastModifiedBy: '',
      lastModifiedAt: ''
    };
  }

  for (let j = 1; j < txs.length; j++) {
    const r = txs[j];
    if (!r[0] && !r[2]) continue;

    const t = mapTxRow_(r);
    const key = buildOrderKey_(t.buyer, t.internalRef, t.style, t.color);

    if (!map[key]) {
      map[key] = {
        buyer: t.buyer, internalRef: t.internalRef, style: t.style, color: t.color,
        orderQty: 0, washLocation: t.washLocation || CONFIG.DEFAULTS.WASH_LOC,
        line: t.lineNo, status: 'Running',
        sewingInput: 0, sewingOutput: 0, sewingReject: 0, lineBalance: 0,
        washSend: 0, washReceive: 0, washBalance: 0, washShort: 0,
        printSend: 0, printReceive: 0, printDirect: 0, printBalance: 0, printShort: 0,
        heatSealSend: 0, heatSealReceive: 0,
        finishingRegular: 0, finishingDirect: 0, finishingSend: 0,
        floorBalance: 0,
        shortTotal: 0,
        updatedToday: false,
        lastDate: '',
        lastModifiedBy: '',
        lastModifiedAt: ''
      };
    }

    // Separate Direct-from-Print Finishing vs Regular Finishing (no double counting)
    const isDir = !!(t.printDirect || (t.remarks && t.remarks.includes(directTag)));
    const txPrintDirect = (isDir && t.printSend > 0) ? t.printSend : 0;
    const txFinDirect = isDir ? (t.printSend > 0 ? t.printSend : t.finishingSend) : 0;
    const txFinRegular = isDir ? Math.max(0, t.finishingSend - txFinDirect) : t.finishingSend;
    const txFinTotal = txFinRegular + txFinDirect;

    const item = map[key];
    item.sewingInput += t.sewingInput;
    item.sewingOutput += t.sewingOutput;
    item.sewingReject += t.sewingReject;

    item.washSend += t.washSend;
    item.washReceive += t.washReceive;
    item.washShort += t.washShort;

    item.printSend += t.printSend;
    item.printReceive += t.printReceive;
    item.printShort += t.printShort;
    item.printDirect += txPrintDirect;

    item.heatSealSend += t.heatSealSend;
    item.heatSealReceive += t.heatSealReceive;
    item.finishingRegular += txFinRegular;
    item.finishingDirect += txFinDirect;
    item.finishingSend += txFinTotal;
    if (t.date === today) item.updatedToday = true;

    if (!item.lastModifiedAt || String(t.timestamp || '') >= String(item.lastModifiedAt)) {
      item.lastModifiedBy = t.updatedBy || t.enteredBy || item.lastModifiedBy;
      item.lastModifiedAt = t.timestamp || item.lastModifiedAt;
    }
    if (!item.lastDate || t.date > item.lastDate) item.lastDate = t.date;

    // Aggregate for Line Status tab (rolled-up per line — preserved for compatibility)
    const lKey = t.lineNo || 'NO LINE';
    if (!lineMap[lKey]) {
      lineMap[lKey] = {
        lineNo: lKey, entries: 0,
        sewingInput: 0, sewingOutput: 0, sewingReject: 0, lineBalance: 0,
        washSend: 0, washReceive: 0, washBalance: 0, washShort: 0,
        printSend: 0, printReceive: 0, printDirect: 0, printBalance: 0, printShort: 0,
        finishingRegular: 0, finishingDirect: 0, finishingSend: 0,
        floorBalance: 0, shortTotal: 0, lastDate: ''
      };
    }
    const lm = lineMap[lKey];
    lm.entries += 1;
    lm.sewingInput += t.sewingInput;
    lm.sewingOutput += t.sewingOutput;
    lm.sewingReject += t.sewingReject;
    lm.washSend += t.washSend;
    lm.washReceive += t.washReceive;
    lm.washShort += t.washShort;
    lm.printSend += t.printSend;
    lm.printReceive += t.printReceive;
    lm.printDirect += txPrintDirect;
    lm.printShort += t.printShort;
    lm.finishingRegular += txFinRegular;
    lm.finishingDirect += txFinDirect;
    lm.finishingSend += txFinTotal;
    if (t.date > lm.lastDate) lm.lastDate = t.date;

    // Aggregate detailed rows per Line + Buyer + Internal Ref + Style + Color
    const ldKey = lKey + '||' + key;
    if (!lineDetailMap[ldKey]) {
      lineDetailMap[ldKey] = {
        lineNo: lKey,
        buyer: item.buyer,
        internalRef: item.internalRef,
        style: item.style,
        color: item.color,
        orderQty: item.orderQty,
        washLocation: item.washLocation,
        status: item.status,
        entries: 0,
        sewingInput: 0, sewingOutput: 0, sewingReject: 0, lineBalance: 0,
        washSend: 0, washReceive: 0, washBalance: 0, washShort: 0,
        printSend: 0, printReceive: 0, printDirect: 0, printBalance: 0, printShort: 0,
        heatSealSend: 0, heatSealReceive: 0,
        finishingRegular: 0, finishingDirect: 0, finishingSend: 0,
        floorBalance: 0, shortTotal: 0, lastDate: ''
      };
    }
    const ld = lineDetailMap[ldKey];
    ld.orderQty = item.orderQty;
    ld.status = item.status;
    ld.entries += 1;
    ld.sewingInput += t.sewingInput;
    ld.sewingOutput += t.sewingOutput;
    ld.sewingReject += t.sewingReject;
    ld.washSend += t.washSend;
    ld.washReceive += t.washReceive;
    ld.washShort += t.washShort;
    ld.printSend += t.printSend;
    ld.printReceive += t.printReceive;
    ld.printDirect += txPrintDirect;
    ld.printShort += t.printShort;
    ld.heatSealSend += t.heatSealSend;
    ld.heatSealReceive += t.heatSealReceive;
    ld.finishingRegular += txFinRegular;
    ld.finishingDirect += txFinDirect;
    ld.finishingSend += txFinTotal;
    if (t.date > ld.lastDate) ld.lastDate = t.date;
  }

  const finalizeRow_ = (r) => {
    r.lineBalance = r.sewingInput - (r.sewingOutput + r.sewingReject);
    r.washBalance = r.washSend - r.washReceive;
    r.printBalance = r.printSend - (r.printReceive + r.printDirect);
    r.finishingSend = r.finishingRegular + r.finishingDirect;
    r.floorBalance = r.washReceive - (r.printSend + r.finishingRegular);
    r.shortTotal = r.washShort + r.printShort;
    return r;
  };

  const rows = Object.keys(map).map(k => finalizeRow_(map[k]));

  rows.sort((a, b) => (a.buyer + a.internalRef + a.style + a.color).localeCompare(b.buyer + b.internalRef + b.style + b.color));

  const lines = Object.keys(lineMap)
    .map(k => finalizeRow_(lineMap[k]))
    .sort((a, b) => a.lineNo.localeCompare(b.lineNo, undefined, { numeric: true }));

  const lineDetails = Object.keys(lineDetailMap)
    .map(k => finalizeRow_(lineDetailMap[k]))
    .sort((a, b) => {
      const lc = a.lineNo.localeCompare(b.lineNo, undefined, { numeric: true });
      if (lc !== 0) return lc;
      return (a.buyer + '|' + a.internalRef + '|' + a.style + '|' + a.color)
        .localeCompare(b.buyer + '|' + b.internalRef + '|' + b.style + '|' + b.color);
    });

  const updatedAt = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM yyyy hh:mm a') + ' BST';
  const dataVersion = (typeof getDataVersion_ === 'function') ? getDataVersion_().version : '0';
  const payload = { ok: true, rows: rows, lines: lines, lineDetails: lineDetails, updatedAt: updatedAt, dataVersion: dataVersion };

  try {
    const str = JSON.stringify(payload);
    if (str.length < 95000) cache.put(cacheKey, str, CONFIG.CACHE.TTL_SECONDS);
  } catch (e) {}

  return payload;
}

function getDailySummary_(dateStr) {
  const dt = normalizeDate_(dateStr) || todayDate_();
  const sheet = getSheetByName_(CONFIG.SHEETS.TRANSACTIONS);
  const values = sheet.getDataRange().getValues();
  const directTag = CONFIG.TAGS.DIRECT_FINISH;
  const txs = [];

  let sewingInput = 0, sewingOutput = 0, sewingReject = 0;
  let washSend = 0, washReceive = 0, printSend = 0, printReceive = 0, printDirect = 0;
  let heatSealSend = 0, heatSealReceive = 0, finishingRegular = 0, finishingDirect = 0, finishingSend = 0, shortTotal = 0;

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    if (normalizeDate_(r[1]) !== dt) continue;
    const t = mapTxRow_(r);
    const isDir = !!(t.printDirect || (t.remarks && t.remarks.includes(directTag)));
    const txPrintDirect = (isDir && t.printSend > 0) ? t.printSend : 0;
    const txFinDirect = isDir ? (t.printSend > 0 ? t.printSend : t.finishingSend) : 0;
    const txFinRegular = isDir ? Math.max(0, t.finishingSend - txFinDirect) : t.finishingSend;
    const txFinTotal = txFinRegular + txFinDirect;

    txs.push(t);
    sewingInput += t.sewingInput;
    sewingOutput += t.sewingOutput;
    sewingReject += t.sewingReject;
    washSend += t.washSend;
    washReceive += t.washReceive;
    printSend += t.printSend;
    printReceive += t.printReceive;
    printDirect += txPrintDirect;
    heatSealSend += t.heatSealSend;
    heatSealReceive += t.heatSealReceive;
    finishingRegular += txFinRegular;
    finishingDirect += txFinDirect;
    finishingSend += txFinTotal;
    shortTotal += (t.washShort + t.printShort);
  }

  const floorBalance = washReceive - (printSend + finishingRegular);

  return {
    ok: true, date: dt, entriesCount: txs.length,
    sewingInput, sewingOutput, sewingReject,
    washSend, washReceive, printSend, printReceive, printDirect,
    heatSealSend, heatSealReceive,
    finishingRegular, finishingDirect, finishingSend,
    floorBalance, shortTotal,
    transactions: txs
  };
}

function rebuildSummarySheet_() {
  const sheet = getSheetByName_(CONFIG.SHEETS.SUMMARY);
  const headers = CONFIG.HEADERS.SUMMARY;
  const data = getSummaryData_(true);
  const rows = data.rows || [];

  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#037053')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setFrozenRows(1);

  if (!rows.length) return;

  const values = rows.map(r => [
    r.buyer, r.internalRef, r.style, r.color, r.orderQty, "'" + r.line,
    r.sewingInput, r.sewingOutput, r.sewingReject, r.lineBalance,
    r.washSend, r.washReceive, r.washBalance, r.washShort,
    r.printSend, r.printReceive, r.printDirect, r.printShort,
    r.heatSealSend, r.heatSealReceive,
    r.finishingSend, r.status
  ]);

  sheet.getRange(2, 1, values.length, headers.length)
    .setValues(values)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.getRange(2, 6, values.length, 1).setNumberFormat('@');
}


/* =========================================================================
 * SECTION: 08_Utils.gs
 * ========================================================================= */
/**
 * 08_Utils.gs
 * তারিখ ফরম্যাট, ID জেনারেশন, ক্যাশ ক্লিয়ার এবং JSON রেসপন্স হেল্পার
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function cleanText_(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function toNumber_(val) {
  if (typeof val === 'number' && !isNaN(val)) return val;
  if (val === null || val === undefined || val === '') return 0;
  const num = Number(String(val).replace(/,/g, '').trim());
  return isNaN(num) ? 0 : num;
}

function formatLinePad_(val) {
  if (val === null || val === undefined) return '';
  let s = String(val).trim().toUpperCase();
  if (!s || s === '-' || s === 'NONE') return '';

  // Remove leading "LINE" prefix
  s = s.replace(/^LINE\s*[-:]?\s*/i, '');

  // Split multi-line values (e.g. "S-01, S-02" or "08A / 08B"), normalize spacing while KEEPING hyphens & leading zeros
  const parts = s.split(/[,/&]+/);
  const out = [];
  const seen = {};

  for (let i = 0; i < parts.length; i++) {
    let p = parts[i].trim()
      .replace(/\s*-\s*/g, '-')   // "S - 01" -> "S-01"
      .replace(/-+/g, '-')        // "S--01" -> "S-01"
      .replace(/^-|-$/g, '')      // trim stray edge hyphens
      .replace(/\s+/g, '');       // remove inner spaces ("08 A" -> "08A")
    if (!p) continue;
    // Pad single-digit numeric line numbers only (e.g. "8" -> "08"); keep "08", "08A", "S-01", "S-01B", "95" intact
    if (/^[1-9]$/.test(p)) {
      p = '0' + p;
    }
    if (!seen[p]) {
      seen[p] = true;
      out.push(p);
    }
  }
  return out.join(',');
}

function buildOrderKey_(buyer, ref, style, color) {
  return [
    cleanText_(buyer).toUpperCase(),
    cleanText_(ref).toUpperCase(),
    cleanText_(style).toUpperCase(),
    cleanText_(color).toUpperCase()
  ].join('||');
}

function clearAllCaches_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.removeAll([CONFIG.CACHE.SUMMARY_KEY, CONFIG.CACHE.META_KEY]);
  } catch (e) {}
}

/** Lightweight data version stamp for fast multi-user live sync polling */
function bumpDataVersion_() {
  const ver = String(Date.now());
  try {
    PropertiesService.getScriptProperties().setProperty('WP_DATA_VERSION', ver);
  } catch (e) {}
  try {
    CacheService.getScriptCache().put('WP_DATA_VERSION', ver, 21600);
  } catch (e) {}
  return ver;
}

function getDataVersion_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('WP_DATA_VERSION');
    if (cached) return { ok: true, version: cached };
    const stored = PropertiesService.getScriptProperties().getProperty('WP_DATA_VERSION') || '0';
    cache.put('WP_DATA_VERSION', stored, 21600);
    return { ok: true, version: stored };
  } catch (e) {
    return { ok: true, version: '0' };
  }
}

/** Writes an audit log entry to the AuditLog sheet */
function logAudit_(user, action, target, details) {
  try {
    const sheet = getSheetByName_(CONFIG.SHEETS.AUDIT);
    const ts = nowTimestamp_();
    sheet.appendRow([
      ts,
      cleanText_(user).toUpperCase() || 'SYSTEM',
      cleanText_(action).toUpperCase() || 'ACTION',
      cleanText_(target),
      cleanText_(details)
    ]);
    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, 5)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  } catch (e) {}
}

/** Returns most recent audit log rows (newest first) */
function getAuditLog_(limit) {
  const maxRows = Math.min(toNumber_(limit) || 200, 500);
  const sheet = getSheetByName_(CONFIG.SHEETS.AUDIT);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: true, logs: [] };

  const startRow = Math.max(2, lastRow - maxRows + 1);
  const numRows = lastRow - startRow + 1;
  const values = sheet.getRange(startRow, 1, numRows, 5).getValues();
  const logs = values
    .filter(r => r[0] || r[1] || r[2])
    .map(r => ({
      timestamp: String(r[0] || ''),
      user: cleanText_(r[1]),
      action: cleanText_(r[2]),
      target: cleanText_(r[3]),
      details: cleanText_(r[4])
    }))
    .reverse();

  return { ok: true, logs: logs };
}

function todayDate_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function nowTimestamp_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss') + ' BST';
}

function normalizeDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  const s = cleanText_(val);
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  return s;
}

function generateTxId_(sheet) {
  const lastRow = sheet.getLastRow();
  let maxNum = 0;
  if (lastRow > 1) {
    const startRow = Math.max(2, lastRow - 100);
    const vals = sheet.getRange(startRow, 1, lastRow - startRow + 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) {
      const m = String(vals[i][0] || '').match(/(\d+)$/);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  return 'TX-' + String(maxNum + 1).padStart(5, '0');
}
