/**
 * setup.gs — YOURWALLET Database Initializer (Safe Migration)
 * Mengelola pembuatan & sinkronisasi 15 sheet secara idempoten dan non-destruktif.
 * Aturan ZettBOT: Nama sheet TANPA karakter underscore (_), kolom baru ditambah di kanan.
 */

var SHEET_SCHEMAS = {
  Users: ['userId', 'name', 'email', 'passwordHash', 'salt', 'baseCurrency', 'createdAt', 'status'],
  Sessions: ['token', 'userId', 'expiresAt', 'createdAt'],
  Wallets: ['walletId', 'userId', 'walletName', 'walletType', 'currency', 'exchangeRate', 'balance', 'isArchived', 'createdAt', 'updatedAt'],
  Categories: ['categoryId', 'userId', 'name', 'type', 'icon', 'color', 'isDefault'],
  Transactions: ['trxId', 'userId', 'walletId', 'toWalletId', 'type', 'categoryId', 'amount', 'currency', 'baseAmount', 'trxDate', 'note', 'referenceNo', 'createdAt', 'isDeleted'],
  Budgets: ['budgetId', 'userId', 'categoryId', 'monthKey', 'limitAmount', 'createdAt'],
  Bills: ['billId', 'userId', 'title', 'walletId', 'categoryId', 'amount', 'dueDate', 'frequency', 'status', 'lastPaidAt', 'remindDaysBefore'],
  Debts: ['debtId', 'userId', 'personName', 'debtType', 'totalAmount', 'paidAmount', 'dueDate', 'walletId', 'status', 'note'],
  Savings: ['savingId', 'userId', 'title', 'walletId', 'targetAmount', 'currentAmount', 'targetDate', 'status'],
  Investments: ['investId', 'userId', 'assetName', 'assetType', 'walletId', 'investedAmount', 'currentValue', 'currency', 'updatedAt'],
  Goals: ['goalId', 'userId', 'title', 'targetAmount', 'currentAmount', 'deadline', 'priority', 'status'],
  RecurringRules: ['ruleId', 'userId', 'walletId', 'type', 'categoryId', 'amount', 'interval', 'nextRunDate', 'isActive', 'note'],
  MonthlySnapshots: ['snapshotId', 'userId', 'monthKey', 'totalIncome', 'totalExpense', 'netCashflow', 'totalNetWorth', 'createdAt'],
  AuditLogs: ['logId', 'userId', 'entity', 'entityId', 'action', 'beforeJson', 'afterJson', 'timestamp'],
  Notifications: ['notifId', 'userId', 'title', 'message', 'type', 'isRead', 'createdAt']
};

/**
 * Mengembalikan timestamp baku Asia/Jakarta (yyyy-MM-dd HH:mm:ss).
 */
function getJakartaTimestamp() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Mengambil Spreadsheet aktif.
 */
function getDatabaseSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Menjalankan Safe Migration untuk seluruh 15 sheet yang terdaftar di SHEET_SCHEMAS.
 * Aman dijalankan berulang kali tanpa menghapus data pengguna yang sudah ada.
 */
function setupDatabase() {
  var ss = getDatabaseSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Sheets.');
  }

  var sheetNames = Object.keys(SHEET_SCHEMAS);
  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    ensureSheetSchema(ss, name, SHEET_SCHEMAS[name]);
  }

  SpreadsheetApp.flush();
  return {
    success: true,
    sheetsCount: sheetNames.length,
    message: 'Safe Migration selesai. Seluruh ' + sheetNames.length + ' sheet siap digunakan.'
  };
}

/**
 * Memastikan sheet ada dan header kolom sinkron tanpa menimpa data lama.
 */
function ensureSheetSchema(ss, sheetName, expectedHeaders) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    return sheet;
  }

  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    return sheet;
  }

  var existingHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var missingHeaders = [];
  for (var i = 0; i < expectedHeaders.length; i++) {
    if (existingHeaders.indexOf(expectedHeaders[i]) === -1) {
      missingHeaders.push(expectedHeaders[i]);
    }
  }

  if (missingHeaders.length > 0) {
    sheet.getRange(1, lastCol + 1, 1, missingHeaders.length).setValues([missingHeaders]);
    sheet.getRange(1, lastCol + 1, 1, missingHeaders.length).setFontWeight('bold');
  }

  return sheet;
}

/**
 * Mengambil sheet berdasarkan nama; otomatis menjalankan setup jika belum ada.
 */
function getOrCreateSheet(sheetName) {
  var ss = getDatabaseSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet && SHEET_SCHEMAS[sheetName]) {
    sheet = ensureSheetSchema(ss, sheetName, SHEET_SCHEMAS[sheetName]);
    SpreadsheetApp.flush();
  }
  if (!sheet) {
    throw new Error('Sheet tidak ditemukan: ' + sheetName);
  }
  return sheet;
}

/**
 * Generator ID Sekuensial Anti-Tabrakan: PREFIX-YYYYMM-XXX
 * Wajib dipanggil di dalam blok LockService.
 */
function generateSequentialId(sheet, idColIndex, prefix) {
  var ym = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMM');
  var fullPrefix = prefix + '-' + ym + '-';
  var lastRow = sheet.getLastRow();
  var maxNum = 0;

  if (lastRow > 1) {
    var values = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      var val = String(values[i][0] || '');
      if (val.indexOf(fullPrefix) === 0) {
        var numPart = parseInt(val.substring(fullPrefix.length), 10);
        if (!isNaN(numPart) && numPart > maxNum) {
          maxNum = numPart;
        }
      }
    }
  }

  var nextNum = maxNum + 1;
  var padded = String(nextNum);
  while (padded.length < 3) {
    padded = '0' + padded;
  }
  return fullPrefix + padded;
}

/**
 * Versioned Server-Side Cache Helpers (CacheService) untuk mempercepat render data.
 */
function getUserCacheVersion(userId) {
  try {
    var cache = CacheService.getScriptCache();
    var ver = cache.get('VER_' + userId);
    if (!ver) {
      ver = '1';
      cache.put('VER_' + userId, ver, 21600);
    }
    return ver;
  } catch (e) {
    return '1';
  }
}

function getCachedUserPayload(userId, key) {
  try {
    var ver = getUserCacheVersion(userId);
    var raw = CacheService.getScriptCache().get('DATA_' + userId + '_v' + ver + '_' + key);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function setCachedUserPayload(userId, key, data, ttlSeconds) {
  try {
    var ver = getUserCacheVersion(userId);
    var json = JSON.stringify(data);
    if (json.length < 95000) {
      CacheService.getScriptCache().put('DATA_' + userId + '_v' + ver + '_' + key, json, ttlSeconds || 180);
    }
  } catch (e) {}
}

function invalidateUserCache(userId) {
  try {
    if (!userId) return;
    var nextVer = String(new Date().getTime());
    CacheService.getScriptCache().put('VER_' + userId, nextVer, 21600);
  } catch (e) {}
}
