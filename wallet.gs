/**
 * wallet.gs — YOURWALLET My Wallets (Multi-Currency) & Default Categories
 * Menggunakan Index-Based Column Mapping, Server-Side RLS, LockService, dan AuditLogs.
 */

var COL_WALLETS = {
  WALLET_ID: 0,
  USER_ID: 1,
  WALLET_NAME: 2,
  WALLET_TYPE: 3,
  CURRENCY: 4,
  EXCHANGE_RATE: 5,
  BALANCE: 6,
  IS_ARCHIVED: 7,
  CREATED_AT: 8,
  UPDATED_AT: 9
};

var COL_CATEGORIES = {
  CATEGORY_ID: 0,
  USER_ID: 1,
  NAME: 2,
  TYPE: 3,
  ICON: 4,
  COLOR: 5,
  IS_DEFAULT: 6
};

var VALID_WALLET_TYPES = ['CASH', 'BANK', 'EWALLET', 'INVESTMENT', 'CREDIT'];

/**
 * Helper parsing angka aman dari string Google Sheets.
 */
function parseNumericSafe(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  var cleaned = String(val || '0').replace(/[^0-9.\-]/g, '');
  var num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * Mengambil seluruh wallet milik userId (internal helper untuk Dashboard & API).
 */
function getUserWalletsInternal(userId, includeArchived) {
  var sheet = getOrCreateSheet('Wallets');
  var lastRow = sheet.getLastRow();
  var wallets = [];
  var totalBaseBalance = 0;
  var activeCount = 0;

  if (lastRow > 1) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r[COL_WALLETS.USER_ID] !== userId) continue;

      var isArchived = String(r[COL_WALLETS.IS_ARCHIVED]).toUpperCase() === 'TRUE';
      if (!includeArchived && isArchived) continue;

      var balance = parseNumericSafe(r[COL_WALLETS.BALANCE]);
      var rate = parseNumericSafe(r[COL_WALLETS.EXCHANGE_RATE]) || 1;
      var baseBalance = balance * rate;

      if (!isArchived) {
        totalBaseBalance += baseBalance;
        activeCount++;
      }

      wallets.push({
        walletId: r[COL_WALLETS.WALLET_ID],
        walletName: r[COL_WALLETS.WALLET_NAME],
        walletType: r[COL_WALLETS.WALLET_TYPE],
        currency: r[COL_WALLETS.CURRENCY],
        exchangeRate: rate,
        balance: balance,
        baseBalance: baseBalance,
        isArchived: isArchived,
        createdAt: r[COL_WALLETS.CREATED_AT],
        updatedAt: r[COL_WALLETS.UPDATED_AT]
      });
    }
  }

  return {
    wallets: wallets,
    totalBaseBalance: totalBaseBalance,
    activeCount: activeCount
  };
}

/**
 * Endpoint: Mengambil daftar wallet milik pengguna yang sedang login.
 */
function apiGetWallets(token, includeArchived) {
  try {
    var user = requireAuth(token);
    var incArch = Boolean(includeArchived);
    var cacheKey = 'wlt_' + (incArch ? '1' : '0');
    var cached = getCachedUserPayload(user.userId, cacheKey);
    if (cached) return cached;

    var data = getUserWalletsInternal(user.userId, incArch);
    var res = {
      success: true,
      baseCurrency: user.baseCurrency,
      wallets: data.wallets,
      totalBaseBalance: data.totalBaseBalance,
      activeCount: data.activeCount
    };
    setCachedUserPayload(user.userId, cacheKey, res, 180);
    return res;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membuat wallet baru (saldo awal dicatat secara atomik + AuditLogs).
 */
function apiCreateWallet(token, payload) {
  try {
    var user = requireAuth(token);
    if (!payload || typeof payload !== 'object') {
      return { success: false, error: 'Payload wallet tidak valid.' };
    }

    var walletName = String(payload.walletName || '').trim();
    var walletType = String(payload.walletType || 'BANK').trim().toUpperCase();
    var currency = String(payload.currency || user.baseCurrency || 'IDR').trim().toUpperCase();
    var exchangeRate = parseNumericSafe(payload.exchangeRate);
    var initialBalance = parseNumericSafe(payload.balance);

    if (walletName.length < 2) {
      return { success: false, error: 'Nama wallet minimal 2 karakter.' };
    }
    if (VALID_WALLET_TYPES.indexOf(walletType) === -1) {
      return { success: false, error: 'Tipe wallet tidak valid.' };
    }
    if (!/^[A-Z]{3}$/.test(currency)) {
      return { success: false, error: 'Kode mata uang harus 3 huruf (contoh: IDR, USD).' };
    }
    if (currency === user.baseCurrency) {
      exchangeRate = 1;
    } else if (exchangeRate <= 0) {
      return { success: false, error: 'Kurs konversi harus lebih dari 0.' };
    }
    if (initialBalance < 0) {
      return { success: false, error: 'Saldo awal tidak boleh negatif.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Wallets');
      var walletId = generateSequentialId(sheet, COL_WALLETS.WALLET_ID, 'WLT');
      var nowStr = getJakartaTimestamp();

      sheet.appendRow([
        walletId,
        user.userId,
        walletName,
        walletType,
        currency,
        exchangeRate,
        initialBalance,
        'FALSE',
        nowStr,
        nowStr
      ]);

      writeAuditLog(user.userId, 'Wallets', walletId, 'CREATE_WALLET', null, {
        walletId: walletId,
        walletName: walletName,
        walletType: walletType,
        currency: currency,
        exchangeRate: exchangeRate,
        balance: initialBalance
      });

      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return {
        success: true,
        wallet: {
          walletId: walletId,
          walletName: walletName,
          walletType: walletType,
          currency: currency,
          exchangeRate: exchangeRate,
          balance: initialBalance,
          baseBalance: initialBalance * exchangeRate,
          isArchived: false,
          createdAt: nowStr,
          updatedAt: nowStr
        }
      };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengubah metadata wallet (nama, tipe, mata uang, kurs).
 * Saldo hanya berubah melalui transaksi agar audit trail tetap terjaga.
 */
function apiUpdateWallet(token, payload) {
  try {
    var user = requireAuth(token);
    if (!payload || !payload.walletId) {
      return { success: false, error: 'walletId wajib diisi.' };
    }

    var walletId = String(payload.walletId).trim();
    var walletName = String(payload.walletName || '').trim();
    var walletType = String(payload.walletType || 'BANK').trim().toUpperCase();
    var currency = String(payload.currency || user.baseCurrency).trim().toUpperCase();
    var exchangeRate = parseNumericSafe(payload.exchangeRate);

    if (walletName.length < 2) {
      return { success: false, error: 'Nama wallet minimal 2 karakter.' };
    }
    if (VALID_WALLET_TYPES.indexOf(walletType) === -1) {
      return { success: false, error: 'Tipe wallet tidak valid.' };
    }
    if (!/^[A-Z]{3}$/.test(currency)) {
      return { success: false, error: 'Kode mata uang harus 3 huruf.' };
    }
    if (currency === user.baseCurrency) {
      exchangeRate = 1;
    } else if (exchangeRate <= 0) {
      return { success: false, error: 'Kurs konversi harus lebih dari 0.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Wallets');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return { success: false, error: 'Wallet tidak ditemukan.' };
      }

      var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      var targetRowIdx = -1;
      var beforeData = null;

      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_WALLETS.WALLET_ID] === walletId) {
          if (rows[i][COL_WALLETS.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Anda tidak memiliki akses ke wallet ini.' };
          }
          targetRowIdx = i + 2;
          beforeData = {
            walletName: rows[i][COL_WALLETS.WALLET_NAME],
            walletType: rows[i][COL_WALLETS.WALLET_TYPE],
            currency: rows[i][COL_WALLETS.CURRENCY],
            exchangeRate: parseNumericSafe(rows[i][COL_WALLETS.EXCHANGE_RATE])
          };
          break;
        }
      }

      if (targetRowIdx === -1) {
        return { success: false, error: 'Wallet tidak ditemukan.' };
      }

      var nowStr = getJakartaTimestamp();
      sheet.getRange(targetRowIdx, COL_WALLETS.WALLET_NAME + 1).setValue(walletName);
      sheet.getRange(targetRowIdx, COL_WALLETS.WALLET_TYPE + 1).setValue(walletType);
      sheet.getRange(targetRowIdx, COL_WALLETS.CURRENCY + 1).setValue(currency);
      sheet.getRange(targetRowIdx, COL_WALLETS.EXCHANGE_RATE + 1).setValue(exchangeRate);
      sheet.getRange(targetRowIdx, COL_WALLETS.UPDATED_AT + 1).setValue(nowStr);

      writeAuditLog(user.userId, 'Wallets', walletId, 'UPDATE_WALLET', beforeData, {
        walletName: walletName,
        walletType: walletType,
        currency: currency,
        exchangeRate: exchangeRate
      });

      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengarsipkan atau mengaktifkan kembali wallet.
 */
function apiToggleArchiveWallet(token, walletId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(walletId || '').trim();
    if (!cleanId) {
      return { success: false, error: 'walletId tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Wallets');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return { success: false, error: 'Wallet tidak ditemukan.' };
      }

      var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      var targetRowIdx = -1;
      var currentArchived = false;

      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_WALLETS.WALLET_ID] === cleanId) {
          if (rows[i][COL_WALLETS.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Anda tidak memiliki akses ke wallet ini.' };
          }
          targetRowIdx = i + 2;
          currentArchived = String(rows[i][COL_WALLETS.IS_ARCHIVED]).toUpperCase() === 'TRUE';
          break;
        }
      }

      if (targetRowIdx === -1) {
        return { success: false, error: 'Wallet tidak ditemukan.' };
      }

      var nextVal = currentArchived ? 'FALSE' : 'TRUE';
      var nowStr = getJakartaTimestamp();
      sheet.getRange(targetRowIdx, COL_WALLETS.IS_ARCHIVED + 1).setValue(nextVal);
      sheet.getRange(targetRowIdx, COL_WALLETS.UPDATED_AT + 1).setValue(nowStr);

      writeAuditLog(
        user.userId,
        'Wallets',
        cleanId,
        currentArchived ? 'UNARCHIVE_WALLET' : 'ARCHIVE_WALLET',
        { isArchived: currentArchived },
        { isArchived: !currentArchived }
      );

      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, isArchived: !currentArchived };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

