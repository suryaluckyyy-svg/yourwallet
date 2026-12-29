/**
 * transaction.gs — YOURWALLET Transaction Management & Automatic Balance Tracking
 * Mendukung INCOME, EXPENSE, TRANSFER (non-income/expense), LockService, AuditLogs,
 * dan Backend Search/Filter/Pagination.
 */

var COL_TRX = {
  TRX_ID: 0,
  USER_ID: 1,
  WALLET_ID: 2,
  TO_WALLET_ID: 3,
  TYPE: 4,
  CATEGORY_ID: 5,
  AMOUNT: 6,
  CURRENCY: 7,
  BASE_AMOUNT: 8,
  TRX_DATE: 9,
  NOTE: 10,
  REFERENCE_NO: 11,
  CREATED_AT: 12,
  IS_DELETED: 13
};

var VALID_TRX_TYPES = ['INCOME', 'EXPENSE', 'TRANSFER'];

var DEFAULT_CATEGORIES_SEED = [
  { name: 'Gaji & Tunjangan', type: 'INCOME', color: '#059669' },
  { name: 'Bonus & Komisi', type: 'INCOME', color: '#10b981' },
  { name: 'Usaha / Freelance', type: 'INCOME', color: '#0d9488' },
  { name: 'Hasil Investasi', type: 'INCOME', color: '#4f46e5' },
  { name: 'Pemasukan Lainnya', type: 'INCOME', color: '#64748b' },
  { name: 'Makan & Minum', type: 'EXPENSE', color: '#e11d48' },
  { name: 'Transportasi', type: 'EXPENSE', color: '#f97316' },
  { name: 'Belanja Kebutuhan', type: 'EXPENSE', color: '#8b5cf6' },
  { name: 'Tagihan & Utilitas', type: 'EXPENSE', color: '#0284c7' },
  { name: 'Kesehatan', type: 'EXPENSE', color: '#ec4899' },
  { name: 'Hiburan & Gaya Hidup', type: 'EXPENSE', color: '#eab308' },
  { name: 'Pengeluaran Lainnya', type: 'EXPENSE', color: '#64748b' }
];

/**
 * Memastikan pengguna memiliki kategori bawaan jika sheet Categories untuk userId masih kosong.
 */
function ensureUserCategories(userId) {
  var sheet = getOrCreateSheet('Categories');
  var lastRow = sheet.getLastRow();
  var categories = [];

  if (lastRow > 1) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][COL_CATEGORIES.USER_ID] === userId) {
        categories.push({
          categoryId: rows[i][COL_CATEGORIES.CATEGORY_ID],
          name: rows[i][COL_CATEGORIES.NAME],
          type: rows[i][COL_CATEGORIES.TYPE],
          icon: rows[i][COL_CATEGORIES.ICON],
          color: rows[i][COL_CATEGORIES.COLOR]
        });
      }
    }
  }

  if (categories.length > 0) {
    return categories;
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // Double-check setelah lock
    lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var recheck = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      for (var j = 0; j < recheck.length; j++) {
        if (recheck[j][COL_CATEGORIES.USER_ID] === userId) {
          categories.push({
            categoryId: recheck[j][COL_CATEGORIES.CATEGORY_ID],
            name: recheck[j][COL_CATEGORIES.NAME],
            type: recheck[j][COL_CATEGORIES.TYPE],
            icon: recheck[j][COL_CATEGORIES.ICON],
            color: recheck[j][COL_CATEGORIES.COLOR]
          });
        }
      }
      if (categories.length > 0) return categories;
    }

    for (var k = 0; k < DEFAULT_CATEGORIES_SEED.length; k++) {
      var seed = DEFAULT_CATEGORIES_SEED[k];
      var catId = generateSequentialId(sheet, COL_CATEGORIES.CATEGORY_ID, 'CAT');
      sheet.appendRow([catId, userId, seed.name, seed.type, 'tag', seed.color, 'TRUE']);
      categories.push({
        categoryId: catId,
        name: seed.name,
        type: seed.type,
        icon: 'tag',
        color: seed.color
      });
    }
    SpreadsheetApp.flush();
    return categories;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper internal: Mengubah saldo wallet secara atomik di dalam blok LockService.
 */
function adjustWalletBalanceLocked(walletsSheet, walletId, userId, delta, allowArchived) {
  var lastRow = walletsSheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error('Wallet tidak ditemukan: ' + walletId);
  }

  var rows = walletsSheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (r[COL_WALLETS.WALLET_ID] === walletId) {
      if (r[COL_WALLETS.USER_ID] !== userId) {
        throw new Error('UNAUTHORIZED: Anda tidak memiliki akses ke wallet ' + walletId);
      }
      var isArchived = String(r[COL_WALLETS.IS_ARCHIVED]).toUpperCase() === 'TRUE';
      if (isArchived && !allowArchived) {
        throw new Error('Wallet "' + r[COL_WALLETS.WALLET_NAME] + '" sedang diarsipkan.');
      }

      var currentBalance = parseNumericSafe(r[COL_WALLETS.BALANCE]);
      var nextBalance = currentBalance + delta;
      var walletType = r[COL_WALLETS.WALLET_TYPE];

      if (delta < 0 && nextBalance < 0 && walletType !== 'CREDIT') {
        throw new Error('Saldo wallet "' + r[COL_WALLETS.WALLET_NAME] + '" tidak mencukupi.');
      }

      var targetRow = i + 2;
      var nowStr = getJakartaTimestamp();
      walletsSheet.getRange(targetRow, COL_WALLETS.BALANCE + 1).setValue(nextBalance);
      walletsSheet.getRange(targetRow, COL_WALLETS.UPDATED_AT + 1).setValue(nowStr);

      return {
        walletId: walletId,
        walletName: r[COL_WALLETS.WALLET_NAME],
        currency: r[COL_WALLETS.CURRENCY],
        exchangeRate: parseNumericSafe(r[COL_WALLETS.EXCHANGE_RATE]) || 1,
        beforeBalance: currentBalance,
        afterBalance: nextBalance
      };
    }
  }

  throw new Error('Wallet tidak ditemukan: ' + walletId);
}

/**
 * Helper internal: Menghitung ringkasan Income & Expense bulan berjalan (mengecualikan TRANSFER).
 */
function getMonthlyCashflowSummaryInternal(userId, monthKey) {
  var sheet = getOrCreateSheet('Transactions');
  var lastRow = sheet.getLastRow();
  var income = 0;
  var expense = 0;

  if (lastRow > 1) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r[COL_TRX.USER_ID] !== userId) continue;
      if (String(r[COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') continue;

      var trxDate = String(r[COL_TRX.TRX_DATE] || '');
      if (monthKey && trxDate.substring(0, 7) !== monthKey) continue;

      var trxType = r[COL_TRX.TYPE];
      var baseAmt = parseNumericSafe(r[COL_TRX.BASE_AMOUNT]);

      if (trxType === 'INCOME') {
        income += baseAmt;
      } else if (trxType === 'EXPENSE') {
        expense += baseAmt;
      }
      // TRANSFER sengaja tidak dihitung ke Income maupun Expense
    }
  }

  return {
    monthlyIncome: income,
    monthlyExpense: expense,
    monthlyCashflow: income - expense
  };
}

/**
 * Endpoint: Mengambil transaksi dengan Search, Filter & Pagination di backend.
 */
function apiGetTransactions(token, filters) {
  try {
    var user = requireAuth(token);
    var opts = filters || {};
    var search = String(opts.search || '').trim().toLowerCase();
    var filterType = String(opts.type || '').trim().toUpperCase();
    var filterWalletId = String(opts.walletId || '').trim();
    var filterMonth = String(opts.monthKey || '').trim();
    var limit = Math.min(Math.max(parseInt(opts.limit, 10) || 20, 1), 100);
    var offset = Math.max(parseInt(opts.offset, 10) || 0, 0);

    var walletData = getUserWalletsInternal(user.userId, true);
    var walletMap = {};
    for (var w = 0; w < walletData.wallets.length; w++) {
      walletMap[walletData.wallets[w].walletId] = walletData.wallets[w];
    }

    var categories = ensureUserCategories(user.userId);
    var catMap = {};
    for (var c = 0; c < categories.length; c++) {
      catMap[categories[c].categoryId] = categories[c];
    }

    var sheet = getOrCreateSheet('Transactions');
    var lastRow = sheet.getLastRow();
    var matched = [];

    if (lastRow > 1) {
      var rows = sheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        var r = rows[i];
        if (r[COL_TRX.USER_ID] !== user.userId) continue;
        if (String(r[COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') continue;

        var trxType = r[COL_TRX.TYPE];
        if (filterType && trxType !== filterType) continue;

        var wId = r[COL_TRX.WALLET_ID];
        var toWId = r[COL_TRX.TO_WALLET_ID];
        if (filterWalletId && wId !== filterWalletId && toWId !== filterWalletId) continue;

        var trxDate = String(r[COL_TRX.TRX_DATE] || '');
        if (filterMonth && trxDate.substring(0, 7) !== filterMonth) continue;

        var note = String(r[COL_TRX.NOTE] || '');
        var trxId = r[COL_TRX.TRX_ID];
        var refNo = String(r[COL_TRX.REFERENCE_NO] || '');
        if (search) {
          var hay = (trxId + ' ' + note + ' ' + refNo).toLowerCase();
          if (hay.indexOf(search) === -1) continue;
        }

        var srcWallet = walletMap[wId] || { walletName: wId };
        var dstWallet = toWId ? (walletMap[toWId] || { walletName: toWId }) : null;
        var cat = catMap[r[COL_TRX.CATEGORY_ID]] || { name: trxType === 'TRANSFER' ? 'Transfer Antar-Wallet' : '-' };

        matched.push({
          trxId: trxId,
          walletId: wId,
          walletName: srcWallet.walletName,
          toWalletId: toWId,
          toWalletName: dstWallet ? dstWallet.walletName : '',
          type: trxType,
          categoryId: r[COL_TRX.CATEGORY_ID],
          categoryName: cat.name,
          amount: parseNumericSafe(r[COL_TRX.AMOUNT]),
          currency: r[COL_TRX.CURRENCY],
          baseAmount: parseNumericSafe(r[COL_TRX.BASE_AMOUNT]),
          trxDate: trxDate,
          note: note,
          referenceNo: refNo,
          createdAt: r[COL_TRX.CREATED_AT]
        });
      }
    }

    // Urutkan terbaru terlebih dahulu
    matched.sort(function(a, b) {
      if (a.trxDate !== b.trxDate) return a.trxDate < b.trxDate ? 1 : -1;
      return a.createdAt < b.createdAt ? 1 : -1;
    });

    var total = matched.length;
    var paged = matched.slice(offset, offset + limit);

    return {
      success: true,
      baseCurrency: user.baseCurrency,
      transactions: paged,
      total: total,
      hasMore: (offset + limit) < total,
      wallets: walletData.wallets.filter(function(item) { return !item.isArchived; }),
      categories: categories
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Fungsi inti pencatatan transaksi (dipakai oleh Web App & Webhook n8n).
 */
function createTransactionInternal(user, payload) {
  if (!payload || typeof payload !== 'object') {
    return { success: false, error: 'Payload transaksi tidak valid.' };
  }

  var trxType = String(payload.type || '').trim().toUpperCase();
  var walletId = String(payload.walletId || '').trim();
  var toWalletId = String(payload.toWalletId || '').trim();
  var categoryId = String(payload.categoryId || '').trim();
  var amount = parseNumericSafe(payload.amount);
  var trxDate = String(payload.trxDate || '').trim();
  var note = String(payload.note || '').trim();
  var referenceNo = String(payload.referenceNo || '').trim();

  if (VALID_TRX_TYPES.indexOf(trxType) === -1) {
    return { success: false, error: 'Tipe transaksi harus INCOME, EXPENSE, atau TRANSFER.' };
  }
  if (!walletId) {
    return { success: false, error: 'Wallet sumber wajib dipilih.' };
  }
  if (amount <= 0) {
    return { success: false, error: 'Nominal transaksi harus lebih dari 0.' };
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(trxDate)) {
    trxDate = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  if (trxType === 'TRANSFER') {
    if (!toWalletId) {
      return { success: false, error: 'Wallet tujuan wajib dipilih untuk Transfer.' };
    }
    if (toWalletId === walletId) {
      return { success: false, error: 'Wallet sumber dan tujuan tidak boleh sama.' };
    }
    categoryId = 'TRANSFER';
  } else if (!categoryId) {
    return { success: false, error: 'Kategori wajib dipilih.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var walletsSheet = getOrCreateSheet('Wallets');
    var trxSheet = getOrCreateSheet('Transactions');

    var srcResult;
    var dstResult = null;

    if (trxType === 'INCOME') {
      srcResult = adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, amount, false);
    } else if (trxType === 'EXPENSE') {
      srcResult = adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, -amount, false);
    } else {
      // TRANSFER: kurangi sumber, tambah tujuan (konversi kurs otomatis jika beda mata uang)
      srcResult = adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, -amount, false);
      var destDelta = amount;
      // Baca kurs wallet tujuan dulu untuk konversi akurat
      var wRows = walletsSheet.getRange(2, 1, walletsSheet.getLastRow() - 1, 10).getDisplayValues();
      var destRate = srcResult.exchangeRate;
      var destCur = srcResult.currency;
      for (var i = 0; i < wRows.length; i++) {
        if (wRows[i][COL_WALLETS.WALLET_ID] === toWalletId) {
          destCur = wRows[i][COL_WALLETS.CURRENCY];
          destRate = parseNumericSafe(wRows[i][COL_WALLETS.EXCHANGE_RATE]) || 1;
          break;
        }
      }
      if (destCur !== srcResult.currency) {
        destDelta = (amount * srcResult.exchangeRate) / destRate;
      }
      try {
        dstResult = adjustWalletBalanceLocked(walletsSheet, toWalletId, user.userId, destDelta, false);
      } catch (dstErr) {
        // Rollback saldo wallet sumber jika wallet tujuan gagal
        adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, amount, true);
        throw dstErr;
      }
    }

    var trxId = generateSequentialId(trxSheet, COL_TRX.TRX_ID, 'TRX');
    var baseAmount = amount * srcResult.exchangeRate;
    var nowStr = getJakartaTimestamp();

    trxSheet.appendRow([
      trxId,
      user.userId,
      walletId,
      trxType === 'TRANSFER' ? toWalletId : '',
      trxType,
      categoryId,
      amount,
      srcResult.currency,
      baseAmount,
      trxDate,
      note,
      referenceNo,
      nowStr,
      'FALSE'
    ]);

    writeAuditLog(user.userId, 'Transactions', trxId, 'CREATE_' + trxType, {
      sourceBefore: srcResult.beforeBalance,
      destBefore: dstResult ? dstResult.beforeBalance : null
    }, {
      trxId: trxId,
      amount: amount,
      sourceAfter: srcResult.afterBalance,
      destAfter: dstResult ? dstResult.afterBalance : null
    });

    SpreadsheetApp.flush();
    invalidateUserCache(user.userId);
    return {
      success: true,
      trxId: trxId,
      sourceBalanceAfter: srcResult.afterBalance,
      destBalanceAfter: dstResult ? dstResult.afterBalance : null
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Endpoint Web App: Mencatat transaksi baru.
 */
function apiCreateTransaction(token, payload) {
  try {
    var user = requireAuth(token);
    return createTransactionInternal(user, payload);
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint Web App: Menghapus (Void) transaksi & mengembalikan saldo wallet secara atomik.
 */
function apiDeleteTransaction(token, trxId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(trxId || '').trim();
    if (!cleanId) {
      return { success: false, error: 'trxId tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var trxSheet = getOrCreateSheet('Transactions');
      var walletsSheet = getOrCreateSheet('Wallets');
      var lastRow = trxSheet.getLastRow();
      if (lastRow <= 1) {
        return { success: false, error: 'Transaksi tidak ditemukan.' };
      }

      var rows = trxSheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
      var targetRow = -1;
      var trxRow = null;

      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_TRX.TRX_ID] === cleanId) {
          if (rows[i][COL_TRX.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Anda tidak memiliki akses ke transaksi ini.' };
          }
          if (String(rows[i][COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') {
            return { success: false, error: 'Transaksi sudah dibatalkan sebelumnya.' };
          }
          targetRow = i + 2;
          trxRow = rows[i];
          break;
        }
      }

      if (targetRow === -1) {
        return { success: false, error: 'Transaksi tidak ditemukan.' };
      }

      var trxType = trxRow[COL_TRX.TYPE];
      var walletId = trxRow[COL_TRX.WALLET_ID];
      var toWalletId = trxRow[COL_TRX.TO_WALLET_ID];
      var amount = parseNumericSafe(trxRow[COL_TRX.AMOUNT]);
      var baseAmount = parseNumericSafe(trxRow[COL_TRX.BASE_AMOUNT]);

      if (trxType === 'INCOME') {
        adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, -amount, true);
      } else if (trxType === 'EXPENSE') {
        adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, amount, true);
      } else if (trxType === 'TRANSFER') {
        // Kembalikan ke sumber & kurangi tujuan
        var wRows = walletsSheet.getRange(2, 1, walletsSheet.getLastRow() - 1, 10).getDisplayValues();
        var destRate = 1;
        var destCur = trxRow[COL_TRX.CURRENCY];
        for (var j = 0; j < wRows.length; j++) {
          if (wRows[j][COL_WALLETS.WALLET_ID] === toWalletId) {
            destCur = wRows[j][COL_WALLETS.CURRENCY];
            destRate = parseNumericSafe(wRows[j][COL_WALLETS.EXCHANGE_RATE]) || 1;
            break;
          }
        }
        var destReversal = (destCur !== trxRow[COL_TRX.CURRENCY]) ? (baseAmount / destRate) : amount;
        adjustWalletBalanceLocked(walletsSheet, toWalletId, user.userId, -destReversal, true);
        adjustWalletBalanceLocked(walletsSheet, walletId, user.userId, amount, true);
      }

      trxSheet.getRange(targetRow, COL_TRX.IS_DELETED + 1).setValue('TRUE');
      writeAuditLog(user.userId, 'Transactions', cleanId, 'VOID_' + trxType, {
        amount: amount,
        walletId: walletId,
        toWalletId: toWalletId
      }, { isDeleted: true });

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
 * Endpoint: Mengambil seluruh kategori milik user.
 */
function apiGetCategories(token) {
  try {
    var user = requireAuth(token);
    var cached = getCachedUserPayload(user.userId, 'cats');
    if (cached) return cached;
    var categories = ensureUserCategories(user.userId);
    var res = { success: true, categories: categories };
    setCachedUserPayload(user.userId, 'cats', res, 300);
    return res;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menambah kategori baru milik user.
 */
function apiCreateCategory(token, payload) {
  try {
    var user = requireAuth(token);
    var name = String((payload && payload.name) || '').trim();
    var type = String((payload && payload.type) || 'EXPENSE').trim().toUpperCase();
    var color = String((payload && payload.color) || '#0f766e').trim();

    if (name.length < 2) return { success: false, error: 'Nama kategori minimal 2 karakter.' };
    if (type !== 'INCOME' && type !== 'EXPENSE') return { success: false, error: 'Tipe kategori harus INCOME atau EXPENSE.' };
    if (!/^#[0-9a-fA-F]{6}$/.test(color)) color = '#0f766e';

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Categories');
      var catId = generateSequentialId(sheet, COL_CATEGORIES.CATEGORY_ID, 'CAT');
      sheet.appendRow([catId, user.userId, name, type, 'tag', color, 'FALSE']);
      writeAuditLog(user.userId, 'Categories', catId, 'CREATE_CATEGORY', null, { name: name, type: type, color: color });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, categoryId: catId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit nama, tipe, dan warna kategori.
 */
function apiUpdateCategory(token, payload) {
  try {
    var user = requireAuth(token);
    var catId = String((payload && payload.categoryId) || '').trim();
    var name = String((payload && payload.name) || '').trim();
    var type = String((payload && payload.type) || 'EXPENSE').trim().toUpperCase();
    var color = String((payload && payload.color) || '#0f766e').trim();

    if (!catId || name.length < 2) return { success: false, error: 'Nama kategori minimal 2 karakter.' };
    if (type !== 'INCOME' && type !== 'EXPENSE') return { success: false, error: 'Tipe harus INCOME atau EXPENSE.' };
    if (!/^#[0-9a-fA-F]{6}$/.test(color)) color = '#0f766e';

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Categories');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Kategori tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_CATEGORIES.CATEGORY_ID] === catId) {
          if (rows[i][COL_CATEGORIES.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          sheet.getRange(rowNum, COL_CATEGORIES.NAME + 1).setValue(name);
          sheet.getRange(rowNum, COL_CATEGORIES.TYPE + 1).setValue(type);
          sheet.getRange(rowNum, COL_CATEGORIES.COLOR + 1).setValue(color);
          writeAuditLog(user.userId, 'Categories', catId, 'EDIT_CATEGORY', null, { name: name, type: type, color: color });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Kategori tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menghapus kategori (ditolak jika masih dipakai transaksi aktif).
 */
function apiDeleteCategory(token, categoryId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(categoryId || '').trim();
    if (!cleanId) return { success: false, error: 'categoryId tidak valid.' };

    var trxSheet = getOrCreateSheet('Transactions');
    if (trxSheet.getLastRow() > 1) {
      var tRows = trxSheet.getRange(2, 1, trxSheet.getLastRow() - 1, 14).getDisplayValues();
      for (var t = 0; t < tRows.length; t++) {
        if (tRows[t][COL_TRX.USER_ID] === user.userId &&
            String(tRows[t][COL_TRX.IS_DELETED]).toUpperCase() !== 'TRUE' &&
            tRows[t][COL_TRX.CATEGORY_ID] === cleanId) {
          return { success: false, error: 'Kategori masih digunakan oleh transaksi aktif. Ubah atau batalkan transaksi terkait terlebih dahulu.' };
        }
      }
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Categories');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Kategori tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_CATEGORIES.CATEGORY_ID] === cleanId) {
          if (rows[i][COL_CATEGORIES.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          sheet.deleteRow(i + 2);
          writeAuditLog(user.userId, 'Categories', cleanId, 'DELETE_CATEGORY', { name: rows[i][COL_CATEGORIES.NAME] }, null);
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Kategori tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

