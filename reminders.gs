/**
 * reminders.gs — YOURWALLET Phase 7: Recurring Transactions, Notifications, Pengingat,
 * Financial Insights, Export/Import CSV (Excel), & n8n-Telegram Integration Helpers.
 */

var COL_RECURRING = {
  RULE_ID: 0,
  USER_ID: 1,
  WALLET_ID: 2,
  TYPE: 3,
  CATEGORY_ID: 4,
  AMOUNT: 5,
  INTERVAL: 6,
  NEXT_RUN_DATE: 7,
  IS_ACTIVE: 8,
  NOTE: 9
};

var COL_NOTIFS = {
  NOTIF_ID: 0,
  USER_ID: 1,
  TITLE: 2,
  MESSAGE: 3,
  TYPE: 4,
  IS_READ: 5,
  CREATED_AT: 6
};

/**
 * Helper: Mencari user berdasarkan userId atau email (untuk Trigger & Webhook n8n).
 */
function findUserByIdOrEmailInternal(userIdOrEmail) {
  var key = String(userIdOrEmail || '').trim().toLowerCase();
  if (!key) return null;
  var sheet = getOrCreateSheet('Users');
  if (sheet.getLastRow() <= 1) return null;
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getDisplayValues();
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][COL_USERS.STATUS] !== 'ACTIVE') continue;
    if (rows[i][COL_USERS.USER_ID].toLowerCase() === key || rows[i][COL_USERS.EMAIL].toLowerCase() === key) {
      return {
        userId: rows[i][COL_USERS.USER_ID],
        name: rows[i][COL_USERS.NAME],
        email: rows[i][COL_USERS.EMAIL],
        baseCurrency: rows[i][COL_USERS.BASE_CURRENCY] || 'IDR'
      };
    }
  }
  return null;
}

/**
 * Helper: Membuat notifikasi in-app.
 */
function createNotificationInternal(userId, title, message, type) {
  var sheet = getOrCreateSheet('Notifications');
  var notifId = generateSequentialId(sheet, COL_NOTIFS.NOTIF_ID, 'NTF');
  sheet.appendRow([notifId, userId, title, message, type || 'INFO', 'FALSE', getJakartaTimestamp()]);
  return notifId;
}

/**
 * Menghitung tanggal berikutnya berdasarkan interval (DAILY, WEEKLY, MONTHLY).
 */
function computeNextRunDate(dateStr, interval) {
  var parts = String(dateStr).split('-');
  var d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
  if (interval === 'DAILY') d.setDate(d.getDate() + 1);
  else if (interval === 'WEEKLY') d.setDate(d.getDate() + 7);
  else d.setMonth(d.getMonth() + 1);
  return Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM-dd');
}

/**
 * Menghasilkan Financial Insights berdasarkan data aktual user.
 */
function buildFinancialInsightsInternal(user, monthKey) {
  var insights = [];
  var cashflow = getMonthlyCashflowSummaryInternal(user.userId, monthKey);
  var walletData = getUserWalletsInternal(user.userId, false);

  if (cashflow.monthlyIncome > 0) {
    var sr = Math.round(((cashflow.monthlyIncome - cashflow.monthlyExpense) / cashflow.monthlyIncome) * 100);
    if (sr >= 20) {
      insights.push({ level: 'GOOD', title: 'Rasio Tabungan Sehat (' + sr + '%)', detail: 'Anda menyisihkan lebih dari 20% pemasukan bulan ini.' });
    } else if (sr >= 0) {
      insights.push({ level: 'WARN', title: 'Rasio Tabungan Tipis (' + sr + '%)', detail: 'Pertimbangkan menekan pengeluaran non-esensial agar tabungan mencapai minimal 20%.' });
    } else {
      insights.push({ level: 'ALERT', title: 'Pengeluaran Melebihi Pemasukan', detail: 'Arus kas bulan ' + monthKey + ' defisit. Evaluasi pos pengeluaran terbesar Anda.' });
    }
  } else {
    insights.push({ level: 'INFO', title: 'Belum Ada Pemasukan Tercatat', detail: 'Catat pemasukan bulan ' + monthKey + ' untuk melihat analisis rasio tabungan.' });
  }

  if (walletData.activeCount === 0) {
    insights.push({ level: 'WARN', title: 'Belum Ada Wallet Aktif', detail: 'Buat minimal 1 wallet agar seluruh transaksi terhubung dengan saldo.' });
  }

  var dueBills = getDueBillsInternal(user.userId, 3);
  if (dueBills.length > 0) {
    insights.push({
      level: 'ALERT',
      title: dueBills.length + ' Tagihan Mendekati Jatuh Tempo',
      detail: 'Tagihan terdekat: ' + dueBills[0].title + ' (jatuh tempo ' + dueBills[0].dueDate + ').'
    });
  }

  return insights;
}

/**
 * Mengambil daftar tagihan UNPAID yang jatuh tempo dalam N hari ke depan (atau sudah lewat).
 */
function getDueBillsInternal(userId, withinDays) {
  var sheet = getOrCreateSheet('Bills');
  var result = [];
  if (sheet.getLastRow() <= 1) return result;

  var now = new Date();
  var limitDate = new Date(now.getTime() + (withinDays * 86400000));
  var limitStr = Utilities.formatDate(limitDate, 'Asia/Jakarta', 'yyyy-MM-dd');

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).getDisplayValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (userId && r[COL_BILLS.USER_ID] !== userId) continue;
    if (r[COL_BILLS.STATUS] === 'PAID') continue;
    var due = String(r[COL_BILLS.DUE_DATE] || '');
    if (due && due <= limitStr) {
      result.push({
        billId: r[COL_BILLS.BILL_ID],
        userId: r[COL_BILLS.USER_ID],
        title: r[COL_BILLS.TITLE],
        amount: parseNumericSafe(r[COL_BILLS.AMOUNT]),
        dueDate: due,
        frequency: r[COL_BILLS.FREQUENCY]
      });
    }
  }
  result.sort(function(a, b) { return a.dueDate > b.dueDate ? 1 : -1; });
  return result;
}

/**
 * Menjalankan proses Recurring Transactions & Pengingat Tagihan (untuk Trigger Harian GAS / tombol manual).
 */
function runDailyRecurringAndReminders(targetUserId) {
  var todayStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  var processedCount = 0;
  var reminderCount = 0;

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var recSheet = getOrCreateSheet('RecurringRules');
    if (recSheet.getLastRow() > 1) {
      var rRows = recSheet.getRange(2, 1, recSheet.getLastRow() - 1, 10).getDisplayValues();
      for (var i = 0; i < rRows.length; i++) {
        var r = rRows[i];
        var uid = r[COL_RECURRING.USER_ID];
        if (targetUserId && uid !== targetUserId) continue;
        if (String(r[COL_RECURRING.IS_ACTIVE]).toUpperCase() !== 'TRUE') continue;
        var nextRun = String(r[COL_RECURRING.NEXT_RUN_DATE] || '');
        if (!nextRun || nextRun > todayStr) continue;

        var userObj = findUserByIdOrEmailInternal(uid);
        if (!userObj) continue;

        var trxRes = createTransactionInternal(userObj, {
          type: r[COL_RECURRING.TYPE],
          walletId: r[COL_RECURRING.WALLET_ID],
          categoryId: r[COL_RECURRING.CATEGORY_ID],
          amount: parseNumericSafe(r[COL_RECURRING.AMOUNT]),
          trxDate: todayStr,
          note: '[Otomatis] ' + (r[COL_RECURRING.NOTE] || 'Transaksi Rutin'),
          referenceNo: r[COL_RECURRING.RULE_ID]
        });

        if (trxRes.success) {
          var nextDate = computeNextRunDate(nextRun, r[COL_RECURRING.INTERVAL]);
          recSheet.getRange(i + 2, COL_RECURRING.NEXT_RUN_DATE + 1).setValue(nextDate);
          createNotificationInternal(uid, 'Transaksi Rutin Dieksekusi', 'Rule ' + r[COL_RECURRING.RULE_ID] + ' berhasil dicatat.', 'RECURRING');
          processedCount++;
        }
      }
    }

    var dueBills = getDueBillsInternal(targetUserId || null, 3);
    for (var b = 0; b < dueBills.length; b++) {
      var bl = dueBills[b];
      createNotificationInternal(
        bl.userId,
        'Pengingat Tagihan: ' + bl.title,
        'Jatuh tempo pada ' + bl.dueDate + ' sebesar ' + bl.amount,
        'BILL_REMINDER'
      );
      reminderCount++;
    }

    SpreadsheetApp.flush();
    return { success: true, processedRecurring: processedCount, remindersCreated: reminderCount };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Endpoint Web App: Mengambil Insights, Notifications, Recurring Rules, & Status Konfigurasi n8n.
 */
function apiGetIntegrationsAndInsights(token) {
  try {
    var user = requireAuth(token);
    var cachedInt = getCachedUserPayload(user.userId, 'integrations');
    if (cachedInt) return cachedInt;
    var monthKey = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
    var insights = buildFinancialInsightsInternal(user, monthKey);
    var walletData = getUserWalletsInternal(user.userId, false);
    var categories = ensureUserCategories(user.userId);

    var notifs = [];
    var nSheet = getOrCreateSheet('Notifications');
    if (nSheet.getLastRow() > 1) {
      var nRows = nSheet.getRange(2, 1, nSheet.getLastRow() - 1, 7).getDisplayValues();
      for (var i = nRows.length - 1; i >= 0 && notifs.length < 20; i--) {
        if (nRows[i][COL_NOTIFS.USER_ID] !== user.userId) continue;
        notifs.push({
          notifId: nRows[i][COL_NOTIFS.NOTIF_ID],
          title: nRows[i][COL_NOTIFS.TITLE],
          message: nRows[i][COL_NOTIFS.MESSAGE],
          type: nRows[i][COL_NOTIFS.TYPE],
          isRead: String(nRows[i][COL_NOTIFS.IS_READ]).toUpperCase() === 'TRUE',
          createdAt: nRows[i][COL_NOTIFS.CREATED_AT]
        });
      }
    }

    var rules = [];
    var recSheet = getOrCreateSheet('RecurringRules');
    if (recSheet.getLastRow() > 1) {
      var rRows = recSheet.getRange(2, 1, recSheet.getLastRow() - 1, 10).getDisplayValues();
      for (var j = 0; j < rRows.length; j++) {
        if (rRows[j][COL_RECURRING.USER_ID] !== user.userId) continue;
        rules.push({
          ruleId: rRows[j][COL_RECURRING.RULE_ID],
          walletId: rRows[j][COL_RECURRING.WALLET_ID],
          type: rRows[j][COL_RECURRING.TYPE],
          categoryId: rRows[j][COL_RECURRING.CATEGORY_ID],
          amount: parseNumericSafe(rRows[j][COL_RECURRING.AMOUNT]),
          interval: rRows[j][COL_RECURRING.INTERVAL],
          nextRunDate: rRows[j][COL_RECURRING.NEXT_RUN_DATE],
          isActive: String(rRows[j][COL_RECURRING.IS_ACTIVE]).toUpperCase() === 'TRUE',
          note: rRows[j][COL_RECURRING.NOTE]
        });
      }
    }

    var existingKey = PropertiesService.getScriptProperties().getProperty('N8N_API_KEY');
    var webAppUrl = '';
    try { webAppUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

    var intRes = {
      success: true,
      baseCurrency: user.baseCurrency,
      insights: insights,
      notifications: notifs,
      recurringRules: rules,
      wallets: walletData.wallets,
      categories: categories,
      n8n: {
        hasApiKey: Boolean(existingKey),
        maskedKey: existingKey ? ('****' + existingKey.slice(-6)) : 'Belum dibuat',
        webhookUrl: webAppUrl
      }
    };
    setCachedUserPayload(user.userId, 'integrations', intRes, 180);
    return intRes;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membuat Recurring Rule baru.
 */
function apiCreateRecurringRule(token, payload) {
  try {
    var user = requireAuth(token);
    var walletId = String((payload && payload.walletId) || '').trim();
    var type = String((payload && payload.type) || 'EXPENSE').trim().toUpperCase();
    var categoryId = String((payload && payload.categoryId) || '').trim();
    var amount = parseNumericSafe(payload && payload.amount);
    var interval = String((payload && payload.interval) || 'MONTHLY').trim().toUpperCase();
    var nextRunDate = String((payload && payload.nextRunDate) || '').trim();
    var note = String((payload && payload.note) || '').trim();

    if (!walletId || !categoryId || amount <= 0) return { success: false, error: 'Data transaksi rutin tidak lengkap.' };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(nextRunDate)) return { success: false, error: 'Tanggal mulai tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('RecurringRules');
      var ruleId = generateSequentialId(sheet, COL_RECURRING.RULE_ID, 'REC');
      sheet.appendRow([ruleId, user.userId, walletId, type, categoryId, amount, interval, nextRunDate, 'TRUE', note]);
      writeAuditLog(user.userId, 'RecurringRules', ruleId, 'CREATE_RECURRING', null, { amount: amount, interval: interval });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, ruleId: ruleId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit Recurring Rule yang sudah ada.
 */
function apiUpdateRecurringRule(token, payload) {
  try {
    var user = requireAuth(token);
    var ruleId = String((payload && payload.ruleId) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var type = String((payload && payload.type) || 'EXPENSE').trim().toUpperCase();
    var categoryId = String((payload && payload.categoryId) || '').trim();
    var amount = parseNumericSafe(payload && payload.amount);
    var interval = String((payload && payload.interval) || 'MONTHLY').trim().toUpperCase();
    var nextRunDate = String((payload && payload.nextRunDate) || '').trim();
    var note = String((payload && payload.note) || '').trim();
    var isActive = (payload && payload.isActive === false) ? 'FALSE' : 'TRUE';

    if (!ruleId || !walletId || !categoryId || amount <= 0 || !/^\d{4}-\d{2}-\d{2}$/.test(nextRunDate)) {
      return { success: false, error: 'Data transaksi rutin tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('RecurringRules');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Aturan rutin tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_RECURRING.RULE_ID] === ruleId) {
          if (rows[i][COL_RECURRING.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          sheet.getRange(rowNum, COL_RECURRING.WALLET_ID + 1).setValue(walletId);
          sheet.getRange(rowNum, COL_RECURRING.TYPE + 1).setValue(type);
          sheet.getRange(rowNum, COL_RECURRING.CATEGORY_ID + 1).setValue(categoryId);
          sheet.getRange(rowNum, COL_RECURRING.AMOUNT + 1).setValue(amount);
          sheet.getRange(rowNum, COL_RECURRING.INTERVAL + 1).setValue(interval);
          sheet.getRange(rowNum, COL_RECURRING.NEXT_RUN_DATE + 1).setValue(nextRunDate);
          sheet.getRange(rowNum, COL_RECURRING.IS_ACTIVE + 1).setValue(isActive);
          sheet.getRange(rowNum, COL_RECURRING.NOTE + 1).setValue(note);
          writeAuditLog(user.userId, 'RecurringRules', ruleId, 'EDIT_RECURRING', null, { amount: amount, interval: interval });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Aturan rutin tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menghapus Recurring Rule.
 */
function apiDeleteRecurringRule(token, ruleId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(ruleId || '').trim();
    if (!cleanId) return { success: false, error: 'ruleId tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('RecurringRules');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Aturan rutin tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_RECURRING.RULE_ID] === cleanId) {
          if (rows[i][COL_RECURRING.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          sheet.deleteRow(i + 2);
          writeAuditLog(user.userId, 'RecurringRules', cleanId, 'DELETE_RECURRING', null, null);
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Aturan rutin tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menjalankan cek pengingat & recurring untuk user saat ini.
 */
function apiRunRemindersNow(token) {
  try {
    var user = requireAuth(token);
    var res = runDailyRecurringAndReminders(user.userId);
    invalidateUserCache(user.userId);
    return res;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Generate / Rotate API Key n8n-Telegram di Script Properties.
 */
function apiGenerateN8nApiKey(token) {
  try {
    var user = requireAuth(token);
    var newKey = 'yw_' + Utilities.getUuid().replace(/-/g, '');
    PropertiesService.getScriptProperties().setProperty('N8N_API_KEY', newKey);
    writeAuditLog(user.userId, 'ScriptProperties', 'N8N_API_KEY', 'ROTATE_API_KEY', null, { rotatedBy: user.userId });
    SpreadsheetApp.flush();
    invalidateUserCache(user.userId);
    return { success: true, apiKey: newKey };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Export transaksi ke format CSV (siap buka di Microsoft Excel).
 */
function apiExportTransactionsCsv(token, monthKey) {
  try {
    var user = requireAuth(token);
    var res = apiGetTransactions(token, { monthKey: monthKey || '', limit: 100, offset: 0 });
    if (!res.success) return res;

    var lines = ['trxId,trxDate,type,walletName,toWalletName,categoryName,amount,currency,note'];
    var list = res.transactions || [];
    for (var i = 0; i < list.length; i++) {
      var t = list[i];
      var cols = [
        t.trxId, t.trxDate, t.type, t.walletName, t.toWalletName, t.categoryName, t.amount, t.currency, t.note
      ].map(function(v) {
        return '"' + String(v || '').replace(/"/g, '""') + '"';
      });
      lines.push(cols.join(','));
    }

    return {
      success: true,
      filename: 'YOURWALLET_' + (monthKey || 'ALL') + '.csv',
      csvContent: '\uFEFF' + lines.join('\r\n')
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Import transaksi dari baris CSV/Excel secara aman (update saldo & AuditLogs).
 */
function apiImportTransactionsBatch(token, rows) {
  try {
    var user = requireAuth(token);
    if (!Array.isArray(rows) || rows.length === 0) {
      return { success: false, error: 'Tidak ada baris data untuk diimpor.' };
    }

    var walletData = getUserWalletsInternal(user.userId, false);
    var walletByName = {};
    for (var w = 0; w < walletData.wallets.length; w++) {
      walletByName[walletData.wallets[w].walletName.toLowerCase()] = walletData.wallets[w].walletId;
    }

    var categories = ensureUserCategories(user.userId);
    var catByName = {};
    for (var c = 0; c < categories.length; c++) {
      catByName[categories[c].name.toLowerCase()] = categories[c].categoryId;
    }

    var imported = 0;
    var failed = 0;
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var wId = row.walletId || walletByName[String(row.walletName || '').trim().toLowerCase()];
      var cId = row.categoryId || catByName[String(row.categoryName || '').trim().toLowerCase()] || (categories[0] ? categories[0].categoryId : '');
      if (!wId) { failed++; continue; }

      var r = createTransactionInternal(user, {
        type: String(row.type || 'EXPENSE').trim().toUpperCase(),
        walletId: wId,
        toWalletId: row.toWalletId || walletByName[String(row.toWalletName || '').trim().toLowerCase()] || '',
        categoryId: cId,
        amount: parseNumericSafe(row.amount),
        trxDate: String(row.trxDate || '').trim(),
        note: String(row.note || 'Import Excel/CSV').trim()
      });
      if (r.success) imported++;
      else failed++;
    }

    return { success: true, imported: imported, failed: failed };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

