/**
 * planning.gs — YOURWALLET Phase 5: Budget Planner, Bills, Debt, Savings, & Investments
 * Terintegrasi langsung dengan Transactions & Wallets (LockService + AuditLogs + RLS).
 */

var COL_BUDGETS = {
  BUDGET_ID: 0,
  USER_ID: 1,
  CATEGORY_ID: 2,
  MONTH_KEY: 3,
  LIMIT_AMOUNT: 4,
  CREATED_AT: 5
};

var COL_BILLS = {
  BILL_ID: 0,
  USER_ID: 1,
  TITLE: 2,
  WALLET_ID: 3,
  CATEGORY_ID: 4,
  AMOUNT: 5,
  DUE_DATE: 6,
  FREQUENCY: 7,
  STATUS: 8,
  LAST_PAID_AT: 9,
  REMIND_DAYS_BEFORE: 10
};

var COL_DEBTS = {
  DEBT_ID: 0,
  USER_ID: 1,
  PERSON_NAME: 2,
  DEBT_TYPE: 3,
  TOTAL_AMOUNT: 4,
  PAID_AMOUNT: 5,
  DUE_DATE: 6,
  WALLET_ID: 7,
  STATUS: 8,
  NOTE: 9
};

var COL_SAVINGS = {
  SAVING_ID: 0,
  USER_ID: 1,
  TITLE: 2,
  WALLET_ID: 3,
  TARGET_AMOUNT: 4,
  CURRENT_AMOUNT: 5,
  TARGET_DATE: 6,
  STATUS: 7
};

var COL_INVEST = {
  INVEST_ID: 0,
  USER_ID: 1,
  ASSET_NAME: 2,
  ASSET_TYPE: 3,
  WALLET_ID: 4,
  INVESTED_AMOUNT: 5,
  CURRENT_VALUE: 6,
  CURRENCY: 7,
  UPDATED_AT: 8
};

/**
 * Helper internal: Ringkasan nilai Investasi & Utang Payable aktif untuk Net Worth.
 */
function getWealthAdjustmentInternal(userId) {
  var totalInvestments = 0;
  var totalPayableRemaining = 0;

  var invSheet = getOrCreateSheet('Investments');
  if (invSheet.getLastRow() > 1) {
    var invRows = invSheet.getRange(2, 1, invSheet.getLastRow() - 1, 9).getDisplayValues();
    for (var i = 0; i < invRows.length; i++) {
      if (invRows[i][COL_INVEST.USER_ID] === userId) {
        totalInvestments += parseNumericSafe(invRows[i][COL_INVEST.CURRENT_VALUE]);
      }
    }
  }

  var debtSheet = getOrCreateSheet('Debts');
  if (debtSheet.getLastRow() > 1) {
    var dRows = debtSheet.getRange(2, 1, debtSheet.getLastRow() - 1, 10).getDisplayValues();
    for (var j = 0; j < dRows.length; j++) {
      if (dRows[j][COL_DEBTS.USER_ID] !== userId) continue;
      if (dRows[j][COL_DEBTS.DEBT_TYPE] === 'PAYABLE' && dRows[j][COL_DEBTS.STATUS] !== 'PAID') {
        var rem = parseNumericSafe(dRows[j][COL_DEBTS.TOTAL_AMOUNT]) - parseNumericSafe(dRows[j][COL_DEBTS.PAID_AMOUNT]);
        if (rem > 0) totalPayableRemaining += rem;
      }
    }
  }

  return {
    totalInvestments: totalInvestments,
    totalPayableRemaining: totalPayableRemaining
  };
}

/**
 * Endpoint: Mengambil data Budget Planner & Bills untuk bulan tertentu.
 */
function apiGetPlanningData(token, monthKey) {
  try {
    var user = requireAuth(token);
    var targetMonth = (monthKey && /^\d{4}-\d{2}$/.test(String(monthKey)))
      ? String(monthKey)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');

    var cachedPlan = getCachedUserPayload(user.userId, 'plan_' + targetMonth);
    if (cachedPlan) return cachedPlan;

    var walletData = getUserWalletsInternal(user.userId, false);
    var categories = ensureUserCategories(user.userId);
    var catMap = {};
    for (var c = 0; c < categories.length; c++) {
      catMap[categories[c].categoryId] = categories[c];
    }

    // Hitung pengeluaran aktual per kategori pada targetMonth
    var spentByCat = {};
    var trxSheet = getOrCreateSheet('Transactions');
    if (trxSheet.getLastRow() > 1) {
      var tRows = trxSheet.getRange(2, 1, trxSheet.getLastRow() - 1, 14).getDisplayValues();
      for (var t = 0; t < tRows.length; t++) {
        var tr = tRows[t];
        if (tr[COL_TRX.USER_ID] !== user.userId) continue;
        if (String(tr[COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') continue;
        if (tr[COL_TRX.TYPE] !== 'EXPENSE') continue;
        if (String(tr[COL_TRX.TRX_DATE] || '').substring(0, 7) !== targetMonth) continue;
        var cid = tr[COL_TRX.CATEGORY_ID];
        spentByCat[cid] = (spentByCat[cid] || 0) + parseNumericSafe(tr[COL_TRX.BASE_AMOUNT]);
      }
    }

    var budgets = [];
    var bSheet = getOrCreateSheet('Budgets');
    if (bSheet.getLastRow() > 1) {
      var bRows = bSheet.getRange(2, 1, bSheet.getLastRow() - 1, 6).getDisplayValues();
      for (var b = 0; b < bRows.length; b++) {
        var br = bRows[b];
        if (br[COL_BUDGETS.USER_ID] !== user.userId) continue;
        if (br[COL_BUDGETS.MONTH_KEY] !== targetMonth) continue;
        var bCatId = br[COL_BUDGETS.CATEGORY_ID];
        var limitAmt = parseNumericSafe(br[COL_BUDGETS.LIMIT_AMOUNT]);
        var spentAmt = spentByCat[bCatId] || 0;
        var catObj = catMap[bCatId] || { name: 'Kategori', color: '#4f46e5' };
        budgets.push({
          budgetId: br[COL_BUDGETS.BUDGET_ID],
          categoryId: bCatId,
          categoryName: catObj.name,
          color: catObj.color,
          monthKey: targetMonth,
          limitAmount: limitAmt,
          spentAmount: spentAmt,
          percentage: limitAmt > 0 ? Math.round((spentAmt / limitAmt) * 100) : 0
        });
      }
    }

    var bills = [];
    var billSheet = getOrCreateSheet('Bills');
    if (billSheet.getLastRow() > 1) {
      var blRows = billSheet.getRange(2, 1, billSheet.getLastRow() - 1, 11).getDisplayValues();
      for (var i = 0; i < blRows.length; i++) {
        var bl = blRows[i];
        if (bl[COL_BILLS.USER_ID] !== user.userId) continue;
        bills.push({
          billId: bl[COL_BILLS.BILL_ID],
          title: bl[COL_BILLS.TITLE],
          walletId: bl[COL_BILLS.WALLET_ID],
          categoryId: bl[COL_BILLS.CATEGORY_ID],
          amount: parseNumericSafe(bl[COL_BILLS.AMOUNT]),
          dueDate: bl[COL_BILLS.DUE_DATE],
          frequency: bl[COL_BILLS.FREQUENCY],
          status: bl[COL_BILLS.STATUS],
          lastPaidAt: bl[COL_BILLS.LAST_PAID_AT],
          remindDaysBefore: parseInt(bl[COL_BILLS.REMIND_DAYS_BEFORE], 10) || 3
        });
      }
    }

    var planRes = {
      success: true,
      baseCurrency: user.baseCurrency,
      monthKey: targetMonth,
      budgets: budgets,
      bills: bills,
      wallets: walletData.wallets,
      categories: categories.filter(function(item) { return item.type === 'EXPENSE'; })
    };
    setCachedUserPayload(user.userId, 'plan_' + targetMonth, planRes, 180);
    return planRes;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menyimpan atau memperbarui Budget kategori pada bulan tertentu.
 */
function apiSaveBudget(token, payload) {
  try {
    var user = requireAuth(token);
    var categoryId = String((payload && payload.categoryId) || '').trim();
    var monthKey = String((payload && payload.monthKey) || '').trim();
    var limitAmount = parseNumericSafe(payload && payload.limitAmount);

    if (!categoryId) return { success: false, error: 'Kategori wajib dipilih.' };
    if (!/^\d{4}-\d{2}$/.test(monthKey)) return { success: false, error: 'Format bulan tidak valid.' };
    if (limitAmount <= 0) return { success: false, error: 'Batas anggaran harus lebih dari 0.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Budgets');
      var lastRow = sheet.getLastRow();
      var foundRow = -1;
      var existingId = '';

      if (lastRow > 1) {
        var rows = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
        for (var i = 0; i < rows.length; i++) {
          if (rows[i][COL_BUDGETS.USER_ID] === user.userId &&
              rows[i][COL_BUDGETS.CATEGORY_ID] === categoryId &&
              rows[i][COL_BUDGETS.MONTH_KEY] === monthKey) {
            foundRow = i + 2;
            existingId = rows[i][COL_BUDGETS.BUDGET_ID];
            break;
          }
        }
      }

      if (foundRow !== -1) {
        sheet.getRange(foundRow, COL_BUDGETS.LIMIT_AMOUNT + 1).setValue(limitAmount);
        writeAuditLog(user.userId, 'Budgets', existingId, 'UPDATE_BUDGET', null, { limitAmount: limitAmount });
      } else {
        var budgetId = generateSequentialId(sheet, COL_BUDGETS.BUDGET_ID, 'BDG');
        sheet.appendRow([budgetId, user.userId, categoryId, monthKey, limitAmount, getJakartaTimestamp()]);
        writeAuditLog(user.userId, 'Budgets', budgetId, 'CREATE_BUDGET', null, { categoryId: categoryId, monthKey: monthKey, limitAmount: limitAmount });
      }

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
 * Endpoint: Membuat tagihan (Bill) baru.
 */
function apiCreateBill(token, payload) {
  try {
    var user = requireAuth(token);
    var title = String((payload && payload.title) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var categoryId = String((payload && payload.categoryId) || '').trim();
    var amount = parseNumericSafe(payload && payload.amount);
    var dueDate = String((payload && payload.dueDate) || '').trim();
    var frequency = String((payload && payload.frequency) || 'MONTHLY').trim().toUpperCase();
    var remindDays = parseInt(payload && payload.remindDaysBefore, 10);
    if (isNaN(remindDays) || remindDays < 0) remindDays = 3;

    if (title.length < 2) return { success: false, error: 'Nama tagihan minimal 2 karakter.' };
    if (amount <= 0) return { success: false, error: 'Nominal tagihan harus lebih dari 0.' };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dueDate)) return { success: false, error: 'Tanggal jatuh tempo tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Bills');
      var billId = generateSequentialId(sheet, COL_BILLS.BILL_ID, 'BIL');
      sheet.appendRow([
        billId, user.userId, title, walletId, categoryId, amount, dueDate, frequency, 'UNPAID', '', remindDays
      ]);
      writeAuditLog(user.userId, 'Bills', billId, 'CREATE_BILL', null, { title: title, amount: amount, dueDate: dueDate });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, billId: billId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membayar tagihan -> mencatat EXPENSE di Transactions & memotong saldo wallet.
 */
function apiPayBill(token, billId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(billId || '').trim();
    var billSheet = getOrCreateSheet('Bills');
    var lastRow = billSheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'Tagihan tidak ditemukan.' };

    var rows = billSheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
    var targetRow = -1;
    var billRow = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][COL_BILLS.BILL_ID] === cleanId) {
        if (rows[i][COL_BILLS.USER_ID] !== user.userId) {
          return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
        }
        targetRow = i + 2;
        billRow = rows[i];
        break;
      }
    }
    if (targetRow === -1) return { success: false, error: 'Tagihan tidak ditemukan.' };
    if (!billRow[COL_BILLS.WALLET_ID]) {
      return { success: false, error: 'Tagihan ini tidak terhubung ke Wallet. Gunakan kotak contreng untuk menandai lunas.' };
    }

    var catId = billRow[COL_BILLS.CATEGORY_ID];
    if (!catId) {
      var cats = ensureUserCategories(user.userId);
      for (var c = 0; c < cats.length; c++) {
        if (cats[c].type === 'EXPENSE') { catId = cats[c].categoryId; break; }
      }
    }

    var todayStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    var trxRes = createTransactionInternal(user, {
      type: 'EXPENSE',
      walletId: billRow[COL_BILLS.WALLET_ID],
      categoryId: catId,
      amount: parseNumericSafe(billRow[COL_BILLS.AMOUNT]),
      trxDate: todayStr,
      note: 'Bayar Tagihan: ' + billRow[COL_BILLS.TITLE],
      referenceNo: cleanId
    });
    if (!trxRes.success) return trxRes;

    var freq = billRow[COL_BILLS.FREQUENCY];
    var nowStr = getJakartaTimestamp();
    if (freq === 'MONTHLY') {
      var parts = String(billRow[COL_BILLS.DUE_DATE]).split('-');
      var dt = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10), parseInt(parts[2], 10));
      var nextDue = Utilities.formatDate(dt, 'Asia/Jakarta', 'yyyy-MM-dd');
      billSheet.getRange(targetRow, COL_BILLS.DUE_DATE + 1).setValue(nextDue);
      billSheet.getRange(targetRow, COL_BILLS.STATUS + 1).setValue('UNPAID');
    } else {
      billSheet.getRange(targetRow, COL_BILLS.STATUS + 1).setValue('PAID');
    }
    billSheet.getRange(targetRow, COL_BILLS.LAST_PAID_AT + 1).setValue(nowStr);
    writeAuditLog(user.userId, 'Bills', cleanId, 'PAY_BILL', null, { trxId: trxRes.trxId });
    SpreadsheetApp.flush();
    invalidateUserCache(user.userId);

    return { success: true, trxId: trxRes.trxId };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Centang / batal centang status tagihan (PAID <-> UNPAID) secara manual.
 */
function apiToggleBillCheck(token, billId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(billId || '').trim();
    if (!cleanId) return { success: false, error: 'billId tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var billSheet = getOrCreateSheet('Bills');
      var lastRow = billSheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Tagihan tidak ditemukan.' };

      var rows = billSheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_BILLS.BILL_ID] === cleanId) {
          if (rows[i][COL_BILLS.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          }
          var rowNum = i + 2;
          var prevStatus = rows[i][COL_BILLS.STATUS];
          var nextStatus = prevStatus === 'PAID' ? 'UNPAID' : 'PAID';
          var nowStr = getJakartaTimestamp();
          billSheet.getRange(rowNum, COL_BILLS.STATUS + 1).setValue(nextStatus);
          if (nextStatus === 'PAID') {
            billSheet.getRange(rowNum, COL_BILLS.LAST_PAID_AT + 1).setValue(nowStr);
          }
          writeAuditLog(user.userId, 'Bills', cleanId, 'TOGGLE_BILL', { status: prevStatus }, { status: nextStatus });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true, status: nextStatus };
        }
      }
      return { success: false, error: 'Tagihan tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menghapus tagihan dari daftar.
 */
function apiDeleteBill(token, billId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(billId || '').trim();
    if (!cleanId) return { success: false, error: 'billId tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var billSheet = getOrCreateSheet('Bills');
      var lastRow = billSheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Tagihan tidak ditemukan.' };

      var rows = billSheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_BILLS.BILL_ID] === cleanId) {
          if (rows[i][COL_BILLS.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          }
          billSheet.deleteRow(i + 2);
          writeAuditLog(user.userId, 'Bills', cleanId, 'DELETE_BILL', { title: rows[i][COL_BILLS.TITLE] }, null);
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Tagihan tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengambil data Debt, Savings, & Investments milik user.
 */
function apiGetWealthData(token) {
  try {
    var user = requireAuth(token);
    var cachedWealth = getCachedUserPayload(user.userId, 'wealth');
    if (cachedWealth) return cachedWealth;
    var walletData = getUserWalletsInternal(user.userId, false);

    var debts = [];
    var dSheet = getOrCreateSheet('Debts');
    if (dSheet.getLastRow() > 1) {
      var dRows = dSheet.getRange(2, 1, dSheet.getLastRow() - 1, 10).getDisplayValues();
      for (var i = 0; i < dRows.length; i++) {
        if (dRows[i][COL_DEBTS.USER_ID] !== user.userId) continue;
        debts.push({
          debtId: dRows[i][COL_DEBTS.DEBT_ID],
          personName: dRows[i][COL_DEBTS.PERSON_NAME],
          debtType: dRows[i][COL_DEBTS.DEBT_TYPE],
          totalAmount: parseNumericSafe(dRows[i][COL_DEBTS.TOTAL_AMOUNT]),
          paidAmount: parseNumericSafe(dRows[i][COL_DEBTS.PAID_AMOUNT]),
          dueDate: dRows[i][COL_DEBTS.DUE_DATE],
          walletId: dRows[i][COL_DEBTS.WALLET_ID],
          status: dRows[i][COL_DEBTS.STATUS],
          note: dRows[i][COL_DEBTS.NOTE]
        });
      }
    }

    var savings = [];
    var sSheet = getOrCreateSheet('Savings');
    if (sSheet.getLastRow() > 1) {
      var sRows = sSheet.getRange(2, 1, sSheet.getLastRow() - 1, 8).getDisplayValues();
      for (var j = 0; j < sRows.length; j++) {
        if (sRows[j][COL_SAVINGS.USER_ID] !== user.userId) continue;
        savings.push({
          savingId: sRows[j][COL_SAVINGS.SAVING_ID],
          title: sRows[j][COL_SAVINGS.TITLE],
          walletId: sRows[j][COL_SAVINGS.WALLET_ID],
          targetAmount: parseNumericSafe(sRows[j][COL_SAVINGS.TARGET_AMOUNT]),
          currentAmount: parseNumericSafe(sRows[j][COL_SAVINGS.CURRENT_AMOUNT]),
          targetDate: sRows[j][COL_SAVINGS.TARGET_DATE],
          status: sRows[j][COL_SAVINGS.STATUS]
        });
      }
    }

    var investments = [];
    var invSheet = getOrCreateSheet('Investments');
    if (invSheet.getLastRow() > 1) {
      var invRows = invSheet.getRange(2, 1, invSheet.getLastRow() - 1, 9).getDisplayValues();
      for (var k = 0; k < invRows.length; k++) {
        if (invRows[k][COL_INVEST.USER_ID] !== user.userId) continue;
        investments.push({
          investId: invRows[k][COL_INVEST.INVEST_ID],
          assetName: invRows[k][COL_INVEST.ASSET_NAME],
          assetType: invRows[k][COL_INVEST.ASSET_TYPE],
          walletId: invRows[k][COL_INVEST.WALLET_ID],
          investedAmount: parseNumericSafe(invRows[k][COL_INVEST.INVESTED_AMOUNT]),
          currentValue: parseNumericSafe(invRows[k][COL_INVEST.CURRENT_VALUE]),
          currency: invRows[k][COL_INVEST.CURRENCY],
          updatedAt: invRows[k][COL_INVEST.UPDATED_AT]
        });
      }
    }

    var wealthRes = {
      success: true,
      baseCurrency: user.baseCurrency,
      debts: debts,
      savings: savings,
      investments: investments,
      wallets: walletData.wallets
    };
    setCachedUserPayload(user.userId, 'wealth', wealthRes, 180);
    return wealthRes;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membuat catatan Utang / Piutang baru.
 */
function apiCreateDebt(token, payload) {
  try {
    var user = requireAuth(token);
    var personName = String((payload && payload.personName) || '').trim();
    var debtType = String((payload && payload.debtType) || 'PAYABLE').trim().toUpperCase();
    var totalAmount = parseNumericSafe(payload && payload.totalAmount);
    var dueDate = String((payload && payload.dueDate) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var note = String((payload && payload.note) || '').trim();

    if (personName.length < 2) return { success: false, error: 'Nama pihak wajib diisi.' };
    if (debtType !== 'PAYABLE' && debtType !== 'RECEIVABLE') return { success: false, error: 'Tipe harus PAYABLE atau RECEIVABLE.' };
    if (totalAmount <= 0) return { success: false, error: 'Nominal harus lebih dari 0.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Debts');
      var debtId = generateSequentialId(sheet, COL_DEBTS.DEBT_ID, 'DBT');
      sheet.appendRow([debtId, user.userId, personName, debtType, totalAmount, 0, dueDate, walletId, 'OPEN', note]);
      writeAuditLog(user.userId, 'Debts', debtId, 'CREATE_DEBT', null, { personName: personName, debtType: debtType, totalAmount: totalAmount });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, debtId: debtId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mencatat pembayaran Utang (EXPENSE) atau penerimaan Piutang (INCOME) via Wallet.
 */
function apiPayDebt(token, payload) {
  try {
    var user = requireAuth(token);
    var debtId = String((payload && payload.debtId) || '').trim();
    var payAmount = parseNumericSafe(payload && payload.amount);
    var walletId = String((payload && payload.walletId) || '').trim();

    if (!debtId || !walletId || payAmount <= 0) {
      return { success: false, error: 'Data pembayaran utang tidak valid.' };
    }

    var sheet = getOrCreateSheet('Debts');
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'Data utang tidak ditemukan.' };

    var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
    var targetRow = -1;
    var dRow = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][COL_DEBTS.DEBT_ID] === debtId) {
        if (rows[i][COL_DEBTS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
        targetRow = i + 2;
        dRow = rows[i];
        break;
      }
    }
    if (targetRow === -1) return { success: false, error: 'Data utang tidak ditemukan.' };

    var totalAmt = parseNumericSafe(dRow[COL_DEBTS.TOTAL_AMOUNT]);
    var paidAmt = parseNumericSafe(dRow[COL_DEBTS.PAID_AMOUNT]);
    var remaining = totalAmt - paidAmt;
    if (payAmount > remaining) {
      return { success: false, error: 'Nominal bayar melebihi sisa utang (' + remaining + ').' };
    }

    var categories = ensureUserCategories(user.userId);
    var trxType = dRow[COL_DEBTS.DEBT_TYPE] === 'PAYABLE' ? 'EXPENSE' : 'INCOME';
    var fallbackCat = '';
    for (var c = 0; c < categories.length; c++) {
      if (categories[c].type === trxType) {
        fallbackCat = categories[c].categoryId;
        break;
      }
    }

    var todayStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    var trxRes = createTransactionInternal(user, {
      type: trxType,
      walletId: walletId,
      categoryId: fallbackCat,
      amount: payAmount,
      trxDate: todayStr,
      note: (trxType === 'EXPENSE' ? 'Bayar Utang: ' : 'Terima Piutang: ') + dRow[COL_DEBTS.PERSON_NAME],
      referenceNo: debtId
    });
    if (!trxRes.success) return trxRes;

    var nextPaid = paidAmt + payAmount;
    var nextStatus = nextPaid >= totalAmt ? 'PAID' : 'PARTIAL';
    sheet.getRange(targetRow, COL_DEBTS.PAID_AMOUNT + 1).setValue(nextPaid);
    sheet.getRange(targetRow, COL_DEBTS.STATUS + 1).setValue(nextStatus);
    writeAuditLog(user.userId, 'Debts', debtId, 'PAY_DEBT', { paidAmount: paidAmt }, { paidAmount: nextPaid, status: nextStatus });
    SpreadsheetApp.flush();
    invalidateUserCache(user.userId);

    return { success: true };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membuat kantong tabungan (Saving).
 */
function apiCreateSaving(token, payload) {
  try {
    var user = requireAuth(token);
    var title = String((payload && payload.title) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var targetAmount = parseNumericSafe(payload && payload.targetAmount);
    var targetDate = String((payload && payload.targetDate) || '').trim();

    if (title.length < 2) return { success: false, error: 'Nama tabungan minimal 2 karakter.' };
    if (targetAmount <= 0) return { success: false, error: 'Target tabungan harus lebih dari 0.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Savings');
      var savingId = generateSequentialId(sheet, COL_SAVINGS.SAVING_ID, 'SAV');
      sheet.appendRow([savingId, user.userId, title, walletId, targetAmount, 0, targetDate, 'ACTIVE']);
      writeAuditLog(user.userId, 'Savings', savingId, 'CREATE_SAVING', null, { title: title, targetAmount: targetAmount });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, savingId: savingId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menyetor dana ke tabungan (opsional transfer ke wallet tabungan jika berbeda).
 */
function apiDepositSaving(token, payload) {
  try {
    var user = requireAuth(token);
    var savingId = String((payload && payload.savingId) || '').trim();
    var amount = parseNumericSafe(payload && payload.amount);
    var sourceWalletId = String((payload && payload.sourceWalletId) || '').trim();

    if (!savingId || amount <= 0) return { success: false, error: 'Nominal setoran harus lebih dari 0.' };

    var sheet = getOrCreateSheet('Savings');
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'Tabungan tidak ditemukan.' };

    var rows = sheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
    var targetRow = -1;
    var sRow = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][COL_SAVINGS.SAVING_ID] === savingId) {
        if (rows[i][COL_SAVINGS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
        targetRow = i + 2;
        sRow = rows[i];
        break;
      }
    }
    if (targetRow === -1) return { success: false, error: 'Tabungan tidak ditemukan.' };

    var destWalletId = sRow[COL_SAVINGS.WALLET_ID];
    if (sourceWalletId && destWalletId && sourceWalletId !== destWalletId) {
      var trxRes = createTransactionInternal(user, {
        type: 'TRANSFER',
        walletId: sourceWalletId,
        toWalletId: destWalletId,
        amount: amount,
        trxDate: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'),
        note: 'Setor Tabungan: ' + sRow[COL_SAVINGS.TITLE],
        referenceNo: savingId
      });
      if (!trxRes.success) return trxRes;
    }

    var nextAmt = parseNumericSafe(sRow[COL_SAVINGS.CURRENT_AMOUNT]) + amount;
    var targetAmt = parseNumericSafe(sRow[COL_SAVINGS.TARGET_AMOUNT]);
    var nextStatus = nextAmt >= targetAmt ? 'COMPLETED' : 'ACTIVE';
    sheet.getRange(targetRow, COL_SAVINGS.CURRENT_AMOUNT + 1).setValue(nextAmt);
    sheet.getRange(targetRow, COL_SAVINGS.STATUS + 1).setValue(nextStatus);
    writeAuditLog(user.userId, 'Savings', savingId, 'DEPOSIT_SAVING', null, { amount: amount, currentAmount: nextAmt });
    SpreadsheetApp.flush();
    invalidateUserCache(user.userId);

    return { success: true };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menambah aset investasi baru.
 */
function apiCreateInvestment(token, payload) {
  try {
    var user = requireAuth(token);
    var assetName = String((payload && payload.assetName) || '').trim();
    var assetType = String((payload && payload.assetType) || 'STOCK').trim().toUpperCase();
    var walletId = String((payload && payload.walletId) || '').trim();
    var investedAmount = parseNumericSafe(payload && payload.investedAmount);
    var currentValue = parseNumericSafe(payload && payload.currentValue) || investedAmount;
    var currency = String((payload && payload.currency) || user.baseCurrency).trim().toUpperCase();

    if (assetName.length < 2) return { success: false, error: 'Nama aset minimal 2 karakter.' };
    if (investedAmount <= 0) return { success: false, error: 'Nilai investasi harus lebih dari 0.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Investments');
      var investId = generateSequentialId(sheet, COL_INVEST.INVEST_ID, 'INV');
      sheet.appendRow([
        investId, user.userId, assetName, assetType, walletId, investedAmount, currentValue, currency, getJakartaTimestamp()
      ]);
      writeAuditLog(user.userId, 'Investments', investId, 'CREATE_INVESTMENT', null, { assetName: assetName, investedAmount: investedAmount });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, investId: investId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Memperbarui nilai pasar aset investasi terkini.
 */
function apiUpdateInvestmentValue(token, payload) {
  try {
    var user = requireAuth(token);
    var investId = String((payload && payload.investId) || '').trim();
    var currentValue = parseNumericSafe(payload && payload.currentValue);
    if (!investId || currentValue < 0) return { success: false, error: 'Nilai investasi tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Investments');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Aset tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 9).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_INVEST.INVEST_ID] === investId) {
          if (rows[i][COL_INVEST.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var beforeVal = parseNumericSafe(rows[i][COL_INVEST.CURRENT_VALUE]);
          sheet.getRange(i + 2, COL_INVEST.CURRENT_VALUE + 1).setValue(currentValue);
          sheet.getRange(i + 2, COL_INVEST.UPDATED_AT + 1).setValue(getJakartaTimestamp());
          writeAuditLog(user.userId, 'Investments', investId, 'UPDATE_VALUE', { currentValue: beforeVal }, { currentValue: currentValue });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Aset tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menghapus Budget kategori.
 */
function apiDeleteBudget(token, budgetId) {
  try {
    var user = requireAuth(token);
    var cleanId = String(budgetId || '').trim();
    if (!cleanId) return { success: false, error: 'budgetId tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Budgets');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Budget tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_BUDGETS.BUDGET_ID] === cleanId) {
          if (rows[i][COL_BUDGETS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          sheet.deleteRow(i + 2);
          writeAuditLog(user.userId, 'Budgets', cleanId, 'DELETE_BUDGET', { categoryId: rows[i][COL_BUDGETS.CATEGORY_ID] }, null);
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Budget tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit detail Tagihan (Bill).
 */
function apiUpdateBill(token, payload) {
  try {
    var user = requireAuth(token);
    var billId = String((payload && payload.billId) || '').trim();
    var title = String((payload && payload.title) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var categoryId = String((payload && payload.categoryId) || '').trim();
    var amount = parseNumericSafe(payload && payload.amount);
    var dueDate = String((payload && payload.dueDate) || '').trim();
    var frequency = String((payload && payload.frequency) || 'MONTHLY').trim().toUpperCase();

    if (!billId) return { success: false, error: 'billId wajib diisi.' };
    if (title.length < 2) return { success: false, error: 'Nama tagihan minimal 2 karakter.' };
    if (amount <= 0) return { success: false, error: 'Nominal tagihan harus lebih dari 0.' };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dueDate)) return { success: false, error: 'Tanggal jatuh tempo tidak valid.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Bills');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Tagihan tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_BILLS.BILL_ID] === billId) {
          if (rows[i][COL_BILLS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          sheet.getRange(rowNum, COL_BILLS.TITLE + 1).setValue(title);
          sheet.getRange(rowNum, COL_BILLS.WALLET_ID + 1).setValue(walletId);
          sheet.getRange(rowNum, COL_BILLS.CATEGORY_ID + 1).setValue(categoryId);
          sheet.getRange(rowNum, COL_BILLS.AMOUNT + 1).setValue(amount);
          sheet.getRange(rowNum, COL_BILLS.DUE_DATE + 1).setValue(dueDate);
          sheet.getRange(rowNum, COL_BILLS.FREQUENCY + 1).setValue(frequency);
          writeAuditLog(user.userId, 'Bills', billId, 'EDIT_BILL', null, { title: title, amount: amount, dueDate: dueDate });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Tagihan tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit detail Utang / Piutang (Debt).
 */
function apiUpdateDebt(token, payload) {
  try {
    var user = requireAuth(token);
    var debtId = String((payload && payload.debtId) || '').trim();
    var personName = String((payload && payload.personName) || '').trim();
    var debtType = String((payload && payload.debtType) || 'PAYABLE').trim().toUpperCase();
    var totalAmount = parseNumericSafe(payload && payload.totalAmount);
    var dueDate = String((payload && payload.dueDate) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();

    if (!debtId || personName.length < 2 || totalAmount <= 0) {
      return { success: false, error: 'Data utang/piutang tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Debts');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Data tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_DEBTS.DEBT_ID] === debtId) {
          if (rows[i][COL_DEBTS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          var paidAmt = parseNumericSafe(rows[i][COL_DEBTS.PAID_AMOUNT]);
          var status = paidAmt >= totalAmount ? 'PAID' : (paidAmt > 0 ? 'PARTIAL' : 'OPEN');
          sheet.getRange(rowNum, COL_DEBTS.PERSON_NAME + 1).setValue(personName);
          sheet.getRange(rowNum, COL_DEBTS.DEBT_TYPE + 1).setValue(debtType);
          sheet.getRange(rowNum, COL_DEBTS.TOTAL_AMOUNT + 1).setValue(totalAmount);
          sheet.getRange(rowNum, COL_DEBTS.DUE_DATE + 1).setValue(dueDate);
          sheet.getRange(rowNum, COL_DEBTS.WALLET_ID + 1).setValue(walletId);
          sheet.getRange(rowNum, COL_DEBTS.STATUS + 1).setValue(status);
          writeAuditLog(user.userId, 'Debts', debtId, 'EDIT_DEBT', null, { personName: personName, totalAmount: totalAmount });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Data tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit kantong Tabungan (Saving).
 */
function apiUpdateSaving(token, payload) {
  try {
    var user = requireAuth(token);
    var savingId = String((payload && payload.savingId) || '').trim();
    var title = String((payload && payload.title) || '').trim();
    var walletId = String((payload && payload.walletId) || '').trim();
    var targetAmount = parseNumericSafe(payload && payload.targetAmount);
    var targetDate = String((payload && payload.targetDate) || '').trim();

    if (!savingId || title.length < 2 || targetAmount <= 0) {
      return { success: false, error: 'Data tabungan tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Savings');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Tabungan tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_SAVINGS.SAVING_ID] === savingId) {
          if (rows[i][COL_SAVINGS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          var curAmt = parseNumericSafe(rows[i][COL_SAVINGS.CURRENT_AMOUNT]);
          var status = curAmt >= targetAmount ? 'COMPLETED' : 'ACTIVE';
          sheet.getRange(rowNum, COL_SAVINGS.TITLE + 1).setValue(title);
          sheet.getRange(rowNum, COL_SAVINGS.WALLET_ID + 1).setValue(walletId);
          sheet.getRange(rowNum, COL_SAVINGS.TARGET_AMOUNT + 1).setValue(targetAmount);
          sheet.getRange(rowNum, COL_SAVINGS.TARGET_DATE + 1).setValue(targetDate);
          sheet.getRange(rowNum, COL_SAVINGS.STATUS + 1).setValue(status);
          writeAuditLog(user.userId, 'Savings', savingId, 'EDIT_SAVING', null, { title: title, targetAmount: targetAmount });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Tabungan tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit detail aset Investasi.
 */
function apiUpdateInvestment(token, payload) {
  try {
    var user = requireAuth(token);
    var investId = String((payload && payload.investId) || '').trim();
    var assetName = String((payload && payload.assetName) || '').trim();
    var assetType = String((payload && payload.assetType) || 'STOCK').trim().toUpperCase();
    var investedAmount = parseNumericSafe(payload && payload.investedAmount);
    var currentValue = parseNumericSafe(payload && payload.currentValue);

    if (!investId || assetName.length < 2 || investedAmount <= 0 || currentValue < 0) {
      return { success: false, error: 'Data investasi tidak valid.' };
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Investments');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Aset tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 9).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_INVEST.INVEST_ID] === investId) {
          if (rows[i][COL_INVEST.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var rowNum = i + 2;
          sheet.getRange(rowNum, COL_INVEST.ASSET_NAME + 1).setValue(assetName);
          sheet.getRange(rowNum, COL_INVEST.ASSET_TYPE + 1).setValue(assetType);
          sheet.getRange(rowNum, COL_INVEST.INVESTED_AMOUNT + 1).setValue(investedAmount);
          sheet.getRange(rowNum, COL_INVEST.CURRENT_VALUE + 1).setValue(currentValue);
          sheet.getRange(rowNum, COL_INVEST.UPDATED_AT + 1).setValue(getJakartaTimestamp());
          writeAuditLog(user.userId, 'Investments', investId, 'EDIT_INVESTMENT', null, { assetName: assetName, investedAmount: investedAmount, currentValue: currentValue });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Aset tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

