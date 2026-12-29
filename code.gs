/**
 * code.gs — YOURWALLET Main Controller & API Gateway
 * Menangani doGet (Web App UI), include (modular HTML), dan doPost (n8n-Telegram Webhook).
 */

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('YOURWALLET — Personal Financial Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper untuk menyertakan file HTML modular (css.html, js.html).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Endpoint Phase 4: Mengembalikan data Dashboard aktual (Net Worth, Cashflow, Breakdown Kategori, Wallet, & 5 Transaksi Terakhir).
 * Dilarang mengembalikan angka dummy; seluruh metrik dihitung dari database aktual.
 */
function apiGetDashboardShell(token, monthKey) {
  try {
    var user = requireAuth(token);
    var targetMonth = (monthKey && /^\d{4}-\d{2}$/.test(String(monthKey)))
      ? String(monthKey)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');

    var cachedDash = getCachedUserPayload(user.userId, 'dash_' + targetMonth);
    if (cachedDash) {
      return cachedDash;
    }

    var walletData = getUserWalletsInternal(user.userId, false);
    var categories = ensureUserCategories(user.userId);

    var walletMap = {};
    for (var w = 0; w < walletData.wallets.length; w++) {
      walletMap[walletData.wallets[w].walletId] = walletData.wallets[w];
    }
    var catMap = {};
    for (var c = 0; c < categories.length; c++) {
      catMap[categories[c].categoryId] = categories[c];
    }

    var trxSheet = getOrCreateSheet('Transactions');
    var lastRow = trxSheet.getLastRow();
    var monthlyIncome = 0;
    var monthlyExpense = 0;
    var expenseByCat = {};
    var recentList = [];

    if (lastRow > 1) {
      var rows = trxSheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        var r = rows[i];
        if (r[COL_TRX.USER_ID] !== user.userId) continue;
        if (String(r[COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') continue;

        var trxType = r[COL_TRX.TYPE];
        var trxDate = String(r[COL_TRX.TRX_DATE] || '');
        var baseAmt = parseNumericSafe(r[COL_TRX.BASE_AMOUNT]);

        if (trxDate.substring(0, 7) === targetMonth) {
          if (trxType === 'INCOME') {
            monthlyIncome += baseAmt;
          } else if (trxType === 'EXPENSE') {
            monthlyExpense += baseAmt;
            var catId = r[COL_TRX.CATEGORY_ID];
            expenseByCat[catId] = (expenseByCat[catId] || 0) + baseAmt;
          }
        }

        var wId = r[COL_TRX.WALLET_ID];
        var toWId = r[COL_TRX.TO_WALLET_ID];
        var srcW = walletMap[wId] || { walletName: wId };
        var dstW = toWId ? (walletMap[toWId] || { walletName: toWId }) : null;
        var catObj = catMap[r[COL_TRX.CATEGORY_ID]] || { name: trxType === 'TRANSFER' ? 'Transfer Antar-Wallet' : '-' };

        recentList.push({
          trxId: r[COL_TRX.TRX_ID],
          walletName: srcW.walletName,
          toWalletName: dstW ? dstW.walletName : '',
          type: trxType,
          categoryName: catObj.name,
          amount: parseNumericSafe(r[COL_TRX.AMOUNT]),
          currency: r[COL_TRX.CURRENCY],
          trxDate: trxDate,
          note: String(r[COL_TRX.NOTE] || ''),
          createdAt: r[COL_TRX.CREATED_AT]
        });
      }
    }

    recentList.sort(function(a, b) {
      if (a.trxDate !== b.trxDate) return a.trxDate < b.trxDate ? 1 : -1;
      return a.createdAt < b.createdAt ? 1 : -1;
    });

    var breakdown = [];
    var catKeys = Object.keys(expenseByCat);
    for (var k = 0; k < catKeys.length; k++) {
      var cid = catKeys[k];
      var catInfo = catMap[cid] || { name: 'Lainnya', color: '#64748b' };
      var amt = expenseByCat[cid];
      var pct = monthlyExpense > 0 ? Math.round((amt / monthlyExpense) * 100) : 0;
      breakdown.push({
        categoryId: cid,
        categoryName: catInfo.name,
        color: catInfo.color || '#4f46e5',
        amount: amt,
        percentage: pct
      });
    }
    breakdown.sort(function(a, b) { return b.amount - a.amount; });

    var savingsRate = monthlyIncome > 0
      ? Math.round(((monthlyIncome - monthlyExpense) / monthlyIncome) * 100)
      : 0;
    var wealthAdj = getWealthAdjustmentInternal(user.userId);
    var totalNetWorth = walletData.totalBaseBalance + wealthAdj.totalInvestments - wealthAdj.totalPayableRemaining;

    var dashResult = {
      success: true,
      user: user,
      selectedMonth: targetMonth,
      phaseStatus: {
        currentPhase: 8,
        rlsActive: true,
        databaseConnected: true
      },
      summary: {
        netWorth: totalNetWorth,
        monthlyIncome: monthlyIncome,
        monthlyExpense: monthlyExpense,
        monthlyCashflow: monthlyIncome - monthlyExpense,
        savingsRate: savingsRate,
        walletCount: walletData.activeCount
      },
      wallets: walletData.wallets,
      expenseBreakdown: breakdown,
      recentTransactions: recentList.slice(0, 5)
    };
    setCachedUserPayload(user.userId, 'dash_' + targetMonth, dashResult, 180);
    return dashResult;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint Webhook untuk Integrasi Eksternal (n8n + Telegram).
 * Membutuhkan apiKey yang cocok dengan Script Properties 'N8N_API_KEY'.
 * Mendukung action: 'addTransaction', 'getSummary', 'getDueReminders'.
 */
function doPost(e) {
  try {
    var rawBody = e && e.postData ? e.postData.contents : '{}';
    var payload = JSON.parse(rawBody);

    // Bridge RPC aman untuk Frontend Vercel (memanggil fungsi Web App yang ter-whitelist)
    if (payload && payload.rpcFunction) {
      var fnName = String(payload.rpcFunction);
      var allowedRpc = {
        registerUser: registerUser,
        loginUser: loginUser,
        logoutUser: logoutUser,
        apiGetDashboardShell: apiGetDashboardShell,
        apiGetWallets: apiGetWallets,
        apiCreateWallet: apiCreateWallet,
        apiUpdateWallet: apiUpdateWallet,
        apiToggleArchiveWallet: apiToggleArchiveWallet,
        apiGetTransactions: apiGetTransactions,
        apiCreateTransaction: apiCreateTransaction,
        apiDeleteTransaction: apiDeleteTransaction,
        apiGetCategories: apiGetCategories,
        apiCreateCategory: apiCreateCategory,
        apiUpdateCategory: apiUpdateCategory,
        apiDeleteCategory: apiDeleteCategory,
        apiGetPlanningData: apiGetPlanningData,
        apiSaveBudget: apiSaveBudget,
        apiDeleteBudget: apiDeleteBudget,
        apiCreateBill: apiCreateBill,
        apiUpdateBill: apiUpdateBill,
        apiPayBill: apiPayBill,
        apiToggleBillCheck: apiToggleBillCheck,
        apiDeleteBill: apiDeleteBill,
        apiGetWealthData: apiGetWealthData,
        apiCreateDebt: apiCreateDebt,
        apiUpdateDebt: apiUpdateDebt,
        apiPayDebt: apiPayDebt,
        apiCreateSaving: apiCreateSaving,
        apiUpdateSaving: apiUpdateSaving,
        apiDepositSaving: apiDepositSaving,
        apiCreateInvestment: apiCreateInvestment,
        apiUpdateInvestment: apiUpdateInvestment,
        apiUpdateInvestmentValue: apiUpdateInvestmentValue,
        apiGetReportsAndCalendar: apiGetReportsAndCalendar,
        apiCreateMonthlySnapshot: apiCreateMonthlySnapshot,
        apiCreateGoal: apiCreateGoal,
        apiUpdateGoalProgress: apiUpdateGoalProgress,
        apiUpdateGoal: apiUpdateGoal,
        apiGetIntegrationsAndInsights: apiGetIntegrationsAndInsights,
        apiCreateRecurringRule: apiCreateRecurringRule,
        apiUpdateRecurringRule: apiUpdateRecurringRule,
        apiDeleteRecurringRule: apiDeleteRecurringRule,
        apiRunRemindersNow: apiRunRemindersNow,
        apiGenerateN8nApiKey: apiGenerateN8nApiKey,
        apiExportTransactionsCsv: apiExportTransactionsCsv,
        apiImportTransactionsBatch: apiImportTransactionsBatch
      };
      if (!allowedRpc[fnName]) {
        return ContentService
          .createTextOutput(JSON.stringify({ success: false, error: 'RPC Function tidak diizinkan.' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      var args = Array.isArray(payload.rpcArgs) ? payload.rpcArgs : [];
      var rpcResult = allowedRpc[fnName].apply(null, args);
      return ContentService
        .createTextOutput(JSON.stringify(rpcResult))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var expectedKey = PropertiesService.getScriptProperties().getProperty('N8N_API_KEY');

    if (!expectedKey || payload.apiKey !== expectedKey) {
      return ContentService
        .createTextOutput(JSON.stringify({ success: false, error: 'Unauthorized API Key' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var action = String(payload.action || '').trim();
    var user = findUserByIdOrEmailInternal(payload.userEmail || payload.userId);
    if (!user) {
      return ContentService
        .createTextOutput(JSON.stringify({ success: false, error: 'User tidak ditemukan atau tidak aktif.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var result;
    if (action === 'addTransaction') {
      var walletId = String(payload.walletId || '').trim();
      if (!walletId && payload.walletName) {
        var wData = getUserWalletsInternal(user.userId, false);
        var targetName = String(payload.walletName).trim().toLowerCase();
        for (var i = 0; i < wData.wallets.length; i++) {
          if (wData.wallets[i].walletName.toLowerCase() === targetName) {
            walletId = wData.wallets[i].walletId;
            break;
          }
        }
      }
      var catId = String(payload.categoryId || '').trim();
      if (!catId) {
        var cats = ensureUserCategories(user.userId);
        var reqType = String(payload.type || 'EXPENSE').trim().toUpperCase();
        var catName = String(payload.categoryName || '').trim().toLowerCase();
        for (var c = 0; c < cats.length; c++) {
          if (catName && cats[c].name.toLowerCase() === catName) { catId = cats[c].categoryId; break; }
          if (!catId && cats[c].type === reqType) { catId = cats[c].categoryId; }
        }
      }
      result = createTransactionInternal(user, {
        type: payload.type || 'EXPENSE',
        walletId: walletId,
        toWalletId: payload.toWalletId || '',
        categoryId: catId,
        amount: payload.amount,
        trxDate: payload.trxDate || '',
        note: payload.note || '[Telegram via n8n]',
        referenceNo: payload.referenceNo || 'N8N-TG'
      });
    } else if (action === 'getSummary') {
      var mKey = payload.monthKey || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
      var walletsInfo = getUserWalletsInternal(user.userId, false);
      var cashflowInfo = getMonthlyCashflowSummaryInternal(user.userId, mKey);
      var wealthAdj = getWealthAdjustmentInternal(user.userId);
      result = {
        success: true,
        monthKey: mKey,
        netWorth: walletsInfo.totalBaseBalance + wealthAdj.totalInvestments - wealthAdj.totalPayableRemaining,
        monthlyIncome: cashflowInfo.monthlyIncome,
        monthlyExpense: cashflowInfo.monthlyExpense,
        wallets: walletsInfo.wallets
      };
    } else if (action === 'getDueReminders') {
      var days = parseInt(payload.withinDays, 10) || 3;
      result = {
        success: true,
        dueBills: getDueBillsInternal(user.userId, days)
      };
    } else {
      result = { success: false, error: 'Action tidak dikenal: ' + action };
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

