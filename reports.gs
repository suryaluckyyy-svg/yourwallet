/**
 * reports.gs — YOURWALLET Phase 6: Reports, Analytics, Monthly Snapshots, Financial Calendar & Goals Tracker
 * Seluruh data dihitung aktual dari database dengan Server-Side RLS & AuditLogs.
 */

var COL_GOALS = {
  GOAL_ID: 0,
  USER_ID: 1,
  TITLE: 2,
  TARGET_AMOUNT: 3,
  CURRENT_AMOUNT: 4,
  DEADLINE: 5,
  PRIORITY: 6,
  STATUS: 7
};

var COL_SNAPSHOTS = {
  SNAPSHOT_ID: 0,
  USER_ID: 1,
  MONTH_KEY: 2,
  TOTAL_INCOME: 3,
  TOTAL_EXPENSE: 4,
  NET_CASHFLOW: 5,
  TOTAL_NET_WORTH: 6,
  CREATED_AT: 7
};

/**
 * Helper: Mengembalikan daftar N bulan terakhir dalam format yyyy-MM.
 */
function getLastNMonthsKeys(baseMonthKey, n) {
  var parts = String(baseMonthKey).split('-');
  var year = parseInt(parts[0], 10);
  var month = parseInt(parts[1], 10) - 1;
  var keys = [];
  for (var i = n - 1; i >= 0; i--) {
    var d = new Date(year, month - i, 1);
    keys.push(Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM'));
  }
  return keys;
}

/**
 * Endpoint: Mengambil Laporan Bulanan, Tren 6 Bulan, Financial Calendar, Monthly Snapshots, & Goals.
 */
function apiGetReportsAndCalendar(token, monthKey) {
  try {
    var user = requireAuth(token);
    var targetMonth = (monthKey && /^\d{4}-\d{2}$/.test(String(monthKey)))
      ? String(monthKey)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');

    var cachedRep = getCachedUserPayload(user.userId, 'rep_' + targetMonth);
    if (cachedRep) return cachedRep;

    var trendKeys = getLastNMonthsKeys(targetMonth, 6);
    var trendMap = {};
    for (var t = 0; t < trendKeys.length; t++) {
      trendMap[trendKeys[t]] = { monthKey: trendKeys[t], income: 0, expense: 0 };
    }

    var dailyCalendar = {};
    var trxSheet = getOrCreateSheet('Transactions');
    if (trxSheet.getLastRow() > 1) {
      var tRows = trxSheet.getRange(2, 1, trxSheet.getLastRow() - 1, 14).getDisplayValues();
      for (var i = 0; i < tRows.length; i++) {
        var r = tRows[i];
        if (r[COL_TRX.USER_ID] !== user.userId) continue;
        if (String(r[COL_TRX.IS_DELETED]).toUpperCase() === 'TRUE') continue;

        var trxType = r[COL_TRX.TYPE];
        if (trxType !== 'INCOME' && trxType !== 'EXPENSE') continue;

        var trxDate = String(r[COL_TRX.TRX_DATE] || '');
        var mKey = trxDate.substring(0, 7);
        var baseAmt = parseNumericSafe(r[COL_TRX.BASE_AMOUNT]);

        if (trendMap[mKey]) {
          if (trxType === 'INCOME') trendMap[mKey].income += baseAmt;
          else trendMap[mKey].expense += baseAmt;
        }

        if (mKey === targetMonth && trxDate.length === 10) {
          if (!dailyCalendar[trxDate]) {
            dailyCalendar[trxDate] = { date: trxDate, income: 0, expense: 0, bills: [] };
          }
          if (trxType === 'INCOME') dailyCalendar[trxDate].income += baseAmt;
          else dailyCalendar[trxDate].expense += baseAmt;
        }
      }
    }

    // Tambahkan tagihan jatuh tempo pada bulan target ke Financial Calendar
    var billSheet = getOrCreateSheet('Bills');
    if (billSheet.getLastRow() > 1) {
      var bRows = billSheet.getRange(2, 1, billSheet.getLastRow() - 1, 11).getDisplayValues();
      for (var b = 0; b < bRows.length; b++) {
        var br = bRows[b];
        if (br[COL_BILLS.USER_ID] !== user.userId) continue;
        var due = String(br[COL_BILLS.DUE_DATE] || '');
        if (due.substring(0, 7) === targetMonth) {
          if (!dailyCalendar[due]) {
            dailyCalendar[due] = { date: due, income: 0, expense: 0, bills: [] };
          }
          dailyCalendar[due].bills.push({
            title: br[COL_BILLS.TITLE],
            amount: parseNumericSafe(br[COL_BILLS.AMOUNT]),
            status: br[COL_BILLS.STATUS]
          });
        }
      }
    }

    var trendList = [];
    for (var k = 0; k < trendKeys.length; k++) {
      var item = trendMap[trendKeys[k]];
      item.net = item.income - item.expense;
      trendList.push(item);
    }

    // Snapshots
    var snapshots = [];
    var snapSheet = getOrCreateSheet('MonthlySnapshots');
    if (snapSheet.getLastRow() > 1) {
      var sRows = snapSheet.getRange(2, 1, snapSheet.getLastRow() - 1, 8).getDisplayValues();
      for (var s = 0; s < sRows.length; s++) {
        if (sRows[s][COL_SNAPSHOTS.USER_ID] !== user.userId) continue;
        snapshots.push({
          snapshotId: sRows[s][COL_SNAPSHOTS.SNAPSHOT_ID],
          monthKey: sRows[s][COL_SNAPSHOTS.MONTH_KEY],
          totalIncome: parseNumericSafe(sRows[s][COL_SNAPSHOTS.TOTAL_INCOME]),
          totalExpense: parseNumericSafe(sRows[s][COL_SNAPSHOTS.TOTAL_EXPENSE]),
          netCashflow: parseNumericSafe(sRows[s][COL_SNAPSHOTS.NET_CASHFLOW]),
          totalNetWorth: parseNumericSafe(sRows[s][COL_SNAPSHOTS.TOTAL_NET_WORTH]),
          createdAt: sRows[s][COL_SNAPSHOTS.CREATED_AT]
        });
      }
      snapshots.sort(function(a, b) { return a.monthKey < b.monthKey ? 1 : -1; });
    }

    // Goals
    var goals = [];
    var goalSheet = getOrCreateSheet('Goals');
    if (goalSheet.getLastRow() > 1) {
      var gRows = goalSheet.getRange(2, 1, goalSheet.getLastRow() - 1, 8).getDisplayValues();
      for (var g = 0; g < gRows.length; g++) {
        if (gRows[g][COL_GOALS.USER_ID] !== user.userId) continue;
        var tAmt = parseNumericSafe(gRows[g][COL_GOALS.TARGET_AMOUNT]);
        var cAmt = parseNumericSafe(gRows[g][COL_GOALS.CURRENT_AMOUNT]);
        goals.push({
          goalId: gRows[g][COL_GOALS.GOAL_ID],
          title: gRows[g][COL_GOALS.TITLE],
          targetAmount: tAmt,
          currentAmount: cAmt,
          percentage: tAmt > 0 ? Math.round((cAmt / tAmt) * 100) : 0,
          deadline: gRows[g][COL_GOALS.DEADLINE],
          priority: gRows[g][COL_GOALS.PRIORITY],
          status: gRows[g][COL_GOALS.STATUS]
        });
      }
    }

    var currentSummary = trendMap[targetMonth] || { income: 0, expense: 0 };
    var walletData = getUserWalletsInternal(user.userId, false);
    var wealthAdj = getWealthAdjustmentInternal(user.userId);
    var netWorth = walletData.totalBaseBalance + wealthAdj.totalInvestments - wealthAdj.totalPayableRemaining;

    var repRes = {
      success: true,
      baseCurrency: user.baseCurrency,
      monthKey: targetMonth,
      monthSummary: {
        income: currentSummary.income,
        expense: currentSummary.expense,
        netCashflow: currentSummary.income - currentSummary.expense,
        netWorth: netWorth
      },
      trend6Months: trendList,
      dailyCalendar: dailyCalendar,
      snapshots: snapshots,
      goals: goals
    };
    setCachedUserPayload(user.userId, 'rep_' + targetMonth, repRes, 180);
    return repRes;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menyimpan arsip Laporan Bulanan (Monthly Snapshot) dari data aktual.
 */
function apiCreateMonthlySnapshot(token, monthKey) {
  try {
    var user = requireAuth(token);
    var targetMonth = (monthKey && /^\d{4}-\d{2}$/.test(String(monthKey)))
      ? String(monthKey)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');

    var cashflow = getMonthlyCashflowSummaryInternal(user.userId, targetMonth);
    var walletData = getUserWalletsInternal(user.userId, false);
    var wealthAdj = getWealthAdjustmentInternal(user.userId);
    var netWorth = walletData.totalBaseBalance + wealthAdj.totalInvestments - wealthAdj.totalPayableRemaining;

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('MonthlySnapshots');
      var snapshotId = generateSequentialId(sheet, COL_SNAPSHOTS.SNAPSHOT_ID, 'SNP');
      var nowStr = getJakartaTimestamp();
      sheet.appendRow([
        snapshotId,
        user.userId,
        targetMonth,
        cashflow.monthlyIncome,
        cashflow.monthlyExpense,
        cashflow.monthlyCashflow,
        netWorth,
        nowStr
      ]);
      writeAuditLog(user.userId, 'MonthlySnapshots', snapshotId, 'CREATE_SNAPSHOT', null, {
        monthKey: targetMonth,
        netCashflow: cashflow.monthlyCashflow,
        netWorth: netWorth
      });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, snapshotId: snapshotId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Membuat Goal finansial baru.
 */
function apiCreateGoal(token, payload) {
  try {
    var user = requireAuth(token);
    var title = String((payload && payload.title) || '').trim();
    var targetAmount = parseNumericSafe(payload && payload.targetAmount);
    var currentAmount = parseNumericSafe(payload && payload.currentAmount);
    var deadline = String((payload && payload.deadline) || '').trim();
    var priority = String((payload && payload.priority) || 'MEDIUM').trim().toUpperCase();

    if (title.length < 2) return { success: false, error: 'Nama target minimal 2 karakter.' };
    if (targetAmount <= 0) return { success: false, error: 'Target nominal harus lebih dari 0.' };

    var status = currentAmount >= targetAmount ? 'ACHIEVED' : 'IN_PROGRESS';
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Goals');
      var goalId = generateSequentialId(sheet, COL_GOALS.GOAL_ID, 'GOL');
      sheet.appendRow([goalId, user.userId, title, targetAmount, currentAmount, deadline, priority, status]);
      writeAuditLog(user.userId, 'Goals', goalId, 'CREATE_GOAL', null, { title: title, targetAmount: targetAmount });
      SpreadsheetApp.flush();
      invalidateUserCache(user.userId);
      return { success: true, goalId: goalId };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Menambah progres dana pada Goal.
 */
function apiUpdateGoalProgress(token, payload) {
  try {
    var user = requireAuth(token);
    var goalId = String((payload && payload.goalId) || '').trim();
    var addAmount = parseNumericSafe(payload && payload.addAmount);
    if (!goalId || addAmount <= 0) return { success: false, error: 'Nominal progres harus lebih dari 0.' };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Goals');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Goal tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_GOALS.GOAL_ID] === goalId) {
          if (rows[i][COL_GOALS.USER_ID] !== user.userId) return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          var prev = parseNumericSafe(rows[i][COL_GOALS.CURRENT_AMOUNT]);
          var target = parseNumericSafe(rows[i][COL_GOALS.TARGET_AMOUNT]);
          var next = prev + addAmount;
          var status = next >= target ? 'ACHIEVED' : 'IN_PROGRESS';
          sheet.getRange(i + 2, COL_GOALS.CURRENT_AMOUNT + 1).setValue(next);
          sheet.getRange(i + 2, COL_GOALS.STATUS + 1).setValue(status);
          writeAuditLog(user.userId, 'Goals', goalId, 'UPDATE_GOAL', { currentAmount: prev }, { currentAmount: next, status: status });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Goal tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Endpoint: Mengedit detail Goal finansial yang sudah ada.
 */
function apiUpdateGoal(token, payload) {
  try {
    var user = requireAuth(token);
    var goalId = String((payload && payload.goalId) || '').trim();
    var title = String((payload && payload.title) || '').trim();
    var targetAmount = parseNumericSafe(payload && payload.targetAmount);
    var currentAmount = parseNumericSafe(payload && payload.currentAmount);
    var deadline = String((payload && payload.deadline) || '').trim();
    var priority = String((payload && payload.priority) || 'MEDIUM').trim().toUpperCase();

    if (!goalId) return { success: false, error: 'goalId wajib diisi.' };
    if (title.length < 2) return { success: false, error: 'Nama target minimal 2 karakter.' };
    if (targetAmount <= 0) return { success: false, error: 'Target nominal harus lebih dari 0.' };
    if (currentAmount < 0) return { success: false, error: 'Dana terkumpul tidak boleh negatif.' };
    if (priority !== 'HIGH' && priority !== 'MEDIUM' && priority !== 'LOW') priority = 'MEDIUM';

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var sheet = getOrCreateSheet('Goals');
      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) return { success: false, error: 'Goal tidak ditemukan.' };
      var rows = sheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (rows[i][COL_GOALS.GOAL_ID] === goalId) {
          if (rows[i][COL_GOALS.USER_ID] !== user.userId) {
            return { success: false, error: 'UNAUTHORIZED: Akses ditolak.' };
          }
          var beforeData = {
            title: rows[i][COL_GOALS.TITLE],
            targetAmount: parseNumericSafe(rows[i][COL_GOALS.TARGET_AMOUNT]),
            currentAmount: parseNumericSafe(rows[i][COL_GOALS.CURRENT_AMOUNT]),
            deadline: rows[i][COL_GOALS.DEADLINE],
            priority: rows[i][COL_GOALS.PRIORITY]
          };
          var status = currentAmount >= targetAmount ? 'ACHIEVED' : 'IN_PROGRESS';
          var rowNum = i + 2;
          sheet.getRange(rowNum, COL_GOALS.TITLE + 1).setValue(title);
          sheet.getRange(rowNum, COL_GOALS.TARGET_AMOUNT + 1).setValue(targetAmount);
          sheet.getRange(rowNum, COL_GOALS.CURRENT_AMOUNT + 1).setValue(currentAmount);
          sheet.getRange(rowNum, COL_GOALS.DEADLINE + 1).setValue(deadline);
          sheet.getRange(rowNum, COL_GOALS.PRIORITY + 1).setValue(priority);
          sheet.getRange(rowNum, COL_GOALS.STATUS + 1).setValue(status);

          writeAuditLog(user.userId, 'Goals', goalId, 'EDIT_GOAL', beforeData, {
            title: title,
            targetAmount: targetAmount,
            currentAmount: currentAmount,
            deadline: deadline,
            priority: priority,
            status: status
          });
          SpreadsheetApp.flush();
          invalidateUserCache(user.userId);
          return { success: true };
        }
      }
      return { success: false, error: 'Goal tidak ditemukan.' };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { success: false, error: err.message };
  }
}

