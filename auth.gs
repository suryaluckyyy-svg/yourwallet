/**
 * auth.gs — YOURWALLET Authentication & Server-Side RLS Layer
 * Menggunakan Index-Based Column Mapping, SHA-256 + Salt, LockService, dan Session Token.
 */

var COL_USERS = {
  USER_ID: 0,
  NAME: 1,
  EMAIL: 2,
  PASSWORD_HASH: 3,
  SALT: 4,
  BASE_CURRENCY: 5,
  CREATED_AT: 6,
  STATUS: 7
};

var COL_SESSIONS = {
  TOKEN: 0,
  USER_ID: 1,
  EXPIRES_AT: 2,
  CREATED_AT: 3
};

var COL_AUDIT = {
  LOG_ID: 0,
  USER_ID: 1,
  ENTITY: 2,
  ENTITY_ID: 3,
  ACTION: 4,
  BEFORE_JSON: 5,
  AFTER_JSON: 6,
  TIMESTAMP: 7
};

var SESSION_TTL_SECONDS = 60 * 60 * 24 * 7; // 7 hari

/**
 * Hash password menggunakan SHA-256 dengan salt.
 */
function hashPasswordWithSalt(password, salt) {
  var rawBytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + password,
    Utilities.Charset.UTF_8
  );
  var hex = '';
  for (var i = 0; i < rawBytes.length; i++) {
    var byteVal = rawBytes[i];
    if (byteVal < 0) byteVal += 256;
    var byteHex = byteVal.toString(16);
    if (byteHex.length === 1) byteHex = '0' + byteHex;
    hex += byteHex;
  }
  return hex;
}

/**
 * Mencatat audit trail ke sheet AuditLogs.
 */
function writeAuditLog(userId, entity, entityId, action, beforeObj, afterObj) {
  var sheet = getOrCreateSheet('AuditLogs');
  var logId = generateSequentialId(sheet, COL_AUDIT.LOG_ID, 'LOG');
  var beforeStr = beforeObj ? JSON.stringify(beforeObj) : '';
  var afterStr = afterObj ? JSON.stringify(afterObj) : '';
  sheet.appendRow([
    logId,
    userId,
    entity,
    entityId,
    action,
    beforeStr,
    afterStr,
    getJakartaTimestamp()
  ]);
}

/**
 * Registrasi pengguna baru.
 */
function registerUser(payload) {
  if (!payload || typeof payload !== 'object') {
    return { success: false, error: 'Payload registrasi tidak valid.' };
  }

  var name = String(payload.name || '').trim();
  var email = String(payload.email || '').trim().toLowerCase();
  var password = String(payload.password || '');
  var baseCurrency = String(payload.baseCurrency || 'IDR').trim().toUpperCase();

  if (name.length < 2) {
    return { success: false, error: 'Nama lengkap minimal 2 karakter.' };
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { success: false, error: 'Format email tidak valid.' };
  }
  if (password.length < 6) {
    return { success: false, error: 'Password minimal 6 karakter.' };
  }
  if (!/^[A-Z]{3}$/.test(baseCurrency)) {
    baseCurrency = 'IDR';
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var usersSheet = getOrCreateSheet('Users');
    var lastRow = usersSheet.getLastRow();
    if (lastRow > 1) {
      var rows = usersSheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][COL_USERS.EMAIL]).trim().toLowerCase() === email) {
          return { success: false, error: 'Email sudah terdaftar. Silakan login.' };
        }
      }
    }

    var userId = generateSequentialId(usersSheet, COL_USERS.USER_ID, 'USR');
    var salt = Utilities.getUuid();
    var passwordHash = hashPasswordWithSalt(password, salt);
    var nowStr = getJakartaTimestamp();

    usersSheet.appendRow([
      userId,
      name,
      email,
      passwordHash,
      salt,
      baseCurrency,
      nowStr,
      'ACTIVE'
    ]);

    var sessionData = createSessionForUser(userId);
    writeAuditLog(userId, 'Users', userId, 'REGISTER', null, {
      userId: userId,
      name: name,
      email: email,
      baseCurrency: baseCurrency
    });
    SpreadsheetApp.flush();

    return {
      success: true,
      token: sessionData.token,
      user: {
        userId: userId,
        name: name,
        email: email,
        baseCurrency: baseCurrency
      }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Login pengguna dengan email & password.
 */
function loginUser(payload) {
  if (!payload || typeof payload !== 'object') {
    return { success: false, error: 'Payload login tidak valid.' };
  }

  var email = String(payload.email || '').trim().toLowerCase();
  var password = String(payload.password || '');

  if (!email || !password) {
    return { success: false, error: 'Email dan password wajib diisi.' };
  }

  var usersSheet = getOrCreateSheet('Users');
  var lastRow = usersSheet.getLastRow();
  if (lastRow <= 1) {
    return { success: false, error: 'Email atau password salah.' };
  }

  var rows = usersSheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();
  var matchedRow = null;
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][COL_USERS.EMAIL]).trim().toLowerCase() === email) {
      matchedRow = rows[i];
      break;
    }
  }

  if (!matchedRow) {
    return { success: false, error: 'Email atau password salah.' };
  }

  if (matchedRow[COL_USERS.STATUS] !== 'ACTIVE') {
    return { success: false, error: 'Akun Anda tidak aktif.' };
  }

  var expectedHash = hashPasswordWithSalt(password, matchedRow[COL_USERS.SALT]);
  if (expectedHash !== matchedRow[COL_USERS.PASSWORD_HASH]) {
    return { success: false, error: 'Email atau password salah.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var userId = matchedRow[COL_USERS.USER_ID];
    var sessionData = createSessionForUser(userId);
    writeAuditLog(userId, 'Sessions', userId, 'LOGIN', null, { email: email });
    SpreadsheetApp.flush();

    return {
      success: true,
      token: sessionData.token,
      user: {
        userId: userId,
        name: matchedRow[COL_USERS.NAME],
        email: matchedRow[COL_USERS.EMAIL],
        baseCurrency: matchedRow[COL_USERS.BASE_CURRENCY] || 'IDR'
      }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Membuat session token baru di sheet Sessions dan CacheService.
 */
function createSessionForUser(userId) {
  var token = Utilities.getUuid() + '-' + Utilities.getUuid().substring(0, 8);
  var nowMs = new Date().getTime();
  var expiresMs = nowMs + (SESSION_TTL_SECONDS * 1000);
  var expiresAtStr = Utilities.formatDate(new Date(expiresMs), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  var createdAtStr = getJakartaTimestamp();

  var sessionsSheet = getOrCreateSheet('Sessions');
  sessionsSheet.appendRow([token, userId, expiresAtStr, createdAtStr]);

  var cache = CacheService.getScriptCache();
  cache.put('SES_' + token, userId, Math.min(SESSION_TTL_SECONDS, 21600)); // Max cache 6 jam

  return { token: token, expiresAt: expiresAtStr };
}

/**
 * Validasi token sesi & kembalikan profil user (Server-Side RLS Guard).
 * Melempar Error jika tidak terautentikasi.
 */
function requireAuth(token) {
  var cleanToken = String(token || '').trim();
  if (!cleanToken) {
    throw new Error('UNAUTHORIZED: Token sesi tidak ditemukan. Silakan login.');
  }

  var cache = CacheService.getScriptCache();
  var cachedUserId = cache.get('SES_' + cleanToken);
  var userId = cachedUserId || null;

  if (!userId) {
    var sessionsSheet = getOrCreateSheet('Sessions');
    var lastRow = sessionsSheet.getLastRow();
    if (lastRow > 1) {
      var sRows = sessionsSheet.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
      var nowStr = getJakartaTimestamp();
      for (var i = sRows.length - 1; i >= 0; i--) {
        if (sRows[i][COL_SESSIONS.TOKEN] === cleanToken) {
          if (sRows[i][COL_SESSIONS.EXPIRES_AT] >= nowStr) {
            userId = sRows[i][COL_SESSIONS.USER_ID];
            cache.put('SES_' + cleanToken, userId, 3600);
          }
          break;
        }
      }
    }
  }

  if (!userId) {
    throw new Error('UNAUTHORIZED: Sesi tidak valid atau telah berakhir. Silakan login ulang.');
  }

  // Cek profil user di CacheService terlebih dahulu agar tidak selalu membuka sheet Users
  var cachedProfileRaw = cache.get('USR_' + userId);
  if (cachedProfileRaw) {
    try {
      var parsedProfile = JSON.parse(cachedProfileRaw);
      if (parsedProfile && parsedProfile.userId === userId) {
        return parsedProfile;
      }
    } catch (e) {}
  }

  var usersSheet = getOrCreateSheet('Users');
  var uLastRow = usersSheet.getLastRow();
  if (uLastRow > 1) {
    var uRows = usersSheet.getRange(2, 1, uLastRow - 1, 8).getDisplayValues();
    for (var j = 0; j < uRows.length; j++) {
      if (uRows[j][COL_USERS.USER_ID] === userId && uRows[j][COL_USERS.STATUS] === 'ACTIVE') {
        var profile = {
          userId: uRows[j][COL_USERS.USER_ID],
          name: uRows[j][COL_USERS.NAME],
          email: uRows[j][COL_USERS.EMAIL],
          baseCurrency: uRows[j][COL_USERS.BASE_CURRENCY] || 'IDR'
        };
        cache.put('USR_' + userId, JSON.stringify(profile), 600);
        return profile;
      }
    }
  }

  throw new Error('UNAUTHORIZED: Pengguna tidak ditemukan atau tidak aktif.');
}

/**
 * Logout pengguna dan hapus sesi dari Cache & Sheet.
 */
function logoutUser(token) {
  var cleanToken = String(token || '').trim();
  if (!cleanToken) {
    return { success: true };
  }

  CacheService.getScriptCache().remove('SES_' + cleanToken);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sessionsSheet = getOrCreateSheet('Sessions');
    var lastRow = sessionsSheet.getLastRow();
    if (lastRow > 1) {
      var sRows = sessionsSheet.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
      for (var i = sRows.length - 1; i >= 0; i--) {
        if (sRows[i][COL_SESSIONS.TOKEN] === cleanToken) {
          sessionsSheet.deleteRow(i + 2);
        }
      }
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return { success: true };
}

