/**
 * App KoreksiKu - code.gs
 * Backend Controller & API Google Apps Script
 * - Pemetaan data berbasis indeks kolom (COL_*) tanpa bergantung teks header
 * - Search, Filter & Pagination dieksekusi murni di backend
 * - LockService untuk mencegah tabrakan ID dan penulisan bersamaan
 * - Autentikasi SHA-256 + Salt & Session Token
 */

var APP_TIMEZONE = 'Asia/Jakarta';
var SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 7 hari

// ============================================================================
// KONSTANTA PEMETAAN INDEKS KOLOM (0-BASED)
// ============================================================================

var COL_USER = {
  ID: 0,
  USERNAME: 1,
  NAMA: 2,
  HASH: 3,
  SALT: 4,
  ROLE: 5,
  STATUS: 6,
  DIBUAT: 7
};

var COL_KELAS = {
  ID: 0,
  NAMA: 1,
  TINGKAT: 2,
  WALI: 3,
  STATUS: 4,
  DIBUAT: 5
};

var COL_MAPEL = {
  ID: 0,
  KODE: 1,
  NAMA: 2,
  KKM: 3,
  STATUS: 4,
  DIBUAT: 5
};

var COL_SISWA = {
  ID: 0,
  NIS: 1,
  NAMA: 2,
  ID_KELAS: 3,
  NAMA_KELAS: 4,
  JK: 5,
  STATUS: 6,
  DIBUAT: 7
};

var COL_INSTRUMEN = {
  ID: 0,
  JUDUL: 1,
  ID_MAPEL: 2,
  ID_KELAS: 3,
  ID_GURU: 4,
  KKM: 5,
  JML_PG: 6,
  OPSI_PG: 7,
  JML_ESSAY: 8,
  KUNCI_PG: 9,
  BOBOT_PG: 10,
  BOBOT_ESSAY: 11,
  TOTAL_BOBOT: 12,
  STATUS: 13,
  DIBUAT: 14
};

var COL_HASIL = {
  ID: 0,
  ID_INSTRUMEN: 1,
  ID_SISWA: 2,
  ID_GURU: 3,
  JAWABAN_PG: 4,
  SKOR_ESSAY: 5,
  BENAR_PG: 6,
  SKOR_PG_MENTAH: 7,
  SKOR_ESSAY_MENTAH: 8,
  NILAI_AKHIR: 9,
  STATUS_TUNTAS: 10,
  CATATAN: 11,
  DIKOREKSI: 12
};

// ============================================================================
// ENTRYPOINT WEB APP & TEMPLATE INCLUDE
// ============================================================================

function doGet() {
  ensureDatabaseReady_();
  var template = HtmlService.createTemplateFromFile('index');
  return template
    .evaluate()
    .setTitle('App KoreksiKu — Koreksi PG & Essay')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  ensureDatabaseReady_();
  try {
    var raw = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    var req = safeJsonParse_(raw, null);
    if (!req || !req.fn) {
      return jsonOutput_({ __apiError: true, message: 'Permintaan API tidak valid.' });
    }

    var allowMap = {
      loginUser: loginUser,
      validateToken: validateToken,
      getBootstrapData: getBootstrapData,
      logoutUser: logoutUser,
      changeOwnPassword: changeOwnPassword,
      getUsers: getUsers,
      saveUser: saveUser,
      getMasterLookups: getMasterLookups,
      getKelas: getKelas,
      saveKelas: saveKelas,
      bulkImportKelas: bulkImportKelas,
      getMapel: getMapel,
      saveMapel: saveMapel,
      bulkImportMapel: bulkImportMapel,
      getSiswa: getSiswa,
      saveSiswa: saveSiswa,
      bulkImportSiswa: bulkImportSiswa,
      getInstrumen: getInstrumen,
      saveInstrumen: saveInstrumen,
      duplicateInstrumen: duplicateInstrumen,
      getKoreksiWorkspace: getKoreksiWorkspace,
      saveHasilKoreksi: saveHasilKoreksi,
      bulkSaveHasilKoreksi: bulkSaveHasilKoreksi,
      getDashboardSummary: getDashboardSummary,
      getRekapDanAnalisis: getRekapDanAnalisis,
      getRekapExcelByKelas: getRekapExcelByKelas
    };

    var fn = allowMap[String(req.fn)];
    if (!fn) {
      return jsonOutput_({ __apiError: true, message: 'Endpoint "' + String(req.fn) + '" tidak diizinkan.' });
    }
    var args = Array.isArray(req.args) ? req.args : [];
    var result = fn.apply(null, args);
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({ __apiError: true, message: (err && err.message) ? err.message : String(err) });
  }
}

function ensureDatabaseReady_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('DB_READY_V1') === '1') return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  if (!ss.getSheetByName('Users') || !ss.getSheetByName('HasilKoreksi')) {
    setupDatabase();
  }
  props.setProperty('DB_READY_V1', '1');
}

// ============================================================================
// HELPER UMUM: SHEET, CACHE, SANITASI, JSON, ID SEKUENSIAL, & HASH
// ============================================================================

var REQ_SHEET_MEMO_ = {};
var SHEET_CACHE_PREFIX_ = 'SH_V1_';

function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    setupDatabase();
    sheet = ss.getSheetByName(name);
  }
  return sheet;
}

function readSheetRows_(name) {
  if (REQ_SHEET_MEMO_[name]) {
    return REQ_SHEET_MEMO_[name];
  }
  var cache = CacheService.getScriptCache();
  var cached = cache.get(SHEET_CACHE_PREFIX_ + name);
  if (cached) {
    try {
      var parsed = JSON.parse(cached);
      REQ_SHEET_MEMO_[name] = parsed;
      return parsed;
    } catch (e) {}
  }

  var sheet = getSheet_(name);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var rows = (lastRow <= 1 || lastCol === 0) ? [] : sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  REQ_SHEET_MEMO_[name] = rows;

  try {
    var jsonStr = JSON.stringify(rows);
    if (jsonStr.length < 90000) {
      cache.put(SHEET_CACHE_PREFIX_ + name, jsonStr, 120);
    }
  } catch (err) {}
  return rows;
}

function invalidateSheetCache_(names) {
  if (!names || !names.length) return;
  var keys = [];
  for (var i = 0; i < names.length; i++) {
    delete REQ_SHEET_MEMO_[names[i]];
    keys.push(SHEET_CACHE_PREFIX_ + names[i]);
  }
  try {
    CacheService.getScriptCache().removeAll(keys);
  } catch (e) {}
}

function cleanStr_(val) {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

function safeJsonParse_(str, fallback) {
  try {
    if (!str) return fallback;
    return JSON.parse(String(str));
  } catch (e) {
    return fallback;
  }
}

function hashPassword_(salt, plainPassword) {
  var raw = String(salt) + ':' + String(plainPassword);
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var hex = [];
  for (var i = 0; i < digest.length; i++) {
    var b = digest[i] & 0xff;
    var h = b.toString(16);
    if (h.length === 1) h = '0' + h;
    hex.push(h);
  }
  return hex.join('');
}

function generateNextId_(sheet, prefix, idColIndex) {
  return generateBatchIds_(sheet, prefix, idColIndex, 1)[0];
}

function generateBatchIds_(sheet, prefix, idColIndex, count) {
  var ym = Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyyMM');
  var fullPrefix = prefix + '-' + ym + '-';
  var maxSeq = 0;
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var ids = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var idStr = cleanStr_(ids[i][0]);
      if (idStr.indexOf(fullPrefix) === 0) {
        var numPart = parseInt(idStr.substring(fullPrefix.length), 10);
        if (!isNaN(numPart) && numPart > maxSeq) {
          maxSeq = numPart;
        }
      }
    }
  }
  var result = [];
  for (var k = 1; k <= count; k++) {
    var seqStr = String(maxSeq + k);
    while (seqStr.length < 3) seqStr = '0' + seqStr;
    result.push(fullPrefix + seqStr);
  }
  return result;
}

function paginateArray_(items, page, limit) {
  var safeLimit = Math.max(1, Math.min(100, parseInt(limit, 10) || 15));
  var total = items.length;
  var totalPages = Math.max(1, Math.ceil(total / safeLimit));
  var safePage = Math.max(1, Math.min(totalPages, parseInt(page, 10) || 1));
  var offset = (safePage - 1) * safeLimit;
  return {
    items: items.slice(offset, offset + safeLimit),
    total: total,
    page: safePage,
    limit: safeLimit,
    totalPages: totalPages
  };
}

// ============================================================================
// AUTENTIKASI & SESI
// ============================================================================

function loginUser(username, password) {
  ensureDatabaseReady_();
  var uName = cleanStr_(username).toLowerCase();
  var pass = String(password || '');
  if (!uName || !pass) {
    return { ok: false, message: 'Username dan password wajib diisi.' };
  }

  var rows = readSheetRows_('Users');
  var found = null;
  for (var i = 0; i < rows.length; i++) {
    if (cleanStr_(rows[i][COL_USER.USERNAME]).toLowerCase() === uName) {
      found = rows[i];
      break;
    }
  }

  if (!found) {
    return { ok: false, message: 'Username atau password tidak sesuai.' };
  }
  if (cleanStr_(found[COL_USER.STATUS]) !== 'AKTIF') {
    return { ok: false, message: 'Akun Anda sedang dinonaktifkan. Hubungi Admin.' };
  }

  var expectedHash = cleanStr_(found[COL_USER.HASH]);
  var salt = cleanStr_(found[COL_USER.SALT]);
  var actualHash = hashPassword_(salt, pass);
  if (actualHash !== expectedHash) {
    return { ok: false, message: 'Username atau password tidak sesuai.' };
  }

  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var sessionObj = {
    idUser: cleanStr_(found[COL_USER.ID]),
    username: cleanStr_(found[COL_USER.USERNAME]),
    namaLengkap: cleanStr_(found[COL_USER.NAMA]),
    role: cleanStr_(found[COL_USER.ROLE]) || 'USER',
    expiresAt: Date.now() + SESSION_TTL_MS
  };

  var props = PropertiesService.getScriptProperties();
  props.setProperty('SESS_' + token, JSON.stringify(sessionObj));

  var userPublic = {
    idUser: sessionObj.idUser,
    username: sessionObj.username,
    namaLengkap: sessionObj.namaLengkap,
    role: sessionObj.role
  };

  return {
    ok: true,
    token: token,
    user: userPublic,
    bootstrap: buildBootstrapPayload_(userPublic, 'ALL')
  };
}

function getBootstrapData(token, filterRange) {
  var user = requireAuth_(token);
  return buildBootstrapPayload_(user, filterRange || 'ALL');
}

function buildBootstrapPayload_(user, filterRange) {
  var lookups = buildMasterLookupsForUser_(user);
  var dash = buildDashboardSummaryForUser_(user, filterRange || 'ALL');
  var ins = buildInstrumenListForUser_(user, { page: 1, limit: 12 }, lookups.guruMap);
  return {
    ok: true,
    user: user,
    lookups: lookups,
    dashboard: dash,
    instrumen: ins
  };
}

function validateToken(token) {
  try {
    var user = requireAuth_(token);
    return { ok: true, user: user };
  } catch (e) {
    return { ok: false, message: e.message };
  }
}

function logoutUser(token) {
  var cleanTok = cleanStr_(token);
  if (cleanTok) {
    PropertiesService.getScriptProperties().deleteProperty('SESS_' + cleanTok);
  }
  return { ok: true };
}

function requireAuth_(token) {
  var cleanTok = cleanStr_(token);
  if (!cleanTok) {
    throw new Error('AUTH_REQUIRED: Sesi login tidak ditemukan. Silakan login kembali.');
  }
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('SESS_' + cleanTok);
  if (!raw) {
    throw new Error('AUTH_REQUIRED: Sesi berakhir atau tidak valid. Silakan login kembali.');
  }
  var sess = safeJsonParse_(raw, null);
  if (!sess || !sess.expiresAt || Date.now() > sess.expiresAt) {
    props.deleteProperty('SESS_' + cleanTok);
    throw new Error('AUTH_REQUIRED: Sesi Anda sudah kedaluwarsa. Silakan login kembali.');
  }

  // Verifikasi ulang status user di sheet Users
  var rows = readSheetRows_('Users');
  for (var i = 0; i < rows.length; i++) {
    if (cleanStr_(rows[i][COL_USER.ID]) === sess.idUser) {
      if (cleanStr_(rows[i][COL_USER.STATUS]) !== 'AKTIF') {
        props.deleteProperty('SESS_' + cleanTok);
        throw new Error('AUTH_REQUIRED: Akun Anda telah dinonaktifkan.');
      }
      return {
        idUser: cleanStr_(rows[i][COL_USER.ID]),
        username: cleanStr_(rows[i][COL_USER.USERNAME]),
        namaLengkap: cleanStr_(rows[i][COL_USER.NAMA]),
        role: cleanStr_(rows[i][COL_USER.ROLE]) || 'USER'
      };
    }
  }
  throw new Error('AUTH_REQUIRED: Akun pengguna tidak ditemukan.');
}

function requireAdmin_(token) {
  var user = requireAuth_(token);
  if (user.role !== 'ADMIN') {
    throw new Error('FORBIDDEN: Fitur ini hanya dapat diakses oleh Admin.');
  }
  return user;
}

function changeOwnPassword(token, oldPassword, newPassword) {
  var user = requireAuth_(token);
  var oldPass = String(oldPassword || '');
  var newPass = String(newPassword || '');
  if (newPass.length < 5) {
    return { ok: false, message: 'Password baru minimal 5 karakter.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Users');
    var rows = readSheetRows_('Users');
    for (var i = 0; i < rows.length; i++) {
      if (cleanStr_(rows[i][COL_USER.ID]) === user.idUser) {
        var salt = cleanStr_(rows[i][COL_USER.SALT]);
        var hash = cleanStr_(rows[i][COL_USER.HASH]);
        if (hashPassword_(salt, oldPass) !== hash) {
          return { ok: false, message: 'Password lama tidak sesuai.' };
        }
        var newSalt = Utilities.getUuid().slice(0, 8);
        var newHash = hashPassword_(newSalt, newPass);
        sheet.getRange(i + 2, COL_USER.HASH + 1).setValue(newHash);
        sheet.getRange(i + 2, COL_USER.SALT + 1).setValue(newSalt);
        invalidateSheetCache_(['Users']);
        return { ok: true, message: 'Password berhasil diperbarui.' };
      }
    }
    return { ok: false, message: 'Akun tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// KELOLA USER (KHUSUS ADMIN)
// ============================================================================

function getUsers(token, params) {
  requireAdmin_(token);
  params = params || {};
  var search = cleanStr_(params.search).toLowerCase();
  var roleFilter = cleanStr_(params.role);
  var statusFilter = cleanStr_(params.status);

  var rows = readSheetRows_('Users');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var item = {
      idUser: cleanStr_(r[COL_USER.ID]),
      username: cleanStr_(r[COL_USER.USERNAME]),
      namaLengkap: cleanStr_(r[COL_USER.NAMA]),
      role: cleanStr_(r[COL_USER.ROLE]) || 'USER',
      status: cleanStr_(r[COL_USER.STATUS]) || 'AKTIF',
      dibuatPada: cleanStr_(r[COL_USER.DIBUAT])
    };
    if (roleFilter && item.role !== roleFilter) continue;
    if (statusFilter && item.status !== statusFilter) continue;
    if (search) {
      var hay = (item.username + ' ' + item.namaLengkap + ' ' + item.idUser).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    list.push(item);
  }
  list.reverse();
  if (params.exportAll) {
    return { ok: true, data: { items: list, total: list.length, page: 1, limit: list.length || 1, totalPages: 1 } };
  }
  return { ok: true, data: paginateArray_(list, params.page, params.limit) };
}

function saveUser(token, payload) {
  var admin = requireAdmin_(token);
  payload = payload || {};
  var idUser = cleanStr_(payload.idUser);
  var username = cleanStr_(payload.username).toLowerCase().replace(/\s+/g, '');
  var namaLengkap = cleanStr_(payload.namaLengkap);
  var role = cleanStr_(payload.role) === 'ADMIN' ? 'ADMIN' : 'USER';
  var status = cleanStr_(payload.status) === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';
  var password = String(payload.password || '');

  if (!username || !namaLengkap) {
    return { ok: false, message: 'Username dan Nama Lengkap wajib diisi.' };
  }
  if (!idUser && password.length < 5) {
    return { ok: false, message: 'Password user baru minimal 5 karakter.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Users');
    var rows = readSheetRows_('Users');

    // Cek duplikasi username
    var editRowIdx = -1;
    for (var i = 0; i < rows.length; i++) {
      var rowId = cleanStr_(rows[i][COL_USER.ID]);
      var rowUname = cleanStr_(rows[i][COL_USER.USERNAME]).toLowerCase();
      if (idUser && rowId === idUser) {
        editRowIdx = i;
      } else if (rowUname === username) {
        return { ok: false, message: 'Username "' + username + '" sudah dipakai user lain.' };
      }
    }

    if (idUser) {
      if (editRowIdx === -1) return { ok: false, message: 'User tidak ditemukan.' };
      if (idUser === admin.idUser && status === 'NONAKTIF') {
        return { ok: false, message: 'Anda tidak dapat menonaktifkan akun Admin yang sedang dipakai login.' };
      }
      var rowNum = editRowIdx + 2;
      var oldSalt = cleanStr_(rows[editRowIdx][COL_USER.SALT]);
      var oldHash = cleanStr_(rows[editRowIdx][COL_USER.HASH]);
      var finalSalt = oldSalt;
      var finalHash = oldHash;
      if (password) {
        if (password.length < 5) return { ok: false, message: 'Password minimal 5 karakter.' };
        finalSalt = Utilities.getUuid().slice(0, 8);
        finalHash = hashPassword_(finalSalt, password);
      }
      sheet.getRange(rowNum, 1, 1, 8).setValues([
        [
          idUser,
          username,
          namaLengkap,
          finalHash,
          finalSalt,
          role,
          status,
          cleanStr_(rows[editRowIdx][COL_USER.DIBUAT])
        ]
      ]);
      invalidateSheetCache_(['Users']);
      return { ok: true, message: 'Data user berhasil diperbarui.' };
    } else {
      var newId = generateNextId_(sheet, 'USR', COL_USER.ID);
      var salt = Utilities.getUuid().slice(0, 8);
      var hash = hashPassword_(salt, password);
      sheet.appendRow([newId, username, namaLengkap, hash, salt, role, status, new Date().toISOString()]);
      invalidateSheetCache_(['Users']);
      return { ok: true, message: 'User baru berhasil ditambahkan.', idUser: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// MASTER LOOKUPS (RINGAN UNTUK DROPDOWN FORM)
// ============================================================================

function getMasterLookups(token) {
  var user = requireAuth_(token);
  return buildMasterLookupsForUser_(user);
}

function buildMasterLookupsForUser_(user) {
  var kelasRows = readSheetRows_('Kelas');
  var mapelRows = readSheetRows_('Mapel');
  var userRows = readSheetRows_('Users');

  var kelas = [];
  for (var i = 0; i < kelasRows.length; i++) {
    if (cleanStr_(kelasRows[i][COL_KELAS.STATUS]) === 'AKTIF') {
      kelas.push({
        idKelas: cleanStr_(kelasRows[i][COL_KELAS.ID]),
        namaKelas: cleanStr_(kelasRows[i][COL_KELAS.NAMA]),
        tingkat: cleanStr_(kelasRows[i][COL_KELAS.TINGKAT])
      });
    }
  }

  var mapel = [];
  for (var j = 0; j < mapelRows.length; j++) {
    if (cleanStr_(mapelRows[j][COL_MAPEL.STATUS]) === 'AKTIF') {
      mapel.push({
        idMapel: cleanStr_(mapelRows[j][COL_MAPEL.ID]),
        kodeMapel: cleanStr_(mapelRows[j][COL_MAPEL.KODE]),
        namaMapel: cleanStr_(mapelRows[j][COL_MAPEL.NAMA]),
        kkmDefault: Number(mapelRows[j][COL_MAPEL.KKM]) || 75
      });
    }
  }

  var guruMap = {};
  for (var k = 0; k < userRows.length; k++) {
    guruMap[cleanStr_(userRows[k][COL_USER.ID])] = cleanStr_(userRows[k][COL_USER.NAMA]);
  }

  return {
    ok: true,
    user: user,
    kelas: kelas,
    mapel: mapel,
    guruMap: guruMap
  };
}

// ============================================================================
// MASTER DATA: KELAS
// ============================================================================

function getKelas(token, params) {
  requireAuth_(token);
  params = params || {};
  var search = cleanStr_(params.search).toLowerCase();
  var statusFilter = cleanStr_(params.status);

  var siswaRows = readSheetRows_('Siswa');
  var countByKelas = {};
  for (var s = 0; s < siswaRows.length; s++) {
    if (cleanStr_(siswaRows[s][COL_SISWA.STATUS]) === 'AKTIF') {
      var kId = cleanStr_(siswaRows[s][COL_SISWA.ID_KELAS]);
      countByKelas[kId] = (countByKelas[kId] || 0) + 1;
    }
  }

  var rows = readSheetRows_('Kelas');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var id = cleanStr_(r[COL_KELAS.ID]);
    var item = {
      idKelas: id,
      namaKelas: cleanStr_(r[COL_KELAS.NAMA]),
      tingkat: cleanStr_(r[COL_KELAS.TINGKAT]),
      waliKelas: cleanStr_(r[COL_KELAS.WALI]),
      status: cleanStr_(r[COL_KELAS.STATUS]) || 'AKTIF',
      jumlahSiswa: countByKelas[id] || 0,
      dibuatPada: cleanStr_(r[COL_KELAS.DIBUAT])
    };
    if (statusFilter && item.status !== statusFilter) continue;
    if (search) {
      var hay = (item.namaKelas + ' ' + item.tingkat + ' ' + item.waliKelas + ' ' + item.idKelas).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    list.push(item);
  }
  list.reverse();
  if (params.exportAll) {
    return { ok: true, data: { items: list, total: list.length, page: 1, limit: list.length || 1, totalPages: 1 } };
  }
  return { ok: true, data: paginateArray_(list, params.page, params.limit) };
}

function saveKelas(token, payload) {
  requireAuth_(token);
  payload = payload || {};
  var idKelas = cleanStr_(payload.idKelas);
  var namaKelas = cleanStr_(payload.namaKelas);
  var tingkat = cleanStr_(payload.tingkat);
  var waliKelas = cleanStr_(payload.waliKelas);
  var status = cleanStr_(payload.status) === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';

  if (!namaKelas) return { ok: false, message: 'Nama Kelas wajib diisi.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Kelas');
    var rows = readSheetRows_('Kelas');
    var editIdx = -1;
    for (var i = 0; i < rows.length; i++) {
      if (idKelas && cleanStr_(rows[i][COL_KELAS.ID]) === idKelas) {
        editIdx = i;
      } else if (cleanStr_(rows[i][COL_KELAS.NAMA]).toLowerCase() === namaKelas.toLowerCase()) {
        return { ok: false, message: 'Kelas "' + namaKelas + '" sudah terdaftar.' };
      }
    }

    if (idKelas) {
      if (editIdx === -1) return { ok: false, message: 'Kelas tidak ditemukan.' };
      sheet.getRange(editIdx + 2, 1, 1, 6).setValues([
        [idKelas, namaKelas, tingkat, waliKelas, status, cleanStr_(rows[editIdx][COL_KELAS.DIBUAT])]
      ]);
      // Sinkronkan snapshot nama kelas di sheet Siswa
      var siswaSheet = getSheet_('Siswa');
      var siswaRows = readSheetRows_('Siswa');
      for (var s = 0; s < siswaRows.length; s++) {
        if (cleanStr_(siswaRows[s][COL_SISWA.ID_KELAS]) === idKelas) {
          siswaSheet.getRange(s + 2, COL_SISWA.NAMA_KELAS + 1).setValue(namaKelas);
        }
      }
      invalidateSheetCache_(['Kelas', 'Siswa']);
      return { ok: true, message: 'Data kelas berhasil diperbarui.' };
    } else {
      var newId = generateNextId_(sheet, 'KLS', COL_KELAS.ID);
      sheet.appendRow([newId, namaKelas, tingkat, waliKelas, status, new Date().toISOString()]);
      invalidateSheetCache_(['Kelas']);
      return { ok: true, message: 'Kelas baru berhasil ditambahkan.', idKelas: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function bulkImportKelas(token, items) {
  requireAuth_(token);
  if (!items || !items.length) return { ok: false, message: 'Tidak ada data kelas untuk disimpan.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = getSheet_('Kelas');
    var rows = readSheetRows_('Kelas');
    var existingMap = {};
    for (var i = 0; i < rows.length; i++) {
      existingMap[cleanStr_(rows[i][COL_KELAS.NAMA]).toLowerCase()] = true;
    }

    var toInsert = [];
    var skipped = 0;
    for (var j = 0; j < items.length; j++) {
      var nama = cleanStr_(items[j].namaKelas);
      if (!nama || existingMap[nama.toLowerCase()]) {
        skipped++;
        continue;
      }
      existingMap[nama.toLowerCase()] = true;
      toInsert.push({
        nama: nama,
        tingkat: cleanStr_(items[j].tingkat),
        wali: cleanStr_(items[j].waliKelas)
      });
    }

    if (toInsert.length > 0) {
      var ids = generateBatchIds_(sheet, 'KLS', COL_KELAS.ID, toInsert.length);
      var nowIso = new Date().toISOString();
      var values = [];
      for (var k = 0; k < toInsert.length; k++) {
        values.push([ids[k], toInsert[k].nama, toInsert[k].tingkat, toInsert[k].wali, 'AKTIF', nowIso]);
      }
      sheet.getRange(sheet.getLastRow() + 1, 1, values.length, 6).setValues(values);
      invalidateSheetCache_(['Kelas']);
    }

    return {
      ok: true,
      inserted: toInsert.length,
      skipped: skipped,
      message: toInsert.length + ' kelas ditambahkan, ' + skipped + ' dilewati (kosong/duplikat).'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// MASTER DATA: MATA PELAJARAN
// ============================================================================

function getMapel(token, params) {
  requireAuth_(token);
  params = params || {};
  var search = cleanStr_(params.search).toLowerCase();
  var statusFilter = cleanStr_(params.status);

  var rows = readSheetRows_('Mapel');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var item = {
      idMapel: cleanStr_(r[COL_MAPEL.ID]),
      kodeMapel: cleanStr_(r[COL_MAPEL.KODE]),
      namaMapel: cleanStr_(r[COL_MAPEL.NAMA]),
      kkmDefault: Number(r[COL_MAPEL.KKM]) || 75,
      status: cleanStr_(r[COL_MAPEL.STATUS]) || 'AKTIF',
      dibuatPada: cleanStr_(r[COL_MAPEL.DIBUAT])
    };
    if (statusFilter && item.status !== statusFilter) continue;
    if (search) {
      var hay = (item.kodeMapel + ' ' + item.namaMapel + ' ' + item.idMapel).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    list.push(item);
  }
  list.reverse();
  if (params.exportAll) {
    return { ok: true, data: { items: list, total: list.length, page: 1, limit: list.length || 1, totalPages: 1 } };
  }
  return { ok: true, data: paginateArray_(list, params.page, params.limit) };
}

function saveMapel(token, payload) {
  requireAuth_(token);
  payload = payload || {};
  var idMapel = cleanStr_(payload.idMapel);
  var kodeMapel = cleanStr_(payload.kodeMapel).toUpperCase();
  var namaMapel = cleanStr_(payload.namaMapel);
  var kkmDefault = Math.max(0, Math.min(100, Number(payload.kkmDefault) || 75));
  var status = cleanStr_(payload.status) === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';

  if (!namaMapel) return { ok: false, message: 'Nama Mata Pelajaran wajib diisi.' };
  if (!kodeMapel) {
    kodeMapel = namaMapel.replace(/[^A-Za-z0-9]/g, '').substring(0, 5).toUpperCase() || 'MPL';
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Mapel');
    var rows = readSheetRows_('Mapel');
    var editIdx = -1;
    for (var i = 0; i < rows.length; i++) {
      if (idMapel && cleanStr_(rows[i][COL_MAPEL.ID]) === idMapel) {
        editIdx = i;
      } else if (cleanStr_(rows[i][COL_MAPEL.NAMA]).toLowerCase() === namaMapel.toLowerCase()) {
        return { ok: false, message: 'Mata pelajaran "' + namaMapel + '" sudah terdaftar.' };
      }
    }

    if (idMapel) {
      if (editIdx === -1) return { ok: false, message: 'Mata pelajaran tidak ditemukan.' };
      sheet.getRange(editIdx + 2, 1, 1, 6).setValues([
        [idMapel, kodeMapel, namaMapel, kkmDefault, status, cleanStr_(rows[editIdx][COL_MAPEL.DIBUAT])]
      ]);
      invalidateSheetCache_(['Mapel']);
      return { ok: true, message: 'Mata pelajaran berhasil diperbarui.' };
    } else {
      var newId = generateNextId_(sheet, 'MPL', COL_MAPEL.ID);
      sheet.appendRow([newId, kodeMapel, namaMapel, kkmDefault, status, new Date().toISOString()]);
      invalidateSheetCache_(['Mapel']);
      return { ok: true, message: 'Mata pelajaran baru berhasil ditambahkan.', idMapel: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function bulkImportMapel(token, items) {
  requireAuth_(token);
  if (!items || !items.length) return { ok: false, message: 'Tidak ada data mapel untuk disimpan.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = getSheet_('Mapel');
    var rows = readSheetRows_('Mapel');
    var existingMap = {};
    for (var i = 0; i < rows.length; i++) {
      existingMap[cleanStr_(rows[i][COL_MAPEL.NAMA]).toLowerCase()] = true;
    }

    var toInsert = [];
    var skipped = 0;
    for (var j = 0; j < items.length; j++) {
      var nama = cleanStr_(items[j].namaMapel);
      if (!nama || existingMap[nama.toLowerCase()]) {
        skipped++;
        continue;
      }
      existingMap[nama.toLowerCase()] = true;
      var kode = cleanStr_(items[j].kodeMapel).toUpperCase();
      if (!kode) kode = nama.replace(/[^A-Za-z0-9]/g, '').substring(0, 5).toUpperCase() || 'MPL';
      var kkm = Math.max(0, Math.min(100, Number(items[j].kkmDefault) || 75));
      toInsert.push({ kode: kode, nama: nama, kkm: kkm });
    }

    if (toInsert.length > 0) {
      var ids = generateBatchIds_(sheet, 'MPL', COL_MAPEL.ID, toInsert.length);
      var nowIso = new Date().toISOString();
      var values = [];
      for (var k = 0; k < toInsert.length; k++) {
        values.push([ids[k], toInsert[k].kode, toInsert[k].nama, toInsert[k].kkm, 'AKTIF', nowIso]);
      }
      sheet.getRange(sheet.getLastRow() + 1, 1, values.length, 6).setValues(values);
      invalidateSheetCache_(['Mapel']);
    }

    return {
      ok: true,
      inserted: toInsert.length,
      skipped: skipped,
      message: toInsert.length + ' mapel ditambahkan, ' + skipped + ' dilewati (kosong/duplikat).'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// MASTER DATA: SISWA
// ============================================================================

function getSiswa(token, params) {
  requireAuth_(token);
  params = params || {};
  var search = cleanStr_(params.search).toLowerCase();
  var idKelas = cleanStr_(params.idKelas);
  var statusFilter = cleanStr_(params.status);

  var kelasRows = readSheetRows_('Kelas');
  var kelasMap = {};
  for (var k = 0; k < kelasRows.length; k++) {
    kelasMap[cleanStr_(kelasRows[k][COL_KELAS.ID])] = cleanStr_(kelasRows[k][COL_KELAS.NAMA]);
  }

  var rows = readSheetRows_('Siswa');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var kId = cleanStr_(r[COL_SISWA.ID_KELAS]);
    var item = {
      idSiswa: cleanStr_(r[COL_SISWA.ID]),
      nis: cleanStr_(r[COL_SISWA.NIS]),
      namaSiswa: cleanStr_(r[COL_SISWA.NAMA]),
      idKelas: kId,
      namaKelas: kelasMap[kId] || cleanStr_(r[COL_SISWA.NAMA_KELAS]) || '-',
      jenisKelamin: cleanStr_(r[COL_SISWA.JK]),
      status: cleanStr_(r[COL_SISWA.STATUS]) || 'AKTIF',
      dibuatPada: cleanStr_(r[COL_SISWA.DIBUAT])
    };
    if (idKelas && item.idKelas !== idKelas) continue;
    if (statusFilter && item.status !== statusFilter) continue;
    if (search) {
      var hay = (item.nis + ' ' + item.namaSiswa + ' ' + item.namaKelas + ' ' + item.idSiswa).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    list.push(item);
  }
  list.reverse();
  if (params.exportAll) {
    return { ok: true, data: { items: list, total: list.length, page: 1, limit: list.length || 1, totalPages: 1 } };
  }
  return { ok: true, data: paginateArray_(list, params.page, params.limit) };
}

function saveSiswa(token, payload) {
  requireAuth_(token);
  payload = payload || {};
  var idSiswa = cleanStr_(payload.idSiswa);
  var nis = cleanStr_(payload.nis);
  var namaSiswa = cleanStr_(payload.namaSiswa);
  var idKelas = cleanStr_(payload.idKelas);
  var jk = '';
  var status = cleanStr_(payload.status) === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';

  if (!namaSiswa || !idKelas) {
    return { ok: false, message: 'Nama Siswa dan Kelas wajib diisi.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var kelasRows = readSheetRows_('Kelas');
    var namaKelas = '';
    for (var k = 0; k < kelasRows.length; k++) {
      if (cleanStr_(kelasRows[k][COL_KELAS.ID]) === idKelas) {
        namaKelas = cleanStr_(kelasRows[k][COL_KELAS.NAMA]);
        break;
      }
    }
    if (!namaKelas) return { ok: false, message: 'Kelas yang dipilih tidak valid.' };

    var sheet = getSheet_('Siswa');
    var rows = readSheetRows_('Siswa');
    var editIdx = -1;
    for (var i = 0; i < rows.length; i++) {
      if (idSiswa && cleanStr_(rows[i][COL_SISWA.ID]) === idSiswa) {
        editIdx = i;
      } else if (nis && cleanStr_(rows[i][COL_SISWA.NIS]) === nis) {
        return { ok: false, message: 'NIS "' + nis + '" sudah digunakan siswa lain.' };
      }
    }

    if (idSiswa) {
      if (editIdx === -1) return { ok: false, message: 'Data siswa tidak ditemukan.' };
      sheet.getRange(editIdx + 2, 1, 1, 8).setValues([
        [idSiswa, nis, namaSiswa, idKelas, namaKelas, jk, status, cleanStr_(rows[editIdx][COL_SISWA.DIBUAT])]
      ]);
      invalidateSheetCache_(['Siswa']);
      return { ok: true, message: 'Data siswa berhasil diperbarui.' };
    } else {
      var newId = generateNextId_(sheet, 'SIS', COL_SISWA.ID);
      sheet.appendRow([newId, nis, namaSiswa, idKelas, namaKelas, jk, status, new Date().toISOString()]);
      invalidateSheetCache_(['Siswa']);
      return { ok: true, message: 'Siswa baru berhasil ditambahkan.', idSiswa: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function bulkImportSiswa(token, items, autoCreateKelas) {
  requireAuth_(token);
  if (!items || !items.length) return { ok: false, message: 'Tidak ada data siswa untuk disimpan.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var kelasSheet = getSheet_('Kelas');
    var kelasRows = readSheetRows_('Kelas');
    var kelasByName = {};
    for (var k = 0; k < kelasRows.length; k++) {
      kelasByName[cleanStr_(kelasRows[k][COL_KELAS.NAMA]).toLowerCase()] = {
        id: cleanStr_(kelasRows[k][COL_KELAS.ID]),
        nama: cleanStr_(kelasRows[k][COL_KELAS.NAMA])
      };
    }

    // Jika ada nama kelas baru dan autoCreateKelas aktif, kumpulkan dulu
    var newKelasNames = [];
    for (var i = 0; i < items.length; i++) {
      var kNama = cleanStr_(items[i].namaKelas);
      if (kNama && !kelasByName[kNama.toLowerCase()] && autoCreateKelas) {
        var alreadyQueued = false;
        for (var q = 0; q < newKelasNames.length; q++) {
          if (newKelasNames[q].toLowerCase() === kNama.toLowerCase()) {
            alreadyQueued = true;
            break;
          }
        }
        if (!alreadyQueued) newKelasNames.push(kNama);
      }
    }

    var nowIso = new Date().toISOString();
    if (newKelasNames.length > 0) {
      var newKlsIds = generateBatchIds_(kelasSheet, 'KLS', COL_KELAS.ID, newKelasNames.length);
      var klsValues = [];
      for (var n = 0; n < newKelasNames.length; n++) {
        klsValues.push([newKlsIds[n], newKelasNames[n], '', '', 'AKTIF', nowIso]);
        kelasByName[newKelasNames[n].toLowerCase()] = { id: newKlsIds[n], nama: newKelasNames[n] };
      }
      kelasSheet.getRange(kelasSheet.getLastRow() + 1, 1, klsValues.length, 6).setValues(klsValues);
    }

    var siswaSheet = getSheet_('Siswa');
    var siswaRows = readSheetRows_('Siswa');
    var existingNis = {};
    var existingNameClass = {};
    for (var s = 0; s < siswaRows.length; s++) {
      var sNis = cleanStr_(siswaRows[s][COL_SISWA.NIS]);
      if (sNis) existingNis[sNis] = true;
      var keyNC = cleanStr_(siswaRows[s][COL_SISWA.NAMA]).toLowerCase() + '::' + cleanStr_(siswaRows[s][COL_SISWA.ID_KELAS]);
      existingNameClass[keyNC] = true;
    }

    var toInsert = [];
    var skipped = 0;
    for (var j = 0; j < items.length; j++) {
      var nis = cleanStr_(items[j].nis);
      var nama = cleanStr_(items[j].namaSiswa);
      var kName = cleanStr_(items[j].namaKelas);
      var kInfo = kName ? kelasByName[kName.toLowerCase()] : null;

      if (!nama || !kInfo) {
        skipped++;
        continue;
      }
      if (nis && existingNis[nis]) {
        skipped++;
        continue;
      }
      var ncKey = nama.toLowerCase() + '::' + kInfo.id;
      if (!nis && existingNameClass[ncKey]) {
        skipped++;
        continue;
      }

      if (nis) existingNis[nis] = true;
      existingNameClass[ncKey] = true;

      toInsert.push({
        nis: nis,
        nama: nama,
        idKelas: kInfo.id,
        namaKelas: kInfo.nama,
        jk: ''
      });
    }

    if (toInsert.length > 0) {
      var ids = generateBatchIds_(siswaSheet, 'SIS', COL_SISWA.ID, toInsert.length);
      var values = [];
      for (var m = 0; m < toInsert.length; m++) {
        values.push([
          ids[m],
          toInsert[m].nis,
          toInsert[m].nama,
          toInsert[m].idKelas,
          toInsert[m].namaKelas,
          toInsert[m].jk,
          'AKTIF',
          nowIso
        ]);
      }
      siswaSheet.getRange(siswaSheet.getLastRow() + 1, 1, values.length, 8).setValues(values);
    }
    invalidateSheetCache_(['Siswa', 'Kelas']);

    return {
      ok: true,
      inserted: toInsert.length,
      createdKelas: newKelasNames.length,
      skipped: skipped,
      message:
        toInsert.length +
        ' siswa disimpan' +
        (newKelasNames.length > 0 ? ' (+' + newKelasNames.length + ' kelas baru)' : '') +
        ', ' +
        skipped +
        ' dilewati.'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// INSTRUMEN PENILAIAN (PG + ESSAY KUSTOM BOBOT & KUNCI)
// ============================================================================

function getInstrumen(token, params) {
  var user = requireAuth_(token);
  return buildInstrumenListForUser_(user, params, null);
}

function buildInstrumenListForUser_(user, params, guruMapInput) {
  params = params || {};
  var search = cleanStr_(params.search).toLowerCase();
  var idKelas = cleanStr_(params.idKelas);
  var idMapel = cleanStr_(params.idMapel);
  var statusFilter = cleanStr_(params.status);

  var guruMap = guruMapInput;
  if (!guruMap) {
    guruMap = {};
    var userRows = readSheetRows_('Users');
    for (var u = 0; u < userRows.length; u++) {
      guruMap[cleanStr_(userRows[u][COL_USER.ID])] = cleanStr_(userRows[u][COL_USER.NAMA]);
    }
  }

  var kelasMap = {};
  var allKelas = readSheetRows_('Kelas');
  for (var ak = 0; ak < allKelas.length; ak++) {
    kelasMap[cleanStr_(allKelas[ak][COL_KELAS.ID])] = cleanStr_(allKelas[ak][COL_KELAS.NAMA]);
  }

  var mapelMap = {};
  var allMapel = readSheetRows_('Mapel');
  for (var am = 0; am < allMapel.length; am++) {
    mapelMap[cleanStr_(allMapel[am][COL_MAPEL.ID])] = cleanStr_(allMapel[am][COL_MAPEL.NAMA]);
  }

  // Hitung jumlah siswa aktif per kelas
  var siswaRows = readSheetRows_('Siswa');
  var siswaCountByKelas = {};
  for (var s = 0; s < siswaRows.length; s++) {
    if (cleanStr_(siswaRows[s][COL_SISWA.STATUS]) === 'AKTIF') {
      var skId = cleanStr_(siswaRows[s][COL_SISWA.ID_KELAS]);
      siswaCountByKelas[skId] = (siswaCountByKelas[skId] || 0) + 1;
    }
  }

  // Hitung statistik hasil koreksi per instrumen
  var hasilRows = readSheetRows_('HasilKoreksi');
  var statsByIns = {};
  for (var h = 0; h < hasilRows.length; h++) {
    var insId = cleanStr_(hasilRows[h][COL_HASIL.ID_INSTRUMEN]);
    if (!statsByIns[insId]) statsByIns[insId] = { count: 0, sum: 0 };
    statsByIns[insId].count++;
    statsByIns[insId].sum += Number(hasilRows[h][COL_HASIL.NILAI_AKHIR]) || 0;
  }

  var rows = readSheetRows_('Instrumen');
  var list = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var idGuru = cleanStr_(r[COL_INSTRUMEN.ID_GURU]);
    if (user.role !== 'ADMIN' && idGuru !== user.idUser) continue;

    var insIdRow = cleanStr_(r[COL_INSTRUMEN.ID]);
    var klsId = cleanStr_(r[COL_INSTRUMEN.ID_KELAS]);
    var mplId = cleanStr_(r[COL_INSTRUMEN.ID_MAPEL]);
    var st = statsByIns[insIdRow] || { count: 0, sum: 0 };

    var item = {
      idInstrumen: insIdRow,
      judulUjian: cleanStr_(r[COL_INSTRUMEN.JUDUL]),
      idMapel: mplId,
      namaMapel: mapelMap[mplId] || '-',
      idKelas: klsId,
      namaKelas: kelasMap[klsId] || '-',
      idGuru: idGuru,
      namaGuru: guruMap[idGuru] || '-',
      kkm: Number(r[COL_INSTRUMEN.KKM]) || 75,
      jumlahPg: Number(r[COL_INSTRUMEN.JML_PG]) || 0,
      opsiPg: Number(r[COL_INSTRUMEN.OPSI_PG]) || 5,
      jumlahEssay: Number(r[COL_INSTRUMEN.JML_ESSAY]) || 0,
      kunciPg: safeJsonParse_(r[COL_INSTRUMEN.KUNCI_PG], []),
      bobotPg: safeJsonParse_(r[COL_INSTRUMEN.BOBOT_PG], []),
      bobotEssay: safeJsonParse_(r[COL_INSTRUMEN.BOBOT_ESSAY], []),
      totalBobotMentah: Number(r[COL_INSTRUMEN.TOTAL_BOBOT]) || 0,
      status: cleanStr_(r[COL_INSTRUMEN.STATUS]) || 'AKTIF',
      dibuatPada: cleanStr_(r[COL_INSTRUMEN.DIBUAT]),
      jumlahTerkoreksi: st.count,
      totalSiswaKelas: siswaCountByKelas[klsId] || 0,
      rataRata: st.count > 0 ? Math.round((st.sum / st.count) * 100) / 100 : 0
    };

    if (idKelas && item.idKelas !== idKelas) continue;
    if (idMapel && item.idMapel !== idMapel) continue;
    if (statusFilter && item.status !== statusFilter) continue;
    if (search) {
      var hay = (item.judulUjian + ' ' + item.namaMapel + ' ' + item.namaKelas + ' ' + item.namaGuru + ' ' + item.idInstrumen).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    list.push(item);
  }
  list.reverse();
  if (params.exportAll) {
    return { ok: true, data: { items: list, total: list.length, page: 1, limit: list.length || 1, totalPages: 1 } };
  }
  return { ok: true, data: paginateArray_(list, params.page, params.limit) };
}

function saveInstrumen(token, payload) {
  var user = requireAuth_(token);
  payload = payload || {};
  var idInstrumen = cleanStr_(payload.idInstrumen);
  var judulUjian = cleanStr_(payload.judulUjian);
  var idMapel = cleanStr_(payload.idMapel);
  var idKelas = cleanStr_(payload.idKelas);
  var kkm = Math.max(0, Math.min(100, Number(payload.kkm) || 75));
  var jumlahPg = Math.max(0, Math.min(200, parseInt(payload.jumlahPg, 10) || 0));
  var opsiPg = parseInt(payload.opsiPg, 10) === 4 ? 4 : 5;
  var jumlahEssay = Math.max(0, Math.min(50, parseInt(payload.jumlahEssay, 10) || 0));
  var status = cleanStr_(payload.status) === 'ARSIP' ? 'ARSIP' : 'AKTIF';

  if (!judulUjian || !idMapel || !idKelas) {
    return { ok: false, message: 'Judul Ujian, Mata Pelajaran, dan Kelas wajib diisi.' };
  }
  if (jumlahPg + jumlahEssay <= 0) {
    return { ok: false, message: 'Instrumen minimal harus memiliki 1 soal PG atau 1 soal Essay.' };
  }

  var allowedLetters = opsiPg === 4 ? ['A', 'B', 'C', 'D'] : ['A', 'B', 'C', 'D', 'E'];
  var rawKunci = Array.isArray(payload.kunciPg) ? payload.kunciPg : [];
  var rawBobotPg = Array.isArray(payload.bobotPg) ? payload.bobotPg : [];
  var rawBobotEssay = Array.isArray(payload.bobotEssay) ? payload.bobotEssay : [];

  var kunciPg = [];
  var bobotPg = [];
  var totalBobot = 0;

  for (var i = 0; i < jumlahPg; i++) {
    var k = cleanStr_(rawKunci[i]).toUpperCase();
    if (allowedLetters.indexOf(k) === -1) {
      return { ok: false, message: 'Kunci jawaban PG nomor ' + (i + 1) + ' belum dipilih atau tidak valid.' };
    }
    var w = Number(rawBobotPg[i]);
    if (isNaN(w) || w <= 0) {
      return { ok: false, message: 'Bobot PG nomor ' + (i + 1) + ' harus lebih besar dari 0.' };
    }
    kunciPg.push(k);
    bobotPg.push(Math.round(w * 100) / 100);
    totalBobot += w;
  }

  var bobotEssay = [];
  for (var j = 0; j < jumlahEssay; j++) {
    var we = Number(rawBobotEssay[j]);
    if (isNaN(we) || we <= 0) {
      return { ok: false, message: 'Bobot maksimal Essay nomor ' + (j + 1) + ' harus lebih besar dari 0.' };
    }
    bobotEssay.push(Math.round(we * 100) / 100);
    totalBobot += we;
  }

  totalBobot = Math.round(totalBobot * 100) / 100;
  if (totalBobot <= 0) {
    return { ok: false, message: 'Total bobot instrumen harus lebih besar dari 0.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Instrumen');
    var rows = readSheetRows_('Instrumen');

    if (idInstrumen) {
      var editIdx = -1;
      for (var r = 0; r < rows.length; r++) {
        if (cleanStr_(rows[r][COL_INSTRUMEN.ID]) === idInstrumen) {
          editIdx = r;
          break;
        }
      }
      if (editIdx === -1) return { ok: false, message: 'Instrumen tidak ditemukan.' };
      var ownerId = cleanStr_(rows[editIdx][COL_INSTRUMEN.ID_GURU]);
      if (user.role !== 'ADMIN' && ownerId !== user.idUser) {
        return { ok: false, message: 'Anda tidak berhak mengubah instrumen milik guru lain.' };
      }
      sheet.getRange(editIdx + 2, 1, 1, 15).setValues([
        [
          idInstrumen,
          judulUjian,
          idMapel,
          idKelas,
          ownerId,
          kkm,
          jumlahPg,
          opsiPg,
          jumlahEssay,
          JSON.stringify(kunciPg),
          JSON.stringify(bobotPg),
          JSON.stringify(bobotEssay),
          totalBobot,
          status,
          cleanStr_(rows[editIdx][COL_INSTRUMEN.DIBUAT])
        ]
      ]);
      invalidateSheetCache_(['Instrumen']);
      return { ok: true, message: 'Instrumen berhasil diperbarui.', idInstrumen: idInstrumen };
    } else {
      var newId = generateNextId_(sheet, 'INS', COL_INSTRUMEN.ID);
      sheet.appendRow([
        newId,
        judulUjian,
        idMapel,
        idKelas,
        user.idUser,
        kkm,
        jumlahPg,
        opsiPg,
        jumlahEssay,
        JSON.stringify(kunciPg),
        JSON.stringify(bobotPg),
        JSON.stringify(bobotEssay),
        totalBobot,
        status,
        new Date().toISOString()
      ]);
      invalidateSheetCache_(['Instrumen']);
      return { ok: true, message: 'Instrumen baru berhasil dibuat.', idInstrumen: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function duplicateInstrumen(token, idInstrumen) {
  var user = requireAuth_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Instrumen');
    var rows = readSheetRows_('Instrumen');
    for (var i = 0; i < rows.length; i++) {
      if (cleanStr_(rows[i][COL_INSTRUMEN.ID]) === cleanStr_(idInstrumen)) {
        var r = rows[i];
        if (user.role !== 'ADMIN' && cleanStr_(r[COL_INSTRUMEN.ID_GURU]) !== user.idUser) {
          return { ok: false, message: 'Akses ditolak.' };
        }
        var newId = generateNextId_(sheet, 'INS', COL_INSTRUMEN.ID);
        sheet.appendRow([
          newId,
          cleanStr_(r[COL_INSTRUMEN.JUDUL]) + ' (Salinan)',
          r[COL_INSTRUMEN.ID_MAPEL],
          r[COL_INSTRUMEN.ID_KELAS],
          user.idUser,
          r[COL_INSTRUMEN.KKM],
          r[COL_INSTRUMEN.JML_PG],
          r[COL_INSTRUMEN.OPSI_PG],
          r[COL_INSTRUMEN.JML_ESSAY],
          r[COL_INSTRUMEN.KUNCI_PG],
          r[COL_INSTRUMEN.BOBOT_PG],
          r[COL_INSTRUMEN.BOBOT_ESSAY],
          r[COL_INSTRUMEN.TOTAL_BOBOT],
          'AKTIF',
          new Date().toISOString()
        ]);
        invalidateSheetCache_(['Instrumen']);
        return { ok: true, message: 'Instrumen berhasil diduplikasi.', idInstrumen: newId };
      }
    }
    return { ok: false, message: 'Instrumen tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// KOREKSI CEPAT & PASTE MASSAL EXCEL
// ============================================================================

function findInstrumenById_(idInstrumen, user) {
  var rows = readSheetRows_('Instrumen');
  for (var i = 0; i < rows.length; i++) {
    if (cleanStr_(rows[i][COL_INSTRUMEN.ID]) === cleanStr_(idInstrumen)) {
      var r = rows[i];
      var idGuru = cleanStr_(r[COL_INSTRUMEN.ID_GURU]);
      if (user && user.role !== 'ADMIN' && idGuru !== user.idUser) {
        throw new Error('FORBIDDEN: Anda tidak memiliki akses ke instrumen guru lain.');
      }
      return {
        idInstrumen: cleanStr_(r[COL_INSTRUMEN.ID]),
        judulUjian: cleanStr_(r[COL_INSTRUMEN.JUDUL]),
        idMapel: cleanStr_(r[COL_INSTRUMEN.ID_MAPEL]),
        idKelas: cleanStr_(r[COL_INSTRUMEN.ID_KELAS]),
        idGuru: idGuru,
        kkm: Number(r[COL_INSTRUMEN.KKM]) || 75,
        jumlahPg: Number(r[COL_INSTRUMEN.JML_PG]) || 0,
        opsiPg: Number(r[COL_INSTRUMEN.OPSI_PG]) || 5,
        jumlahEssay: Number(r[COL_INSTRUMEN.JML_ESSAY]) || 0,
        kunciPg: safeJsonParse_(r[COL_INSTRUMEN.KUNCI_PG], []),
        bobotPg: safeJsonParse_(r[COL_INSTRUMEN.BOBOT_PG], []),
        bobotEssay: safeJsonParse_(r[COL_INSTRUMEN.BOBOT_ESSAY], []),
        totalBobotMentah: Number(r[COL_INSTRUMEN.TOTAL_BOBOT]) || 100,
        status: cleanStr_(r[COL_INSTRUMEN.STATUS])
      };
    }
  }
  return null;
}

function getKoreksiWorkspace(token, idInstrumen) {
  var user = requireAuth_(token);
  var ins = findInstrumenById_(idInstrumen, user);
  if (!ins) return { ok: false, message: 'Instrumen tidak ditemukan.' };

  var kelasRows = readSheetRows_('Kelas');
  var namaKelas = '-';
  for (var k = 0; k < kelasRows.length; k++) {
    if (cleanStr_(kelasRows[k][COL_KELAS.ID]) === ins.idKelas) {
      namaKelas = cleanStr_(kelasRows[k][COL_KELAS.NAMA]);
      break;
    }
  }
  var mapelRows = readSheetRows_('Mapel');
  var namaMapel = '-';
  for (var m = 0; m < mapelRows.length; m++) {
    if (cleanStr_(mapelRows[m][COL_MAPEL.ID]) === ins.idMapel) {
      namaMapel = cleanStr_(mapelRows[m][COL_MAPEL.NAMA]);
      break;
    }
  }
  ins.namaKelas = namaKelas;
  ins.namaMapel = namaMapel;

  var hasilRows = readSheetRows_('HasilKoreksi');
  var hasilMap = {};
  for (var h = 0; h < hasilRows.length; h++) {
    if (cleanStr_(hasilRows[h][COL_HASIL.ID_INSTRUMEN]) === ins.idInstrumen) {
      var sid = cleanStr_(hasilRows[h][COL_HASIL.ID_SISWA]);
      hasilMap[sid] = {
        idHasil: cleanStr_(hasilRows[h][COL_HASIL.ID]),
        jawabanPg: safeJsonParse_(hasilRows[h][COL_HASIL.JAWABAN_PG], []),
        skorEssay: safeJsonParse_(hasilRows[h][COL_HASIL.SKOR_ESSAY], []),
        benarPg: Number(hasilRows[h][COL_HASIL.BENAR_PG]) || 0,
        skorPgMentah: Number(hasilRows[h][COL_HASIL.SKOR_PG_MENTAH]) || 0,
        skorEssayMentah: Number(hasilRows[h][COL_HASIL.SKOR_ESSAY_MENTAH]) || 0,
        nilaiAkhir: Number(hasilRows[h][COL_HASIL.NILAI_AKHIR]) || 0,
        statusTuntas: cleanStr_(hasilRows[h][COL_HASIL.STATUS_TUNTAS]),
        catatan: cleanStr_(hasilRows[h][COL_HASIL.CATATAN]),
        dikoreksiPada: cleanStr_(hasilRows[h][COL_HASIL.DIKOREKSI])
      };
    }
  }

  var siswaRows = readSheetRows_('Siswa');
  var students = [];
  for (var s = 0; s < siswaRows.length; s++) {
    var sr = siswaRows[s];
    var sId = cleanStr_(sr[COL_SISWA.ID]);
    var sKelas = cleanStr_(sr[COL_SISWA.ID_KELAS]);
    var sStatus = cleanStr_(sr[COL_SISWA.STATUS]);
    if (sKelas === ins.idKelas && (sStatus === 'AKTIF' || hasilMap[sId])) {
      students.push({
        idSiswa: sId,
        nis: cleanStr_(sr[COL_SISWA.NIS]),
        namaSiswa: cleanStr_(sr[COL_SISWA.NAMA]),
        jenisKelamin: cleanStr_(sr[COL_SISWA.JK]),
        hasil: hasilMap[sId] || null
      });
    }
  }

  students.sort(function (a, b) {
    return a.namaSiswa.localeCompare(b.namaSiswa);
  });

  return {
    ok: true,
    instrumen: ins,
    students: students
  };
}

function computeScore_(ins, jawabanPgInput, skorEssayInput) {
  var jPg = [];
  var benarPg = 0;
  var skorPgMentah = 0;
  for (var i = 0; i < ins.jumlahPg; i++) {
    var ans = cleanStr_(jawabanPgInput && jawabanPgInput[i]).toUpperCase();
    jPg.push(ans);
    if (ans && ans === cleanStr_(ins.kunciPg[i]).toUpperCase()) {
      benarPg++;
      skorPgMentah += Number(ins.bobotPg[i]) || 0;
    }
  }

  var sEssay = [];
  var skorEssayMentah = 0;
  for (var j = 0; j < ins.jumlahEssay; j++) {
    var maxW = Number(ins.bobotEssay[j]) || 0;
    var val = Number(skorEssayInput && skorEssayInput[j]);
    if (isNaN(val) || val < 0) val = 0;
    if (val > maxW) val = maxW;
    val = Math.round(val * 100) / 100;
    sEssay.push(val);
    skorEssayMentah += val;
  }

  skorPgMentah = Math.round(skorPgMentah * 100) / 100;
  skorEssayMentah = Math.round(skorEssayMentah * 100) / 100;
  var totalMentah = skorPgMentah + skorEssayMentah;
  var maxTotal = Number(ins.totalBobotMentah) || 1;
  var nilaiAkhir = Math.round((totalMentah / maxTotal) * 100 * 100) / 100;
  if (nilaiAkhir > 100) nilaiAkhir = 100;
  if (nilaiAkhir < 0) nilaiAkhir = 0;

  var statusTuntas = nilaiAkhir >= ins.kkm ? 'TUNTAS' : 'BELUM';

  return {
    jawabanPg: jPg,
    skorEssay: sEssay,
    benarPg: benarPg,
    skorPgMentah: skorPgMentah,
    skorEssayMentah: skorEssayMentah,
    nilaiAkhir: nilaiAkhir,
    statusTuntas: statusTuntas
  };
}

function saveHasilKoreksi(token, payload) {
  var user = requireAuth_(token);
  payload = payload || {};
  var idInstrumen = cleanStr_(payload.idInstrumen);
  var idSiswa = cleanStr_(payload.idSiswa);
  if (!idInstrumen || !idSiswa) {
    return { ok: false, message: 'Instrumen dan Siswa wajib dipilih.' };
  }

  var ins = findInstrumenById_(idInstrumen, user);
  if (!ins) return { ok: false, message: 'Instrumen tidak ditemukan.' };

  var calc = computeScore_(ins, payload.jawabanPg, payload.skorEssay);
  var catatan = cleanStr_(payload.catatan);
  var nowIso = new Date().toISOString();

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('HasilKoreksi');
    var rows = readSheetRows_('HasilKoreksi');
    var editIdx = -1;
    for (var i = 0; i < rows.length; i++) {
      if (
        cleanStr_(rows[i][COL_HASIL.ID_INSTRUMEN]) === idInstrumen &&
        cleanStr_(rows[i][COL_HASIL.ID_SISWA]) === idSiswa
      ) {
        editIdx = i;
        break;
      }
    }

    var idHasil = '';
    if (editIdx !== -1) {
      idHasil = cleanStr_(rows[editIdx][COL_HASIL.ID]);
      sheet.getRange(editIdx + 2, 1, 1, 13).setValues([
        [
          idHasil,
          idInstrumen,
          idSiswa,
          ins.idGuru,
          JSON.stringify(calc.jawabanPg),
          JSON.stringify(calc.skorEssay),
          calc.benarPg,
          calc.skorPgMentah,
          calc.skorEssayMentah,
          calc.nilaiAkhir,
          calc.statusTuntas,
          catatan,
          nowIso
        ]
      ]);
    } else {
      idHasil = generateNextId_(sheet, 'KRS', COL_HASIL.ID);
      sheet.appendRow([
        idHasil,
        idInstrumen,
        idSiswa,
        ins.idGuru,
        JSON.stringify(calc.jawabanPg),
        JSON.stringify(calc.skorEssay),
        calc.benarPg,
        calc.skorPgMentah,
        calc.skorEssayMentah,
        calc.nilaiAkhir,
        calc.statusTuntas,
        catatan,
        nowIso
      ]);
    }

    calc.idHasil = idHasil;
    calc.catatan = catatan;
    calc.dikoreksiPada = nowIso;
    invalidateSheetCache_(['HasilKoreksi']);

    return { ok: true, message: 'Nilai siswa berhasil disimpan (' + calc.nilaiAkhir + ').', hasil: calc };
  } finally {
    lock.releaseLock();
  }
}

function bulkSaveHasilKoreksi(token, idInstrumen, items) {
  var user = requireAuth_(token);
  if (!items || !items.length) return { ok: false, message: 'Data koreksi massal kosong.' };

  var ins = findInstrumenById_(idInstrumen, user);
  if (!ins) return { ok: false, message: 'Instrumen tidak ditemukan.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sheet = getSheet_('HasilKoreksi');
    var rows = readSheetRows_('HasilKoreksi');
    var existingRowBySiswa = {};
    for (var r = 0; r < rows.length; r++) {
      if (cleanStr_(rows[r][COL_HASIL.ID_INSTRUMEN]) === ins.idInstrumen) {
        existingRowBySiswa[cleanStr_(rows[r][COL_HASIL.ID_SISWA])] = {
          rowIndex: r,
          idHasil: cleanStr_(rows[r][COL_HASIL.ID])
        };
      }
    }

    var nowIso = new Date().toISOString();
    var toAppend = [];
    var updated = 0;

    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      var sid = cleanStr_(item.idSiswa);
      if (!sid) continue;
      var calc = computeScore_(ins, item.jawabanPg, item.skorEssay);
      var catatan = cleanStr_(item.catatan);

      if (existingRowBySiswa[sid]) {
        var info = existingRowBySiswa[sid];
        sheet.getRange(info.rowIndex + 2, 1, 1, 13).setValues([
          [
            info.idHasil,
            ins.idInstrumen,
            sid,
            ins.idGuru,
            JSON.stringify(calc.jawabanPg),
            JSON.stringify(calc.skorEssay),
            calc.benarPg,
            calc.skorPgMentah,
            calc.skorEssayMentah,
            calc.nilaiAkhir,
            calc.statusTuntas,
            catatan,
            nowIso
          ]
        ]);
        updated++;
      } else {
        toAppend.push({
          idSiswa: sid,
          calc: calc,
          catatan: catatan
        });
      }
    }

    if (toAppend.length > 0) {
      var ids = generateBatchIds_(sheet, 'KRS', COL_HASIL.ID, toAppend.length);
      var values = [];
      for (var k = 0; k < toAppend.length; k++) {
        var c = toAppend[k].calc;
        values.push([
          ids[k],
          ins.idInstrumen,
          toAppend[k].idSiswa,
          ins.idGuru,
          JSON.stringify(c.jawabanPg),
          JSON.stringify(c.skorEssay),
          c.benarPg,
          c.skorPgMentah,
          c.skorEssayMentah,
          c.nilaiAkhir,
          c.statusTuntas,
          toAppend[k].catatan,
          nowIso
        ]);
      }
      sheet.getRange(sheet.getLastRow() + 1, 1, values.length, 13).setValues(values);
    }
    invalidateSheetCache_(['HasilKoreksi']);

    return {
      ok: true,
      inserted: toAppend.length,
      updated: updated,
      message: 'Koreksi massal selesai: ' + toAppend.length + ' baru, ' + updated + ' diperbarui.'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// DASHBOARD & REKAP + ANALISIS BUTIR SOAL
// ============================================================================

function getDashboardSummary(token, filterRange) {
  var user = requireAuth_(token);
  return buildDashboardSummaryForUser_(user, filterRange);
}

function buildDashboardSummaryForUser_(user, filterRange) {
  var isMonthOnly = cleanStr_(filterRange) === 'MONTH';
  var currentYm = Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM');

  var usersRows = readSheetRows_('Users');
  var kelasRows = readSheetRows_('Kelas');
  var mapelRows = readSheetRows_('Mapel');
  var siswaRows = readSheetRows_('Siswa');
  var insRows = readSheetRows_('Instrumen');
  var hasilRows = readSheetRows_('HasilKoreksi');

  var activeUsers = 0;
  var userMap = {};
  for (var u = 0; u < usersRows.length; u++) {
    userMap[cleanStr_(usersRows[u][COL_USER.ID])] = cleanStr_(usersRows[u][COL_USER.NAMA]);
    if (cleanStr_(usersRows[u][COL_USER.STATUS]) === 'AKTIF') activeUsers++;
  }

  var activeKelas = 0;
  var kelasMap = {};
  for (var k = 0; k < kelasRows.length; k++) {
    kelasMap[cleanStr_(kelasRows[k][COL_KELAS.ID])] = cleanStr_(kelasRows[k][COL_KELAS.NAMA]);
    if (cleanStr_(kelasRows[k][COL_KELAS.STATUS]) === 'AKTIF') activeKelas++;
  }

  var activeMapel = 0;
  var mapelMap = {};
  for (var m = 0; m < mapelRows.length; m++) {
    mapelMap[cleanStr_(mapelRows[m][COL_MAPEL.ID])] = cleanStr_(mapelRows[m][COL_MAPEL.NAMA]);
    if (cleanStr_(mapelRows[m][COL_MAPEL.STATUS]) === 'AKTIF') activeMapel++;
  }

  var activeSiswa = 0;
  var siswaMap = {};
  for (var s = 0; s < siswaRows.length; s++) {
    siswaMap[cleanStr_(siswaRows[s][COL_SISWA.ID])] = {
      nama: cleanStr_(siswaRows[s][COL_SISWA.NAMA]),
      kelas: cleanStr_(siswaRows[s][COL_SISWA.NAMA_KELAS])
    };
    if (cleanStr_(siswaRows[s][COL_SISWA.STATUS]) === 'AKTIF') activeSiswa++;
  }

  var visibleInsIds = {};
  var insMap = {};
  var instrumenAktif = 0;
  for (var i = 0; i < insRows.length; i++) {
    var ir = insRows[i];
    var owner = cleanStr_(ir[COL_INSTRUMEN.ID_GURU]);
    if (user.role !== 'ADMIN' && owner !== user.idUser) continue;
    var iid = cleanStr_(ir[COL_INSTRUMEN.ID]);
    visibleInsIds[iid] = true;
    insMap[iid] = {
      judul: cleanStr_(ir[COL_INSTRUMEN.JUDUL]),
      mapel: mapelMap[cleanStr_(ir[COL_INSTRUMEN.ID_MAPEL])] || '-',
      kelas: kelasMap[cleanStr_(ir[COL_INSTRUMEN.ID_KELAS])] || '-'
    };
    if (cleanStr_(ir[COL_INSTRUMEN.STATUS]) === 'AKTIF') instrumenAktif++;
  }

  var totalKoreksi = 0;
  var totalTuntas = 0;
  var sumNilai = 0;
  var recent = [];

  for (var h = hasilRows.length - 1; h >= 0; h--) {
    var hr = hasilRows[h];
    var hInsId = cleanStr_(hr[COL_HASIL.ID_INSTRUMEN]);
    if (!visibleInsIds[hInsId]) continue;

    var dt = cleanStr_(hr[COL_HASIL.DIKOREKSI]);
    if (isMonthOnly && dt.indexOf(currentYm) !== 0) continue;

    var nilai = Number(hr[COL_HASIL.NILAI_AKHIR]) || 0;
    var statusTuntas = cleanStr_(hr[COL_HASIL.STATUS_TUNTAS]);
    totalKoreksi++;
    sumNilai += nilai;
    if (statusTuntas === 'TUNTAS') totalTuntas++;

    if (recent.length < 6) {
      var sInfo = siswaMap[cleanStr_(hr[COL_HASIL.ID_SISWA])] || { nama: '-', kelas: '-' };
      var iInfo = insMap[hInsId] || { judul: '-', mapel: '-', kelas: '-' };
      recent.push({
        idHasil: cleanStr_(hr[COL_HASIL.ID]),
        namaSiswa: sInfo.nama,
        namaKelas: iInfo.kelas,
        judulUjian: iInfo.judul,
        namaMapel: iInfo.mapel,
        nilaiAkhir: nilai,
        statusTuntas: statusTuntas,
        dikoreksiPada: dt
      });
    }
  }

  var avgNilai = totalKoreksi > 0 ? Math.round((sumNilai / totalKoreksi) * 10) / 10 : 0;
  var persenTuntas = totalKoreksi > 0 ? Math.round((totalTuntas / totalKoreksi) * 1000) / 10 : 0;

  return {
    ok: true,
    summary: {
      totalKoreksi: totalKoreksi,
      persenTuntas: persenTuntas,
      totalTuntas: totalTuntas,
      rataRataNilai: avgNilai,
      instrumenAktif: instrumenAktif,
      totalSiswa: activeSiswa,
      totalKelas: activeKelas,
      totalMapel: activeMapel,
      totalUsers: activeUsers
    },
    recent: recent
  };
}

function getRekapDanAnalisis(token, params) {
  var user = requireAuth_(token);
  params = params || {};
  var idInstrumen = cleanStr_(params.idInstrumen);
  var statusTuntasFilter = cleanStr_(params.statusTuntas);
  var search = cleanStr_(params.search).toLowerCase();
  var exportAll = Boolean(params.exportAll);

  // Daftar instrumen yang berhak diakses user
  var insListRes = getInstrumen(token, { page: 1, limit: 100 });
  var availableInstruments = insListRes.data.items;

  if (!idInstrumen && availableInstruments.length > 0) {
    idInstrumen = availableInstruments[0].idInstrumen;
  }

  if (!idInstrumen) {
    return {
      ok: true,
      instruments: [],
      selectedInstrumen: null,
      stats: { count: 0, avg: 0, max: 0, min: 0, tuntas: 0, belum: 0 },
      analisisPg: [],
      analisisEssay: [],
      data: paginateArray_([], 1, 20)
    };
  }

  var ins = findInstrumenById_(idInstrumen, user);
  if (!ins) {
    return { ok: false, message: 'Instrumen tidak ditemukan.' };
  }

  // Enrich kelas & mapel
  for (var ai = 0; ai < availableInstruments.length; ai++) {
    if (availableInstruments[ai].idInstrumen === ins.idInstrumen) {
      ins.namaKelas = availableInstruments[ai].namaKelas;
      ins.namaMapel = availableInstruments[ai].namaMapel;
      ins.namaGuru = availableInstruments[ai].namaGuru;
      break;
    }
  }

  var siswaRows = readSheetRows_('Siswa');
  var siswaMap = {};
  for (var s = 0; s < siswaRows.length; s++) {
    siswaMap[cleanStr_(siswaRows[s][COL_SISWA.ID])] = {
      nis: cleanStr_(siswaRows[s][COL_SISWA.NIS]),
      namaSiswa: cleanStr_(siswaRows[s][COL_SISWA.NAMA]),
      jenisKelamin: cleanStr_(siswaRows[s][COL_SISWA.JK])
    };
  }

  var hasilRows = readSheetRows_('HasilKoreksi');
  var allRecords = [];
  var sumNilai = 0;
  var maxNilai = 0;
  var minNilai = 100;
  var countTuntas = 0;

  var pgCorrectCounts = [];
  for (var p = 0; p < ins.jumlahPg; p++) pgCorrectCounts.push(0);
  var essaySumScores = [];
  for (var e = 0; e < ins.jumlahEssay; e++) essaySumScores.push(0);

  for (var h = 0; h < hasilRows.length; h++) {
    var r = hasilRows[h];
    if (cleanStr_(r[COL_HASIL.ID_INSTRUMEN]) !== ins.idInstrumen) continue;

    var sid = cleanStr_(r[COL_HASIL.ID_SISWA]);
    var sInfo = siswaMap[sid] || { nis: '-', namaSiswa: 'Siswa Terhapus', jenisKelamin: '-' };
    var jPg = safeJsonParse_(r[COL_HASIL.JAWABAN_PG], []);
    var sEssay = safeJsonParse_(r[COL_HASIL.SKOR_ESSAY], []);
    var nilai = Number(r[COL_HASIL.NILAI_AKHIR]) || 0;
    var st = cleanStr_(r[COL_HASIL.STATUS_TUNTAS]);

    sumNilai += nilai;
    if (nilai > maxNilai) maxNilai = nilai;
    if (nilai < minNilai) minNilai = nilai;
    if (st === 'TUNTAS') countTuntas++;

    var pgSalah = [];
    for (var pi = 0; pi < ins.jumlahPg; pi++) {
      if (cleanStr_(jPg[pi]).toUpperCase() === cleanStr_(ins.kunciPg[pi]).toUpperCase()) {
        pgCorrectCounts[pi]++;
      } else {
        pgSalah.push(pi + 1);
      }
    }
    for (var ei = 0; ei < ins.jumlahEssay; ei++) {
      essaySumScores[ei] += Number(sEssay[ei]) || 0;
    }

    var rec = {
      idHasil: cleanStr_(r[COL_HASIL.ID]),
      idSiswa: sid,
      nis: sInfo.nis,
      namaSiswa: sInfo.namaSiswa,
      benarPg: Number(r[COL_HASIL.BENAR_PG]) || 0,
      pgSalah: pgSalah,
      skorPgMentah: Number(r[COL_HASIL.SKOR_PG_MENTAH]) || 0,
      skorEssayMentah: Number(r[COL_HASIL.SKOR_ESSAY_MENTAH]) || 0,
      nilaiAkhir: nilai,
      statusTuntas: st,
      catatan: cleanStr_(r[COL_HASIL.CATATAN]),
      dikoreksiPada: cleanStr_(r[COL_HASIL.DIKOREKSI]),
      jawabanPg: jPg,
      skorEssay: sEssay
    };

    if (statusTuntasFilter && rec.statusTuntas !== statusTuntasFilter) continue;
    if (search) {
      var hay = (rec.nis + ' ' + rec.namaSiswa + ' ' + rec.idHasil).toLowerCase();
      if (hay.indexOf(search) === -1) continue;
    }
    allRecords.push(rec);
  }

  allRecords.sort(function (a, b) {
    return b.nilaiAkhir - a.nilaiAkhir;
  });

  // Total responden murni (sebelum filter search/status) untuk analisis butir soal
  var totalResponden = 0;
  for (var hr = 0; hr < hasilRows.length; hr++) {
    if (cleanStr_(hasilRows[hr][COL_HASIL.ID_INSTRUMEN]) === ins.idInstrumen) totalResponden++;
  }

  var analisisPg = [];
  for (var ap = 0; ap < ins.jumlahPg; ap++) {
    var pct = totalResponden > 0 ? Math.round((pgCorrectCounts[ap] / totalResponden) * 1000) / 10 : 0;
    var kategori = pct >= 70 ? 'Mudah' : pct >= 35 ? 'Sedang' : 'Sukar';
    analisisPg.push({
      nomor: ap + 1,
      kunci: ins.kunciPg[ap],
      bobot: ins.bobotPg[ap],
      jumlahBenar: pgCorrectCounts[ap],
      persenBenar: pct,
      kategori: kategori
    });
  }

  var analisisEssay = [];
  for (var ae = 0; ae < ins.jumlahEssay; ae++) {
    var maxW = Number(ins.bobotEssay[ae]) || 1;
    var avgE = totalResponden > 0 ? Math.round((essaySumScores[ae] / totalResponden) * 100) / 100 : 0;
    var pctE = Math.round((avgE / maxW) * 1000) / 10;
    analisisEssay.push({
      nomor: (ins.jumlahPg || 0) + ae + 1,
      bobotMaks: maxW,
      rataSkor: avgE,
      persenCapaian: pctE
    });
  }

  var paged = exportAll
    ? { items: allRecords, total: allRecords.length, page: 1, limit: allRecords.length || 1, totalPages: 1 }
    : paginateArray_(allRecords, params.page, params.limit || 20);

  return {
    ok: true,
    instruments: availableInstruments,
    selectedInstrumen: ins,
    stats: {
      count: totalResponden,
      avg: totalResponden > 0 ? Math.round((sumNilai / totalResponden) * 100) / 100 : 0,
      max: totalResponden > 0 ? maxNilai : 0,
      min: totalResponden > 0 ? minNilai : 0,
      tuntas: countTuntas,
      belum: totalResponden - countTuntas
    },
    analisisPg: analisisPg,
    analisisEssay: analisisEssay,
    data: paged
  };
}

function getRekapExcelByKelas(token, params) {
  var user = requireAuth_(token);
  params = params || {};
  var scope = cleanStr_(params.scope) || 'CURRENT';
  var idInstrumen = cleanStr_(params.idInstrumen);

  var insRes = buildInstrumenListForUser_(user, { page: 1, limit: 200 }, null);
  var available = (insRes && insRes.data && insRes.data.items) || [];
  if (!available.length) {
    return { ok: false, message: 'Belum ada instrumen ujian untuk diekspor.' };
  }

  var targetInstruments = [];
  if (scope === 'CURRENT' && idInstrumen) {
    for (var i = 0; i < available.length; i++) {
      if (available[i].idInstrumen === idInstrumen) {
        targetInstruments.push(available[i]);
        break;
      }
    }
  } else {
    targetInstruments = available.slice();
  }

  if (!targetInstruments.length) {
    return { ok: false, message: 'Instrumen yang dipilih tidak ditemukan.' };
  }

  var siswaRows = readSheetRows_('Siswa');
  var siswaById = {};
  var activeSiswaByKelas = {};
  for (var s = 0; s < siswaRows.length; s++) {
    var sr = siswaRows[s];
    var sId = cleanStr_(sr[COL_SISWA.ID]);
    var sKls = cleanStr_(sr[COL_SISWA.ID_KELAS]);
    var sObj = {
      idSiswa: sId,
      nis: cleanStr_(sr[COL_SISWA.NIS]),
      namaSiswa: cleanStr_(sr[COL_SISWA.NAMA]),
      status: cleanStr_(sr[COL_SISWA.STATUS]) || 'AKTIF'
    };
    siswaById[sId] = sObj;
    if (sObj.status === 'AKTIF') {
      if (!activeSiswaByKelas[sKls]) activeSiswaByKelas[sKls] = [];
      activeSiswaByKelas[sKls].push(sObj);
    }
  }

  var hasilRows = readSheetRows_('HasilKoreksi');
  var hasilByIns = {};
  for (var h = 0; h < hasilRows.length; h++) {
    var hr = hasilRows[h];
    var hIns = cleanStr_(hr[COL_HASIL.ID_INSTRUMEN]);
    var hSid = cleanStr_(hr[COL_HASIL.ID_SISWA]);
    if (!hasilByIns[hIns]) hasilByIns[hIns] = {};
    hasilByIns[hIns][hSid] = hr;
  }

  var sheets = [];
  for (var t = 0; t < targetInstruments.length; t++) {
    var ins = targetInstruments[t];
    var classStudents = (activeSiswaByKelas[ins.idKelas] || []).slice();
    var seenIds = {};
    for (var cs = 0; cs < classStudents.length; cs++) {
      seenIds[classStudents[cs].idSiswa] = true;
    }

    var insResults = hasilByIns[ins.idInstrumen] || {};
    var gradedIds = Object.keys(insResults);
    for (var g = 0; g < gradedIds.length; g++) {
      var gId = gradedIds[g];
      if (!seenIds[gId]) {
        seenIds[gId] = true;
        classStudents.push(siswaById[gId] || { idSiswa: gId, nis: '-', namaSiswa: 'Siswa Terhapus', status: 'NONAKTIF' });
      }
    }

    var rowsOut = [];
    for (var stIdx = 0; stIdx < classStudents.length; stIdx++) {
      var st = classStudents[stIdx];
      var resRow = insResults[st.idSiswa];
      if (resRow) {
        var jPg = safeJsonParse_(resRow[COL_HASIL.JAWABAN_PG], []);
        var pgSalah = [];
        for (var pi = 0; pi < ins.jumlahPg; pi++) {
          if (cleanStr_(jPg[pi]).toUpperCase() !== cleanStr_(ins.kunciPg[pi]).toUpperCase()) {
            pgSalah.push(pi + 1);
          }
        }
        rowsOut.push({
          nis: st.nis || '-',
          namaSiswa: st.namaSiswa,
          benarPg: Number(resRow[COL_HASIL.BENAR_PG]) || 0,
          pgSalah: pgSalah,
          skorPgMentah: Number(resRow[COL_HASIL.SKOR_PG_MENTAH]) || 0,
          skorEssayMentah: Number(resRow[COL_HASIL.SKOR_ESSAY_MENTAH]) || 0,
          nilaiAkhir: Number(resRow[COL_HASIL.NILAI_AKHIR]) || 0,
          statusTuntas: cleanStr_(resRow[COL_HASIL.STATUS_TUNTAS]),
          catatan: cleanStr_(resRow[COL_HASIL.CATATAN]),
          sudahKoreksi: true
        });
      } else {
        rowsOut.push({
          nis: st.nis || '-',
          namaSiswa: st.namaSiswa,
          benarPg: '',
          pgSalah: [],
          skorPgMentah: '',
          skorEssayMentah: '',
          nilaiAkhir: '',
          statusTuntas: 'BELUM DIKOREKSI',
          catatan: '',
          sudahKoreksi: false
        });
      }
    }

    sheets.push({
      idInstrumen: ins.idInstrumen,
      judulUjian: ins.judulUjian,
      namaKelas: ins.namaKelas,
      namaMapel: ins.namaMapel,
      kkm: ins.kkm,
      jumlahPg: ins.jumlahPg,
      jumlahEssay: ins.jumlahEssay,
      rows: rowsOut
    });
  }

  return { ok: true, sheets: sheets };
}
