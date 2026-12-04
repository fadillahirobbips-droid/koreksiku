/**
 * App KoreksiKu - setup.gs
 * Inisialisasi Database Google Sheets (Idempoten & Safe Migration)
 * - Nama tab TANPA karakter underscore (_)
 * - Tidak pernah menghapus atau menimpa data yang sudah ada
 * - Kolom baru ditambahkan di posisi paling kanan secara otomatis
 */

var SETUP_TIMEZONE = 'Asia/Jakarta';

/**
 * Helper hash password SHA-256 dengan salt (konsisten dengan code.gs)
 */
function setupHashPassword_(salt, plainPassword) {
  var raw = String(salt) + ':' + String(plainPassword);
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var hex = [];
  for (var i = 0; i < digest.length; i++) {
    var byteVal = digest[i] & 0xff;
    var hexStr = byteVal.toString(16);
    if (hexStr.length === 1) hexStr = '0' + hexStr;
    hex.push(hexStr);
  }
  return hex.join('');
}

/**
 * Definisi skema resmi seluruh tab Google Sheets.
 * JANGAN mengubah urutan kolom lama; tambahkan kolom baru di akhir array.
 */
function getSchemaDefinitions_() {
  return [
    {
      name: 'Users',
      headers: ['IdUser', 'Username', 'NamaLengkap', 'PasswordHash', 'Salt', 'Role', 'Status', 'DibuatPada']
    },
    {
      name: 'Kelas',
      headers: ['IdKelas', 'NamaKelas', 'Tingkat', 'WaliKelas', 'Status', 'DibuatPada']
    },
    {
      name: 'Mapel',
      headers: ['IdMapel', 'KodeMapel', 'NamaMapel', 'KkmDefault', 'Status', 'DibuatPada']
    },
    {
      name: 'Siswa',
      headers: ['IdSiswa', 'Nis', 'NamaSiswa', 'IdKelas', 'NamaKelasSnap', 'JenisKelamin', 'Status', 'DibuatPada']
    },
    {
      name: 'Instrumen',
      headers: [
        'IdInstrumen',
        'JudulUjian',
        'IdMapel',
        'IdKelas',
        'IdGuru',
        'Kkm',
        'JumlahPg',
        'OpsiPg',
        'JumlahEssay',
        'KunciPgJson',
        'BobotPgJson',
        'BobotEssayJson',
        'TotalBobotMentah',
        'Status',
        'DibuatPada'
      ]
    },
    {
      name: 'HasilKoreksi',
      headers: [
        'IdHasil',
        'IdInstrumen',
        'IdSiswa',
        'IdGuru',
        'JawabanPgJson',
        'SkorEssayJson',
        'BenarPg',
        'SkorPgMentah',
        'SkorEssayMentah',
        'NilaiAkhir',
        'StatusTuntas',
        'Catatan',
        'DikoreksiPada'
      ]
    }
  ];
}

/**
 * Jalankan fungsi ini pertama kali di editor Google Apps Script (atau otomatis saat pertama diakses).
 * Aman dijalankan berulang kali (Safe Migration).
 */
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Sheets.');
  }

  var schemas = getSchemaDefinitions_();
  var newlyCreatedMap = {};

  for (var i = 0; i < schemas.length; i++) {
    var def = schemas[i];
    var sheet = ss.getSheetByName(def.name);
    var isNew = false;

    if (!sheet) {
      sheet = ss.insertSheet(def.name);
      isNew = true;
    }

    var lastCol = sheet.getLastColumn();
    var lastRow = sheet.getLastRow();

    if (lastRow === 0 || lastCol === 0) {
      sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
      formatHeaderRow_(sheet, def.headers.length);
      isNew = true;
    } else if (lastCol < def.headers.length) {
      // Safe Migration: tambahkan kolom baru di posisi paling kanan tanpa menggeser kolom lama
      var missingCount = def.headers.length - lastCol;
      var missingHeaders = def.headers.slice(lastCol);
      sheet.getRange(1, lastCol + 1, 1, missingCount).setValues([missingHeaders]);
      formatHeaderRow_(sheet, def.headers.length);
    }

    if (isNew || sheet.getLastRow() <= 1) {
      newlyCreatedMap[def.name] = sheet;
    }
  }

  seedInitialDataIfEmpty_(newlyCreatedMap);

  return {
    success: true,
    message: 'Setup & Safe Migration database App KoreksiKu berhasil dijalankan.'
  };
}

function formatHeaderRow_(sheet, colCount) {
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#F3F3F1');
  headerRange.setFontColor('#111111');
  sheet.setFrozenRows(1);
}

/**
 * Mengisi data awal HANYA jika tab sheet benar-benar masih kosong (baru dibuat).
 */
function seedInitialDataIfEmpty_(emptySheets) {
  var nowIso = new Date().toISOString();
  var ym = Utilities.formatDate(new Date(), SETUP_TIMEZONE, 'yyyyMM');

  if (emptySheets['Users'] && emptySheets['Users'].getLastRow() <= 1) {
    var saltAdmin = Utilities.getUuid().slice(0, 8);
    var saltGuru = Utilities.getUuid().slice(0, 8);
    emptySheets['Users'].getRange(2, 1, 2, 8).setValues([
      [
        'USR-' + ym + '-001',
        'admin',
        'Administrator Utama',
        setupHashPassword_(saltAdmin, 'admin123'),
        saltAdmin,
        'ADMIN',
        'AKTIF',
        nowIso
      ],
      [
        'USR-' + ym + '-002',
        'guru1',
        'Guru Contoh',
        setupHashPassword_(saltGuru, 'guru123'),
        saltGuru,
        'USER',
        'AKTIF',
        nowIso
      ]
    ]);
  }

  if (emptySheets['Kelas'] && emptySheets['Kelas'].getLastRow() <= 1) {
    emptySheets['Kelas'].getRange(2, 1, 2, 6).setValues([
      ['KLS-' + ym + '-001', 'X IPA 1', '10', 'Budi Santoso, S.Pd', 'AKTIF', nowIso],
      ['KLS-' + ym + '-002', 'X IPA 2', '10', 'Siti Aminah, S.Pd', 'AKTIF', nowIso]
    ]);
  }

  if (emptySheets['Mapel'] && emptySheets['Mapel'].getLastRow() <= 1) {
    emptySheets['Mapel'].getRange(2, 1, 2, 6).setValues([
      ['MPL-' + ym + '-001', 'MTK', 'Matematika Wajib', 75, 'AKTIF', nowIso],
      ['MPL-' + ym + '-002', 'BIN', 'Bahasa Indonesia', 75, 'AKTIF', nowIso]
    ]);
  }

  if (emptySheets['Siswa'] && emptySheets['Siswa'].getLastRow() <= 1) {
    var klsId = 'KLS-' + ym + '-001';
    emptySheets['Siswa'].getRange(2, 1, 4, 8).setValues([
      ['SIS-' + ym + '-001', '2026001', 'Aulia Rahman', klsId, 'X IPA 1', 'L', 'AKTIF', nowIso],
      ['SIS-' + ym + '-002', '2026002', 'Nadia Putri', klsId, 'X IPA 1', 'P', 'AKTIF', nowIso],
      ['SIS-' + ym + '-003', '2026003', 'Rizky Pratama', klsId, 'X IPA 1', 'L', 'AKTIF', nowIso],
      ['SIS-' + ym + '-004', '2026004', 'Zahra Maulida', klsId, 'X IPA 1', 'P', 'AKTIF', nowIso]
    ]);
  }

  if (emptySheets['Instrumen'] && emptySheets['Instrumen'].getLastRow() <= 1) {
    // Contoh instrumen awal: 5 PG (bobot 2 per nomor = 10) + 2 Essay (bobot 15 & 25 = 40) -> Total mentah 50 -> Benar semua = 100
    emptySheets['Instrumen'].getRange(2, 1, 1, 15).setValues([
      [
        'INS-' + ym + '-001',
        'Latihan Awal Matematika',
        'MPL-' + ym + '-001',
        'KLS-' + ym + '-001',
        'USR-' + ym + '-001',
        75,
        5,
        5,
        2,
        JSON.stringify(['A', 'C', 'B', 'E', 'D']),
        JSON.stringify([2, 2, 2, 2, 2]),
        JSON.stringify([15, 25]),
        50,
        'AKTIF',
        nowIso
      ]
    ]);
  }
}
