/**
 * Skema sheet "Users" (baris 1 = header):
 * Email | Nama | Role | PaketPekerjaan | Status
 *
 * - PaketPekerjaan: daftar ID paket pekerjaan dipisah koma, kosong untuk
 *   role Superadmin/Admin MKI (akses penuh tidak butuh daftar eksplisit).
 * - Status: "Aktif" / "Nonaktif". User nonaktif diperlakukan seolah tidak
 *   terdaftar (akses ditolak).
 */

function getUsersSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    throw new Error('Sheet "' + SHEET_USERS + '" tidak ditemukan.');
  }
  return sheet;
}

function parsePaketList_(raw) {
  if (!raw) return [];
  return String(raw)
    .split(',')
    .map(function (id) { return id.trim(); })
    .filter(function (id) { return id.length > 0; });
}

function userSheetHeader_(sheet) {
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return {
    email: header.indexOf('Email'),
    nama: header.indexOf('Nama'),
    role: header.indexOf('Role'),
    paket: header.indexOf('PaketPekerjaan'),
    status: header.indexOf('Status')
  };
}

/**
 * Mengambil data user berdasarkan email. Mengembalikan null jika tidak ditemukan.
 */
function getUserByEmail(email) {
  var sheet = getUsersSheet_();
  var data = sheet.getDataRange().getValues();
  var col = userSheetHeader_(sheet);
  var target = String(email).trim().toLowerCase();

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[col.email]).trim().toLowerCase() === target) {
      return {
        rowIndex: i + 1,
        email: row[col.email],
        nama: row[col.nama],
        role: row[col.role],
        paketIds: parsePaketList_(row[col.paket]),
        status: row[col.status]
      };
    }
  }
  return null;
}

/**
 * Membuat user baru. Hanya boleh dipanggil oleh Superadmin/Admin MKI.
 * payload: { email, nama, role, paketIds: string[], status }
 * User dengan role "User" wajib memiliki minimal satu paketIds.
 */
function createUser(payload) {
  var actor = getCurrentUser();
  if (!actor || !isFullAccess(actor)) {
    throw new Error('Hanya Superadmin atau Admin MKI yang dapat membuat user.');
  }
  if (!payload || !payload.email || !payload.role) {
    throw new Error('Email dan Role wajib diisi.');
  }
  if (Object.keys(ROLE).map(function (k) { return ROLE[k]; }).indexOf(payload.role) === -1) {
    throw new Error('Role tidak valid: ' + payload.role);
  }
  if (payload.role === ROLE.USER && (!payload.paketIds || payload.paketIds.length === 0)) {
    throw new Error('User dengan role "User" wajib ditugaskan minimal satu Paket Pekerjaan.');
  }
  if (getUserByEmail(payload.email)) {
    throw new Error('User dengan email tersebut sudah terdaftar.');
  }

  var sheet = getUsersSheet_();
  sheet.appendRow([
    payload.email,
    payload.nama || '',
    payload.role,
    (payload.paketIds || []).join(', '),
    payload.status || 'Aktif'
  ]);
  return getUserByEmail(payload.email);
}

/**
 * Mengubah daftar paket pekerjaan yang ditugaskan ke seorang user.
 * Hanya boleh dipanggil oleh Superadmin/Admin MKI.
 */
function updateUserPaket(email, paketIds) {
  var actor = getCurrentUser();
  if (!actor || !isFullAccess(actor)) {
    throw new Error('Hanya Superadmin atau Admin MKI yang dapat mengubah penugasan Paket Pekerjaan.');
  }
  var user = getUserByEmail(email);
  if (!user) {
    throw new Error('User tidak ditemukan: ' + email);
  }

  var sheet = getUsersSheet_();
  var col = userSheetHeader_(sheet);
  sheet.getRange(user.rowIndex, col.paket + 1).setValue((paketIds || []).join(', '));
}

/**
 * Daftar seluruh user terdaftar. Hanya boleh dipanggil oleh Superadmin/Admin MKI.
 */
function listUsers() {
  var actor = getCurrentUser();
  if (!actor || !isFullAccess(actor)) {
    throw new Error('Hanya Superadmin atau Admin MKI yang dapat melihat daftar user.');
  }

  var sheet = getUsersSheet_();
  var data = sheet.getDataRange().getValues();
  var col = userSheetHeader_(sheet);
  data.shift();

  return data
    .filter(function (row) { return row[col.email]; })
    .map(function (row) {
      return {
        email: row[col.email],
        nama: row[col.nama],
        role: row[col.role],
        paketIds: parsePaketList_(row[col.paket]),
        status: row[col.status]
      };
    });
}
