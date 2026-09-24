/**
 * Lapisan otorisasi: menentukan user yang sedang login dan memvalidasi
 * apakah user tersebut boleh mengakses suatu Paket Pekerjaan.
 *
 * Prasyarat deployment (lihat appsscript.json):
 * - webapp.executeAs harus "USER_ACCESSING" agar Session.getActiveUser()
 *   mengembalikan akun yang sedang membuka halaman, bukan akun pemilik script.
 * - webapp.access harus dibatasi ke domain organisasi (mis. "DOMAIN"),
 *   karena Session.getActiveUser().getEmail() hanya terisi jika pengakses
 *   berada pada domain Google Workspace yang sama dengan pemilik script.
 */

function AccessDeniedError_(message) {
  this.name = 'AccessDeniedError';
  this.message = message;
}
AccessDeniedError_.prototype = Object.create(Error.prototype);

function getCurrentUserEmail_() {
  var email = Session.getActiveUser().getEmail();
  if (!email) {
    throw new AccessDeniedError_('Tidak dapat mengidentifikasi akun Google Anda. Pastikan Anda login dengan akun dinas.');
  }
  return email;
}

/**
 * Mengembalikan data user yang sedang login, atau null jika akun tidak
 * terdaftar / berstatus nonaktif.
 */
function getCurrentUser() {
  var email = getCurrentUserEmail_();
  var user = getUserByEmail(email);
  if (!user) return null;
  if (user.status && String(user.status).trim().toLowerCase() !== 'aktif') return null;
  return user;
}

function isFullAccess(user) {
  return !!user && FULL_ACCESS_ROLES.indexOf(user.role) !== -1;
}

function canAccessPaket(user, paketId) {
  if (!user) return false;
  if (isFullAccess(user)) return true;
  return user.paketIds.indexOf(String(paketId)) !== -1;
}

/**
 * Guard untuk dipanggil di awal setiap handler halaman yang menampilkan
 * data satu Paket Pekerjaan. Melempar AccessDeniedError_ jika tidak berhak.
 */
function requirePaketAccess(paketId) {
  var user = getCurrentUser();
  if (!user) {
    throw new AccessDeniedError_('Akun Anda belum terdaftar di sistem. Hubungi Superadmin untuk didaftarkan.');
  }
  if (!canAccessPaket(user, paketId)) {
    throw new AccessDeniedError_('Anda tidak memiliki akses ke Paket Pekerjaan ini.');
  }
  return user;
}

/**
 * Daftar ID paket pekerjaan yang boleh dilihat user pada halaman ringkasan
 * (dashboard / daftar). Superadmin & Admin MKI mendapat seluruh paket;
 * User hanya mendapat paket yang ditugaskan padanya.
 */
function getAccessiblePaketIds(user) {
  if (isFullAccess(user)) {
    return listAllPaketIds_();
  }
  return user.paketIds;
}

function listAllPaketIds_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_PAKET_PEKERJAAN);
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var header = data.shift();
  var colId = header.indexOf('ID Paket');
  if (colId === -1) return [];
  return data
    .map(function (row) { return String(row[colId]); })
    .filter(function (id) { return id; });
}
