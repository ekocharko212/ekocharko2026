/**
 * Nama sheet master data. Sesuaikan jika nama sheet pada spreadsheet berbeda.
 */
var SHEET_USERS = 'Users';
var SHEET_PAKET_PEKERJAAN = 'PaketPekerjaan';

/**
 * Role yang dikenali sistem. "Superadmin" dan "Admin MKI" adalah role dengan
 * akses penuh (lintas paket pekerjaan). "User" dibatasi hanya pada paket
 * pekerjaan yang ditugaskan ke akun tersebut.
 */
var ROLE = Object.freeze({
  SUPERADMIN: 'Superadmin',
  ADMIN_MKI: 'Admin MKI',
  USER: 'User'
});

var FULL_ACCESS_ROLES = [ROLE.SUPERADMIN, ROLE.ADMIN_MKI];
