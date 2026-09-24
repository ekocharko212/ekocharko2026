/**
 * Entry point web app. Semua akses per-Paket-Pekerjaan divalidasi di sisi
 * server melalui requirePaketAccess() sebelum data dirender — pembatasan
 * di UI (menyembunyikan link) hanya kosmetik dan tidak boleh jadi satu-
 * satunya lapisan keamanan.
 */
function doGet(e) {
  var params = (e && e.parameter) || {};
  var page = (params.page || 'dashboard').trim();

  try {
    switch (page) {
      case 'dashboard':
        return renderDashboard_();
      case 'paket':
        return renderPaketPekerjaan_(params.id);
      default:
        return renderNotFound_();
    }
  } catch (err) {
    if (err && err.name === 'AccessDeniedError') {
      return renderAccessDenied_(err.message);
    }
    throw err;
  }
}

function renderDashboard_() {
  var user = getCurrentUser();
  if (!user) {
    return renderAccessDenied_('Akun Anda belum terdaftar di sistem. Hubungi Superadmin untuk didaftarkan.');
  }

  var template = HtmlService.createTemplateFromFile('Dashboard');
  template.user = user;
  template.paketIds = getAccessiblePaketIds(user);
  template.isFullAccess = isFullAccess(user);
  return template.evaluate().setTitle('Dashboard - Sistem O&M Rusun OIKN');
}

function renderPaketPekerjaan_(paketId) {
  if (!paketId) {
    return renderAccessDenied_('ID Paket Pekerjaan tidak diberikan.');
  }
  var user = requirePaketAccess(paketId);

  var template = HtmlService.createTemplateFromFile('PaketPekerjaan');
  template.user = user;
  template.paketId = paketId;
  return template.evaluate().setTitle('Paket Pekerjaan - Sistem O&M Rusun OIKN');
}

function renderAccessDenied_(message) {
  var template = HtmlService.createTemplateFromFile('AccessDenied');
  template.message = message;
  return template.evaluate().setTitle('Akses Ditolak');
}

function renderNotFound_() {
  return HtmlService.createHtmlOutput('<h1>404</h1><p>Halaman tidak ditemukan.</p>');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
