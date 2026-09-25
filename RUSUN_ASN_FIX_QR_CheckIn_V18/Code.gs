/**
 * SISTEM MONITORING DAN RESERVASI HUNIAN RUSUN IKN
 * Backend Google Apps Script (Code.gs) — OPTIMIZED
 * 
 * OPTIMISASI YANG DILAKUKAN:
 * - getValues() menggantikan getDisplayValues() (2-5x lebih cepat)
 * - TextFinder menggantikan loop manual untuk pencarian ID (O(1) vs O(n))
 * - Cache Spreadsheet/Sheet reference per eksekusi (kurangi RPC call)
 * - Date.now() menggantikan new Date().getTime()
 * - Pre-sized Array menggantikan .push() dalam loop besar
 * - Fungsi paginasi & stats ringan agar frontend tidak perlu load SEMUA data
 */

// ─── Cache per-eksekusi (reset otomatis setiap request GAS) ───
var _ss = null;
var _sheetCache = {};

function _getSS() {
  if (_ss) return _ss;
  // Utamakan ID Spreadsheet dari Script Properties jika tersedia.
  // Ini membuat Web App tetap dapat membaca database walaupun konteks
  // deployment tidak mengembalikan ActiveSpreadsheet secara langsung.
  try {
    var props = PropertiesService.getScriptProperties();
    var id = props.getProperty('SPREADSHEET_ID');
    if (id) _ss = SpreadsheetApp.openById(id);
  } catch (e) {
    // lanjut ke fallback ActiveSpreadsheet di bawah
  }
  if (!_ss) _ss = SpreadsheetApp.getActiveSpreadsheet();
  return _ss;
}

function _getSheet(name) {
  if (!_sheetCache[name]) {
    _sheetCache[name] = _getSS().getSheetByName(name);
  }
  return _sheetCache[name];
}

// ═══════════════════════════════════════════════════════════════
// SKEMA "Penghuni" — TERPUSAT (hindari header ganda di banyak fungsi)
// ═══════════════════════════════════════════════════════════════
// 31 kolom awal (A–AE) TIDAK BOLEH diubah urutan/posisinya — banyak fungsi
// lama (updateLogKeluarMasuk, updateReservasi, dst.) menulis berdasarkan
// nomor kolom tetap. Kolom baru SELALU ditambahkan di AKHIR (append-only)
// supaya 100% kompatibel dengan data & fungsi lama.
var PENGHUNI_HEADERS_FULL = [
  "ID_Reservasi", "Tanggal_Reservasi", "Nama_Penghuni", "Jenis_Kelamin", "NIP",
  "Instansi", "Unit_Kerja", "Nomor_HP", "Email", "Status_Kepegawaian", "Lainnya",
  "Status_Perkawinan", "Nama_Pasangan", "Jumlah_Anak", "Tipe_Penghuni",
  "Jumlah_Penghuni_Kamar", "Rusun", "Tower", "Nomor_Unit", "Kamar",
  "Rencana_Check_In", "Rencana_Check_Out", "Aktual_CheckIn_Jam", "Aktual_CheckIn_Tgl",
  "Aktual_CheckOut_Jam", "Aktual_CheckOut_Tgl", "Kebutuhan_Khusus", "Keterangan", "Status_Reservasi",
  "dokPersetujuan", "fotoPenghuni",
  // ── Kolom baru (Fitur Auto Check-Out) — indeks 31 & 32 (kolom AF & AG) ──
  "Rencana_Check_Out_Jam", "Auto_CheckOut",
  // ── Kolom baru (Fitur 4 — dokumen terpisah) — kolom AH & AI ──
  // "dokPersetujuan" (kolom AD, lama) dipakai ulang sebagai "Surat Persetujuan".
  "dokSuratPermohonan", "dokSIP",
  // ── Kolom baru TAHAP 3 (audit trail, timestamp, notifikasi) — kolom AJ s/d AQ ──
  // Semua append-only; baris lama cukup kosong pada kolom-kolom ini.
  "Created_At",          // AJ (36) waktu baris dibuat (diisi saat reservasi baru)
  "Updated_At",          // AK (37) waktu edit terakhir
  "Edited_By",           // AL (38) username petugas yang terakhir mengedit
  "Auto_CheckOut_At",    // AM (39) timestamp eksekusi auto check-out (kosong bila manual)
  "Relationship_Status", // AN (40) status hubungan Penghuni Utama (default "Kepala Penghuni")
  "Notif_H3_At",         // AO (41) waktu notifikasi H-3 check-out dicatat (anti-duplikat)
  "Notif_H1_At",         // AP (42) waktu notifikasi H-1 check-out dicatat (anti-duplikat)
  "Notif_Ready_At"       // AQ (43) waktu notifikasi "unit siap ditempati" dicatat
];
var COL_RENCANA_CHECKOUT_JAM = 32; // AF
var COL_AUTO_CHECKOUT = 33;        // AG
var COL_DOK_SURAT_PERMOHONAN = 34; // AH
var COL_DOK_SIP = 35;              // AI
var COL_CREATED_AT = 36;           // AJ
var COL_UPDATED_AT = 37;           // AK
var COL_EDITED_BY = 38;            // AL
var COL_AUTO_CHECKOUT_AT = 39;     // AM
var COL_RELATIONSHIP_STATUS = 40;  // AN
var COL_NOTIF_H3_AT = 41;          // AO
var COL_NOTIF_H1_AT = 42;          // AP
var COL_NOTIF_READY_AT = 43;       // AQ

// Nama petugas yang melakukan aksi — dikirim frontend (username login) di
// formData.editedBy; fallback ke akun Google efektif; terakhir "system".
function _resolveEditor_(formDataOrName) {
  var n = "";
  if (formDataOrName && typeof formDataOrName === "object") n = formDataOrName.editedBy || "";
  else if (typeof formDataOrName === "string") n = formDataOrName;
  n = String(n || "").trim();
  if (n) return n;
  try { n = Session.getActiveUser().getEmail() || ""; } catch (e) { n = ""; }
  return n || "system";
}

// Migrasi ringan & aman: tambahkan kolom baru di akhir sheet "Penghuni" bila
// belum ada. TIDAK PERNAH menghapus/menggeser kolom lama, TIDAK menyentuh data
// baris yang sudah ada. Aman dipanggil berkali-kali (idempotent).
function _ensurePenghuniSchema_(sheetParam) {
  var sh = sheetParam || _getSheet("Penghuni");
  if (!sh) return;
  var lastCol = Math.max(1, sh.getLastColumn());
  var currentHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var toAdd = [];
  PENGHUNI_HEADERS_FULL.forEach(function (h) {
    if (currentHeaders.indexOf(h) === -1 && toAdd.indexOf(h) === -1) toAdd.push(h);
  });
  if (toAdd.length === 0) return;
  var startCol = sh.getLastColumn() + 1;
  sh.getRange(1, startCol, 1, toAdd.length).setValues([toAdd]);
  sh.getRange(1, startCol, 1, toAdd.length).setFontWeight("bold").setBackground("#d9ead3");
}

// ═══════════════════════════════════════════════════════════════
// LOG AKTIVITAS — riwayat seluruh aksi penting (reservasi, check-in/out,
// auto check-out, edit, hapus, verifikasi) untuk kebutuhan audit.
// ═══════════════════════════════════════════════════════════════
var ACTIVITY_LOG_SHEET = "Log_Aktivitas";
var ACTIVITY_LOG_HEADERS = ["ID_Log", "Waktu", "Aksi", "ID_Reservasi", "Nama_Penghuni", "Detail", "Sumber"];

function setupActivityLogDatabase() {
  var ss = _getSS();
  if (!ss) return;
  var sh = ss.getSheetByName(ACTIVITY_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ACTIVITY_LOG_SHEET);
    sh.appendRow(ACTIVITY_LOG_HEADERS);
    sh.getRange(1, 1, 1, ACTIVITY_LOG_HEADERS.length).setFontWeight("bold").setBackground("#fce5cd");
    sh.setFrozenRows(1);
  }
  return sh;
}

// Menulis satu baris log. Dibungkus try/catch agar kegagalan logging TIDAK
// PERNAH menggagalkan aksi utama (simpan/checkin/checkout, dst.).
function _logActivity_(aksi, idReservasi, namaPenghuni, detail, sumber) {
  try {
    var sh = _getSheet(ACTIVITY_LOG_SHEET) || setupActivityLogDatabase();
    if (!sh) return;
    sh.appendRow([
      "LOG-" + Date.now() + "-" + Math.floor(Math.random() * 1000),
      new Date(),
      aksi || "",
      idReservasi || "",
      namaPenghuni || "",
      detail || "",
      sumber || "Manual"
    ]);
  } catch (e) {
    // abaikan — logging tidak boleh menggagalkan proses utama
  }
}

// Tulis banyak baris log sekaligus (dipakai oleh scan Auto Check-Out agar
// tidak appendRow satu-satu untuk banyak baris).
function _logActivityBatch_(rows) {
  try {
    if (!rows || rows.length === 0) return;
    var sh = _getSheet(ACTIVITY_LOG_SHEET) || setupActivityLogDatabase();
    if (!sh) return;
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, ACTIVITY_LOG_HEADERS.length).setValues(rows);
  } catch (e) {
    // abaikan
  }
}

// Ambil log aktivitas terbaru (untuk ditampilkan di frontend bila diperlukan).
function getActivityLog(limit) {
  try {
    var sh = _getSheet(ACTIVITY_LOG_SHEET);
    if (!sh) return { success: true, data: [] };
    var lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };
    var n = Math.min(limit || 50, lastRow - 1);
    var startRow = lastRow - n + 1;
    var data = sh.getRange(startRow, 1, n, ACTIVITY_LOG_HEADERS.length).getValues();
    var result = data.map(function (row) {
      var obj = {};
      ACTIVITY_LOG_HEADERS.forEach(function (h, idx) { obj[h] = row[idx]; });
      return obj;
    }).reverse(); // terbaru dulu
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString(), data: [] };
  }
}

// ═══════════════════════════════════════════════════════════════
// TAHAP 3 — AUDIT TRAIL PER FIELD (nilai lama, nilai baru, siapa, kapan)
// ═══════════════════════════════════════════════════════════════
// Berbeda dari Log_Aktivitas (satu baris per aksi), Audit_Trail mencatat
// SATU BARIS PER FIELD YANG BERUBAH sehingga pemeriksa dapat menelusuri
// nilai sebelum/sesudah setiap edit. Tidak pernah menggagalkan aksi utama.
var AUDIT_SHEET = "Audit_Trail";
var AUDIT_HEADERS = ["ID_Audit", "Waktu", "ID_Reservasi", "Nama_Penghuni", "Field", "Nilai_Lama", "Nilai_Baru", "Diedit_Oleh", "Sumber"];

function setupAuditTrailDatabase() {
  var ss = _getSS();
  if (!ss) return;
  var sh = ss.getSheetByName(AUDIT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(AUDIT_SHEET);
    sh.appendRow(AUDIT_HEADERS);
    sh.getRange(1, 1, 1, AUDIT_HEADERS.length).setFontWeight("bold").setBackground("#fff2cc");
    sh.setFrozenRows(1);
  }
  return sh;
}

// Bandingkan dua objek {header: nilai} dan tulis setiap perbedaan.
// Mengembalikan jumlah field yang berubah (untuk pesan log ringkas).
function _writeAuditDiff_(idReservasi, namaPenghuni, oldObj, newObj, editedBy, sumber) {
  try {
    var rows = [];
    var now = new Date();
    var keys = Object.keys(newObj || {});
    var skip = { Updated_At: 1, Edited_By: 1, Created_At: 1, Notif_H3_At: 1, Notif_H1_At: 1, Notif_Ready_At: 1 };
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      if (skip[k]) continue;
      var oldV = oldObj && oldObj[k] != null ? String(oldObj[k]).trim() : "";
      var newV = newObj[k] != null ? String(newObj[k]).trim() : "";
      if (oldV === newV) continue;
      rows.push(["AUD-" + Date.now() + "-" + i, now, idReservasi || "", namaPenghuni || "", k, oldV, newV, editedBy || "system", sumber || "Manual"]);
    }
    if (rows.length === 0) return 0;
    var sh = _getSheet(AUDIT_SHEET) || setupAuditTrailDatabase();
    if (!sh) return 0;
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, AUDIT_HEADERS.length).setValues(rows);
    return rows.length;
  } catch (e) {
    return 0;
  }
}

// Riwayat perubahan satu reservasi (terbaru dulu) — dipakai panel
// "Riwayat Perubahan" pada form Edit Penghuni.
function getAuditTrail(idReservasi, limit) {
  try {
    var sh = _getSheet(AUDIT_SHEET);
    if (!sh || !idReservasi) return { success: true, data: [] };
    var lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };
    var data = sh.getRange(2, 1, lastRow - 1, AUDIT_HEADERS.length).getValues();
    var result = [];
    for (var i = data.length - 1; i >= 0; i--) {
      if (String(data[i][2]) !== String(idReservasi)) continue;
      var obj = {};
      AUDIT_HEADERS.forEach(function (h, idx) {
        var v = data[i][idx];
        obj[h] = (v instanceof Date) ? Utilities.formatDate(v, RUSUN_TIMEZONE, "yyyy-MM-dd HH:mm") : (v != null ? String(v) : "");
      });
      result.push(obj);
      if (result.length >= (limit || 100)) break;
    }
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString(), data: [] };
  }
}

// Baca satu baris Penghuni sebagai objek {header: nilai} (untuk diff audit).
function _readPenghuniRowObj_(sheet, row) {
  var values = sheet.getRange(row, 1, 1, PENGHUNI_HEADERS_FULL.length).getValues()[0];
  var obj = {};
  for (var j = 0; j < PENGHUNI_HEADERS_FULL.length; j++) {
    var v = values[j];
    obj[PENGHUNI_HEADERS_FULL[j]] = (v instanceof Date) ? Utilities.formatDate(v, RUSUN_TIMEZONE, "yyyy-MM-dd") : (v != null ? String(v).trim() : "");
  }
  return obj;
}

// Tulis stempel Updated_At + Edited_By pada satu baris.
function _stampUpdated_(sheet, row, editedBy) {
  try {
    sheet.getRange(row, COL_UPDATED_AT, 1, 2).setValues([[new Date(), editedBy || "system"]]);
  } catch (e) { /* abaikan */ }
}

// ═══════════════════════════════════════════════════════════════
// FITUR 2 — ANGGOTA PENGHUNI (jumlah penghuni per unit tidak dibatasi)
// ═══════════════════════════════════════════════════════════════
// Satu reservasi (1 baris di sheet "Penghuni") = data Penghuni Utama.
// Anggota tambahan (istri/anak/ART/dst., jumlah bebas) disimpan di sheet
// terpisah "Anggota_Penghuni", dihubungkan lewat ID_Reservasi. Desain ini
// SENGAJA dibuat agar 100% kompatibel dengan data lama: baris lama di
// "Penghuni" tetap sah sebagai reservasi 1 penghuni tanpa anggota tambahan
// (0 baris terkait di Anggota_Penghuni = tidak error, tampil apa adanya).
var ANGGOTA_SHEET = "Anggota_Penghuni";
var ANGGOTA_HEADERS = ["ID_Anggota", "ID_Reservasi", "Nama", "NIK", "Jenis_Kelamin", "Tanggal_Lahir", "Hubungan", "Hubungan_Lainnya", "Nomor_HP", "CreatedAt",
  // ── Kolom baru TAHAP 3 (append-only, kolom K–M) — data lengkap per anggota ──
  "Email", "Instansi", "Jabatan"];

// Daftar default dropdown "Status / Hubungan Penghuni" (Fitur 2, diperluas Tahap 3).
var HUBUNGAN_PENGHUNI_OPTIONS = ["Kepala Penghuni", "Suami", "Istri", "Anak ke-1", "Anak ke-2", "Anak ke-3", "Anak ke-4", "Bayi", "ART", "Ajudan", "Orang Tua", "Saudara", "Pendamping", "Lainnya"];

function setupAnggotaPenghuniDatabase() {
  var ss = _getSS();
  if (!ss) return;
  var sh = ss.getSheetByName(ANGGOTA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ANGGOTA_SHEET);
    sh.appendRow(ANGGOTA_HEADERS);
    sh.getRange(1, 1, 1, ANGGOTA_HEADERS.length).setFontWeight("bold").setBackground("#d9d2e9");
    sh.setFrozenRows(1);
  } else {
    _ensureAnggotaSchema_(sh);
  }
  return sh;
}

// Migrasi ringan sheet Anggota_Penghuni: tambah kolom Email/Instansi/Jabatan
// di akhir bila belum ada. Idempotent, tidak menyentuh baris data.
function _ensureAnggotaSchema_(sheetParam) {
  var sh = sheetParam || _getSheet(ANGGOTA_SHEET);
  if (!sh) return;
  var lastCol = Math.max(1, sh.getLastColumn());
  var current = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var toAdd = [];
  ANGGOTA_HEADERS.forEach(function (h) { if (current.indexOf(h) === -1) toAdd.push(h); });
  if (toAdd.length === 0) return;
  var startCol = sh.getLastColumn() + 1;
  sh.getRange(1, startCol, 1, toAdd.length).setValues([toAdd]);
  sh.getRange(1, startCol, 1, toAdd.length).setFontWeight("bold").setBackground("#d9d2e9");
}

// Ambil seluruh anggota untuk SATU reservasi (dipakai saat buka modal Edit).
function getAnggotaByReservasi(idReservasi) {
  try {
    var sh = _getSheet(ANGGOTA_SHEET);
    if (!sh || !idReservasi) return { success: true, data: [] };
    var lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };

    var data = sh.getRange(2, 1, lastRow - 1, ANGGOTA_HEADERS.length).getValues();
    var result = [];
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][1]) === String(idReservasi)) {
        var obj = {};
        ANGGOTA_HEADERS.forEach(function (h, idx) { obj[h] = data[i][idx]; });
        result.push(obj);
      }
    }
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString(), data: [] };
  }
}

// Ambil SEMUA anggota (dipakai dashboard statistik kategori & tabel gabungan).
// Cache ber-chunk, sama pola dengan getDataPenghuni() (lihat _cachePutChunked_).
var CACHE_KEY_ANGGOTA = 'data_anggota_cache_v2';
function getAllAnggotaPenghuni() {
  try {
    var sh = _getSheet(ANGGOTA_SHEET);
    if (!sh) return { success: true, data: [] };

    var cache = CacheService.getScriptCache();
    var cachedStr = _cacheGetChunked_(cache, CACHE_KEY_ANGGOTA);
    if (cachedStr) {
      try {
        var parsed = JSON.parse(cachedStr);
        if (Array.isArray(parsed)) return { success: true, data: parsed };
      } catch (eCached) {
        _cacheRemoveChunked_(cache, CACHE_KEY_ANGGOTA);
      }
    }

    var lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };
    var data = sh.getRange(2, 1, lastRow - 1, ANGGOTA_HEADERS.length).getValues();
    var result = data.map(function (row) {
      var obj = {};
      ANGGOTA_HEADERS.forEach(function (h, idx) { obj[h] = row[idx] != null ? String(row[idx]).trim() : ""; });
      return obj;
    });

    try {
      var serialized = JSON.stringify(result);
      _cachePutChunked_(cache, CACHE_KEY_ANGGOTA, serialized, CACHE_TTL_SECONDS);
    } catch (eWrite) { /* abaikan */ }

    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString(), data: [] };
  }
}

function _invalidateAnggotaCache_() {
  try { _cacheRemoveChunked_(CacheService.getScriptCache(), CACHE_KEY_ANGGOTA); } catch (e) { /* abaikan */ }
}

// Ganti seluruh anggota milik satu ID_Reservasi (dipakai saat simpan/edit
// reservasi lengkap). Pendekatan "hapus lalu tulis ulang" dipilih karena
// paling sederhana & aman untuk daftar dinamis (jumlah anggota bisa
// bertambah/berkurang bebas antar-edit).
function _replaceAnggotaForReservasi_(idReservasi, anggotaList) {
  var sh = _getSheet(ANGGOTA_SHEET) || setupAnggotaPenghuniDatabase();
  if (!sh) return;
  _ensureAnggotaSchema_(sh);

  var lastRow = sh.getLastRow();
  if (lastRow > 1) {
    var idCol = sh.getRange(2, 2, lastRow - 1, 1).getValues(); // kolom B = ID_Reservasi
    // Hapus dari bawah ke atas supaya nomor baris tidak bergeser saat deleteRow.
    for (var i = idCol.length - 1; i >= 0; i--) {
      if (String(idCol[i][0]) === String(idReservasi)) {
        sh.deleteRow(i + 2);
      }
    }
  }

  if (!anggotaList || anggotaList.length === 0) { _invalidateAnggotaCache_(); return; }

  var now = new Date();
  var rows = anggotaList.map(function (a, idx) {
    return [
      "ANG-" + Date.now() + "-" + idx,
      idReservasi,
      a.nama || "",
      a.nik || "",
      a.jk || "",
      a.tglLahir || "",
      a.hubungan || "",
      a.hubunganLainnya || "",
      a.hp || "",
      now,
      a.email || "",
      a.instansi || "",
      a.jabatan || ""
    ];
  });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, ANGGOTA_HEADERS.length).setValues(rows);
  _invalidateAnggotaCache_();
}

// Statistik kategori penghuni untuk dashboard (Fitur 2): Penghuni Utama
// dihitung dari sheet Penghuni (reservasi aktif, bukan Ditolak), sisanya
// dari Anggota_Penghuni, dikelompokkan per jenis hubungan ("Anak ke-1/2/3"
// digabung jadi kategori "Anak").
function getPenghuniKategoriStats() {
  try {
    var sheetP = _getSheet("Penghuni");
    var utama = 0, kepalaUtama = 0; // kepalaUtama: Penghuni Utama berkeluarga yang berstatus "Kepala Penghuni"
    if (sheetP) {
      var lastRowP = sheetP.getLastRow();
      if (lastRowP > 1) {
        _ensurePenghuniSchema_(sheetP);
        var rowsP = sheetP.getRange(2, 1, lastRowP - 1, COL_RELATIONSHIP_STATUS).getValues();
        for (var i = 0; i < rowsP.length; i++) {
          var st = String(rowsP[i][28] || "").trim();
          if (st && st !== "Ditolak") {
            utama++;
            if (String(rowsP[i][COL_RELATIONSHIP_STATUS - 1] || "").trim() === "Kepala Penghuni") kepalaUtama++;
          }
        }
      }
    }

    var anggotaRes = getAllAnggotaPenghuni();
    var anggota = anggotaRes.success ? anggotaRes.data : [];

    var kategori = { "Suami": 0, "Istri": 0, "Anak": 0, "Bayi": 0, "ART": 0, "Ajudan": 0, "Orang Tua": 0, "Saudara": 0, "Pendamping": 0, "Lainnya": 0 };
    var kepalaTambahan = 0; // anggota yang dicatat sebagai "Kepala Penghuni" (selain Penghuni Utama)
    anggota.forEach(function (a) {
      var h = String(a.Hubungan || "").trim();
      if (h === "Kepala Penghuni") kepalaTambahan++;
      else if (h.indexOf("Anak") === 0) kategori["Anak"]++;
      else if (kategori.hasOwnProperty(h)) kategori[h]++;
      else kategori["Lainnya"]++;
    });

    return {
      success: true,
      "Penghuni Utama": utama,
      // Tahap 3 — kategori tambahan sesuai dashboard occupancy yang diminta.
      "Kepala Penghuni": kepalaUtama + kepalaTambahan, // hanya penghuni berkeluarga yang mengisi status ini
      "Pasangan": kategori["Suami"] + kategori["Istri"],
      "Pendamping": kategori["Pendamping"],
      "Suami": kategori["Suami"],
      "Istri": kategori["Istri"],
      "Anak": kategori["Anak"],
      "Bayi": kategori["Bayi"],
      "ART": kategori["ART"],
      "Ajudan": kategori["Ajudan"],
      "Orang Tua": kategori["Orang Tua"],
      "Saudara": kategori["Saudara"],
      "Lainnya": kategori["Lainnya"]
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ─── DO GET — kini mendukung 2 halaman dalam 1 Web App ───
// Aplikasi utama (admin)  : URL_EXEC/exec
// Aplikasi Housekeeping   : URL_EXEC/exec?app=hk   (terpisah, tapi 1 project & 1 database yang sama)
function doGet(e) {
  var app = (e && e.parameter && e.parameter.app) ? String(e.parameter.app).toLowerCase() : '';

  if (app === 'hk') {
    return HtmlService.createTemplateFromFile('HK')
      .evaluate()
      .setTitle('Housekeeping - Rusun ASN IKN')
      .setFaviconUrl('https://upload.wikimedia.org/wikipedia/commons/thumb/1/1a/Ibu_Kota_Nusantara_Logo.svg/1024px-Ibu_Kota_Nusantara_Logo.svg.png')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  // Form Pencatatan Meter Air — halaman mobile TERPISAH khusus Petugas & Supervisor
  // Water Monitoring (mirip pola WebApp HK), lengkap dengan wajib foto dokumentasi.
  if (app === 'water') {
    return HtmlService.createTemplateFromFile('WaterForm')
      .evaluate()
      .setTitle('Pencatatan Meter Air - Rusun ASN IKN')
      .setFaviconUrl('https://upload.wikimedia.org/wikipedia/commons/thumb/1/1a/Ibu_Kota_Nusantara_Logo.svg/1024px-Ibu_Kota_Nusantara_Logo.svg.png')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  // Formulir Reservasi Mandiri — halaman publik, TANPA login, untuk diisi
  // langsung oleh calon penghuni. Hasil isian masuk dengan status
  // "Menunggu Verifikasi" dan baru aktif setelah disetujui oleh admin/
  // resepsionis lewat tab "Verifikasi Reservasi" di aplikasi utama.
  if (app === 'publik') {
    return HtmlService.createTemplateFromFile('PublicForm')
      .evaluate()
      .setTitle('Formulir Reservasi Mandiri - Rusun ASN IKN')
      .setFaviconUrl('https://upload.wikimedia.org/wikipedia/commons/thumb/1/1a/Ibu_Kota_Nusantara_Logo.svg/1024px-Ibu_Kota_Nusantara_Logo.svg.png')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Monitoring Rusun IKN')
    .setFaviconUrl('https://upload.wikimedia.org/wikipedia/commons/thumb/1/1a/Ibu_Kota_Nusantara_Logo.svg/1024px-Ibu_Kota_Nusantara_Logo.svg.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Mengembalikan alamat URL Formulir Reservasi Mandiri (?app=publik) agar
// admin bisa menyalin & membagikannya ke calon penghuni tanpa perlu
// mengetik/mengingat URL secara manual.
function getPublicFormUrl() {
  try {
    var url = ScriptApp.getService().getUrl();
    if (!url) return { success: false, message: 'URL Web App tidak ditemukan. Pastikan sudah di-Deploy.' };
    return { success: true, url: url + '?app=publik' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ─── SETUP DATABASE (tetap sama, hanya cleanup variable) ───
function setupDatabase() {
  var ss = _getSS();
  if (!ss) return "Error: Pastikan script ini terikat (Container-bound) dengan Google Sheets Anda.";

  var sheetPenghuni = ss.getSheetByName("Penghuni");
  if (!sheetPenghuni) {
    sheetPenghuni = ss.insertSheet("Penghuni");
    var headers = [
      "ID_Reservasi", "Tanggal_Reservasi", "Nama_Penghuni", "Jenis_Kelamin", "NIP",
      "Instansi", "Unit_Kerja", "Nomor_HP", "Email", "Status_Kepegawaian", "Lainnya",
      "Status_Perkawinan", "Nama_Pasangan", "Jumlah_Anak", "Tipe_Penghuni",
      "Jumlah_Penghuni_Kamar", "Rusun", "Tower", "Nomor_Unit", "Kamar",
      "Rencana_Check_In", "Rencana_Check_Out", "Aktual_CheckIn_Jam", "Aktual_CheckIn_Tgl",
      "Aktual_CheckOut_Jam", "Aktual_CheckOut_Tgl", "Kebutuhan_Khusus", "Keterangan", "Status_Reservasi",
      "dokPersetujuan", "fotoPenghuni"
    ];
    sheetPenghuni.appendRow(headers);
    sheetPenghuni.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#d9ead3");
    sheetPenghuni.setFrozenRows(1);
  }

  var sheetUsers = ss.getSheetByName("Users");
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet("Users");
    sheetUsers.appendRow(["Username", "Password", "Role", "Nama", "Status", "PasswordHash", "CreatedAt", "NoHP", "UnitKerja", "TglRegistrasi"]);
    sheetUsers.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#c9daf8");
  } else {
    // Migrasi ringan: tambahkan kolom keamanan bila database lama masih 4 kolom.
    var headersU = sheetUsers.getRange(1,1,1,Math.max(7, sheetUsers.getLastColumn())).getValues()[0];
    var wanted = ["Status","PasswordHash","CreatedAt","NoHP","UnitKerja","TglRegistrasi"];
    wanted.forEach(function(h){
      if (headersU.indexOf(h) === -1) sheetUsers.getRange(1, sheetUsers.getLastColumn()+1).setValue(h);
    });
  }

  // Migrasi skema Penghuni (tambah kolom Rencana_Check_Out_Jam & Auto_CheckOut
  // di akhir sheet, tanpa mengubah/menggeser data lama).
  _ensurePenghuniSchema_(sheetPenghuni);

  // Sheet Log Aktivitas (riwayat audit seluruh aksi penting).
  setupActivityLogDatabase();

  // Sheet Anggota Penghuni (Fitur 2 — jumlah penghuni per unit unlimited).
  setupAnggotaPenghuniDatabase();

  // Sheet Audit Trail per field (Tahap 3 — nilai lama/baru, siapa, kapan).
  setupAuditTrailDatabase();

  // Pasang scheduler Auto Check-Out (idempotent — tidak akan dobel jika
  // dijalankan berkali-kali).
  var trigInfo = _ensureAutoCheckOutTrigger_();

  return "Setup Database selesai. Skema Penghuni, Anggota Penghuni, Log Aktivitas & Audit Trail sudah dimigrasi. " + trigInfo +
    " Belum ada Super Admin? Lakukan Sign Up pertama kali untuk membuat satu akun Super Admin.";
}

// ─── AUTHENTICATION & USER MANAGEMENT ─────────────────────────────
function _hashPassword_(password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password));
  return bytes.map(function(b){ var v=b<0?b+256:b; return ('0'+v.toString(16)).slice(-2); }).join('');
}
function _userSheet_() {
  var sh = _getSheet("Users");
  if (!sh) throw new Error("Sheet Users belum tersedia. Jalankan setupDatabase().");
  return sh;
}
function _userHeaders_(sh) {
  var lc = Math.max(sh.getLastColumn(), 7);
  var h = sh.getRange(1,1,1,lc).getValues()[0].map(function(x){return String(x||'').trim();});
  ["Username","Password","Role","Nama","Status","PasswordHash","CreatedAt"].forEach(function(x){
    if (h.indexOf(x) === -1) { sh.getRange(1, sh.getLastColumn()+1).setValue(x); h.push(x); }
  });
  return h;
}
function _col_(headers, name) { return headers.indexOf(name)+1; }

function loginAuth(username, password) {
  try {
    var sh = _userSheet_(), h = _userHeaders_(sh), last = sh.getLastRow();
    if (last <= 1) return {success:false,message:"Belum ada pengguna."};
    var data = sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    var uname=String(username||'').trim(), pass=String(password||'');
    for (var i=0;i<data.length;i++) {
      var u=String(data[i][_col_(h,"Username")-1]||'').trim();
      var status=String(data[i][_col_(h,"Status")-1]||'Aktif').trim();
      if (u !== uname) continue;
      var st=status.toLowerCase();
      if (st !== 'aktif') {
        if (st === 'pending' || st === 'menunggu persetujuan') return {success:false,status:'pending',message:'Akun Anda sudah terdaftar dan sedang menunggu persetujuan Super Admin.'};
        if (st === 'ditolak') return {success:false,status:'rejected',message:'Pendaftaran akun ditolak/nonaktif. Silakan hubungi Super Admin.'};
        return {success:false,status:'inactive',message:'Akun dinonaktifkan. Hubungi Super Admin.'};
      }
      var hash=String(data[i][_col_(h,"PasswordHash")-1]||'').trim();
      var legacy=String(data[i][_col_(h,"Password")-1]||'');
      var ok = hash ? hash === _hashPassword_(pass) : legacy === pass;
      if (!ok) return {success:false,message:"Username atau Password salah!"};
      // Migrasi password plaintext lama ke hash.
      if (!hash) {
        sh.getRange(i+2,_col_(h,"PasswordHash")).setValue(_hashPassword_(pass));
        sh.getRange(i+2,_col_(h,"Password")).clearContent();
      }
      var token=Utilities.getUuid()+"."+Utilities.getUuid();
      CacheService.getScriptCache().put("AUTH_"+token, JSON.stringify({
        username:u, role:String(data[i][_col_(h,"Role")-1]||"Admin"), nama:String(data[i][_col_(h,"Nama")-1]||u)
      }), 21600);
      return {success:true, token:token, username:u, role:String(data[i][_col_(h,"Role")-1]||"Admin"), nama:String(data[i][_col_(h,"Nama")-1]||u)};
    }
    return {success:false,message:"Username atau Password salah!"};
  } catch(e) { return {success:false,message:e.toString()}; }
}

function _requireSuperAdmin_(token) {
  if (!token) throw new Error("Sesi tidak valid. Silakan login kembali.");
  var raw=CacheService.getScriptCache().get("AUTH_"+String(token));
  if (!raw) throw new Error("Sesi telah berakhir. Silakan login kembali.");
  var s=JSON.parse(raw);
  if (String(s.role).toLowerCase() !== "super admin") throw new Error("Akses ditolak. Hanya Super Admin yang dapat mengelola pengguna.");
  // Sliding session: perpanjang lagi masa berlaku cache selama pengguna masih aktif
  // menggunakan fitur Kelola User, supaya sesi tidak tiba-tiba berakhir di tengah kerja.
  CacheService.getScriptCache().put("AUTH_"+String(token), raw, 21600);
  return s;
}
function _requireSession_(token) {
  var raw=CacheService.getScriptCache().get("AUTH_"+String(token));
  if (!raw) throw new Error("Sesi telah berakhir. Silakan login kembali.");
  // Sliding session: perpanjang lagi masa berlaku cache selama masih aktif dipakai.
  CacheService.getScriptCache().put("AUTH_"+String(token), raw, 21600);
  return JSON.parse(raw);
}
function logoutAuth(token) { if(token) CacheService.getScriptCache().remove("AUTH_"+String(token)); return {success:true}; }

function getAuthSetupStatus() {
  try {
    var sh = _userSheet_(), h = _userHeaders_(sh), last = sh.getLastRow();
    if (last <= 1) return {success:true, superAdminExists:false, firstSignupRole:"Super Admin"};
    var d = sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    var exists = d.some(function(r){ return String(r[_col_(h,"Role")-1]||'').trim().toLowerCase() === 'super admin'; });
    return {success:true, superAdminExists:exists, firstSignupRole:exists?"User":"Super Admin"};
  } catch(e) { return {success:false,message:e.message||String(e)}; }
}

function registerUser(nama, username, password, noHp, unitKerja) {
  try {
    nama=String(nama||'').trim(); username=String(username||'').trim(); password=String(password||'');
    noHp=String(noHp||'').trim(); unitKerja=String(unitKerja||'').trim();
    if(!nama || !username || !password) return {success:false,message:'Nama, username, dan password wajib diisi.'};
    if(!/^[A-Za-z0-9._-]{3,40}$/.test(username)) return {success:false,message:'Username 3-40 karakter: huruf, angka, titik, underscore, atau strip.'};
    if(password.length<8) return {success:false,message:'Password minimal 8 karakter.'};
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var sh=_userSheet_(), h=_userHeaders_(sh), last=sh.getLastRow();
      var d=last>1?sh.getRange(2,1,last-1,sh.getLastColumn()).getValues():[];
      if(d.some(function(r){return String(r[_col_(h,'Username')-1]||'').trim().toLowerCase()===username.toLowerCase();})) return {success:false,message:'Username sudah digunakan.'};
      var superAdminExists = d.some(function(r){return String(r[_col_(h,'Role')-1]||'').trim().toLowerCase()==='super admin';});
      var isFirstSuperAdmin = !superAdminExists;
      var row=[]; for(var c=0;c<sh.getLastColumn();c++) row.push('');
      row[_col_(h,'Username')-1]=username;
      row[_col_(h,'PasswordHash')-1]=_hashPassword_(password);
      row[_col_(h,'Role')-1]=isFirstSuperAdmin?'Super Admin':'User';
      row[_col_(h,'Nama')-1]=nama;
      row[_col_(h,'Status')-1]=isFirstSuperAdmin?'Aktif':'Pending';
      row[_col_(h,'CreatedAt')-1]=new Date();
      if(_col_(h,'NoHP')) row[_col_(h,'NoHP')-1]=noHp;
      if(_col_(h,'UnitKerja')) row[_col_(h,'UnitKerja')-1]=unitKerja;
      if(_col_(h,'TglRegistrasi')) row[_col_(h,'TglRegistrasi')-1]=new Date();
      sh.appendRow(row);
      return {success:true, firstSuperAdmin:isFirstSuperAdmin, role:row[_col_(h,'Role')-1], status:row[_col_(h,'Status')-1], message:isFirstSuperAdmin?'Super Admin berhasil dibuat. Silakan login dengan akun yang baru didaftarkan.':'Pendaftaran berhasil dikirim. Akun akan dapat digunakan setelah disetujui Super Admin.'};
    } finally { lock.releaseLock(); }
  } catch(e){ return {success:false,message:e.message||String(e)}; }
}
function getPendingUserCount(token){
  try{_requireSuperAdmin_(token); var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(); if(last<=1)return {success:true,count:0}; var d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues(); var n=d.filter(function(r){return String(r[_col_(h,'Status')-1]||'').toLowerCase()==='pending';}).length; return {success:true,count:n};}
  catch(e){return {success:false,message:e.message||String(e)};}
}
function approveUser(token, username, role){
  try{_requireSuperAdmin_(token); username=String(username||'').trim(); role=String(role||'User').trim(); if(['Super Admin','Admin','Supervisor HK','Pimpinan','User'].indexOf(role)<0) throw new Error('Role tidak valid.'); var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues(); for(var i=0;i<d.length;i++){if(String(d[i][_col_(h,'Username')-1]).trim().toLowerCase()===username.toLowerCase()){if(String(d[i][_col_(h,'Role')-1]).trim()==='Super Admin') role='Super Admin'; sh.getRange(i+2,_col_(h,'Role')).setValue(role); sh.getRange(i+2,_col_(h,'Status')).setValue('Aktif'); return {success:true,message:'Akun '+username+' disetujui sebagai '+role+'.'};}} throw new Error('Pengguna tidak ditemukan.');}
  catch(e){return {success:false,message:e.message||String(e)};}
}
function rejectUser(token, username){
  try{_requireSuperAdmin_(token); username=String(username||'').trim(); var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues(); for(var i=0;i<d.length;i++){if(String(d[i][_col_(h,'Username')-1]).trim().toLowerCase()===username.toLowerCase()){sh.getRange(i+2,_col_(h,'Status')).setValue('Ditolak'); return {success:true,message:'Pendaftaran '+username+' ditolak.'};}} throw new Error('Pengguna tidak ditemukan.');}
  catch(e){return {success:false,message:e.message||String(e)};}
}
function getUsers(token) {
  try {
    _requireSuperAdmin_(token);
    var sh=_userSheet_(), h=_userHeaders_(sh), last=sh.getLastRow();
    if(last<=1) return {success:true,users:[]};
    var d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    var users=d.map(function(r){
      return {username:String(r[_col_(h,"Username")-1]||''),role:String(r[_col_(h,"Role")-1]||'Admin'),
        nama:String(r[_col_(h,"Nama")-1]||''),status:String(r[_col_(h,"Status")-1]||'Aktif'),
        createdAt:r[_col_(h,"CreatedAt")-1] instanceof Date ? r[_col_(h,"CreatedAt")-1].toISOString() : String(r[_col_(h,"CreatedAt")-1]||''),
        noHp:_col_(h,'NoHP')?String(r[_col_(h,'NoHP')-1]||''):'', unitKerja:_col_(h,'UnitKerja')?String(r[_col_(h,'UnitKerja')-1]||''):'', tglRegistrasi:_col_(h,'TglRegistrasi')?(r[_col_(h,'TglRegistrasi')-1] instanceof Date ? r[_col_(h,'TglRegistrasi')-1].toISOString() : String(r[_col_(h,'TglRegistrasi')-1]||'')):'',};
    }).filter(function(x){return x.username;});
    return {success:true,users:users};
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function addUser(token, payload) {
  try {
    _requireSuperAdmin_(token); payload=payload||{};
    var username=String(payload.username||'').trim(), nama=String(payload.nama||'').trim(), pass=String(payload.password||''), role=String(payload.role||'Admin').trim();
    if(!/^[A-Za-z0-9._-]{3,40}$/.test(username)) throw new Error("Username 3-40 karakter: huruf, angka, titik, underscore, atau strip.");
    if(pass.length<8) throw new Error("Password minimal 8 karakter.");
    if(["Super Admin","Admin","Supervisor HK","Pimpinan"].indexOf(role)<0) throw new Error("Role tidak valid.");
    var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=last>1?sh.getRange(2,_col_(h,"Username"),last-1,1).getValues():[];
    if(d.some(function(r){return String(r[0]).trim().toLowerCase()===username.toLowerCase();})) throw new Error("Username sudah digunakan.");
    var row=[]; for(var c=0;c<sh.getLastColumn();c++) row.push("");
    row[_col_(h,"Username")-1]=username; row[_col_(h,"PasswordHash")-1]=_hashPassword_(pass); row[_col_(h,"Role")-1]=role;
    row[_col_(h,"Nama")-1]=nama||username; row[_col_(h,"Status")-1]="Aktif"; row[_col_(h,"CreatedAt")-1]=new Date(); if(_col_(h,'TglRegistrasi')) row[_col_(h,'TglRegistrasi')-1]=new Date();
    sh.appendRow(row); return {success:true,message:"Pengguna berhasil ditambahkan."};
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function changeUserPassword(token, username, newPassword) {
  try {
    _requireSuperAdmin_(token); username=String(username||'').trim(); newPassword=String(newPassword||'');
    if(newPassword.length<8) throw new Error("Password minimal 8 karakter.");
    var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    for(var i=0;i<d.length;i++) if(String(d[i][_col_(h,"Username")-1]).trim()===username) {
      sh.getRange(i+2,_col_(h,"PasswordHash")).setValue(_hashPassword_(newPassword)); sh.getRange(i+2,_col_(h,"Password")).clearContent();
      return {success:true,message:"Password berhasil diubah."};
    }
    throw new Error("Pengguna tidak ditemukan.");
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function resetUserPassword(token, username) {
  try {
    _requireSuperAdmin_(token); username=String(username||'').trim();
    if(username.toLowerCase()==="admin") {} // tetap boleh reset akun Super Admin, tetapi jangan dihapus.
    var temp="Rsn!"+Math.random().toString(36).slice(2,8)+"@"+Math.floor(10+Math.random()*90);
    var res=changeUserPassword(token,username,temp); if(!res.success) return res;
    return {success:true,message:"Password di-reset. Berikan password sementara kepada pengguna.",temporaryPassword:temp};
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function setUserRole(token, username, role) {
  try {
    _requireSuperAdmin_(token); username=String(username||'').trim(); role=String(role||'').trim();
    if(["Super Admin","Admin","Supervisor HK","Pimpinan"].indexOf(role)<0) throw new Error("Role tidak valid.");
    var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    for(var i=0;i<d.length;i++) if(String(d[i][_col_(h,"Username")-1]).trim()===username) {
      sh.getRange(i+2,_col_(h,"Role")).setValue(role); return {success:true,message:"Role berhasil diubah."};
    }
    throw new Error("Pengguna tidak ditemukan.");
  } catch(e){return {success:false,message:e.message||String(e)};}
}
function setUserStatus(token, username, status) {
  try {
    var me=_requireSuperAdmin_(token); username=String(username||'').trim(); status=String(status||'').trim();
    if(["Aktif","Nonaktif","Pending","Ditolak"].indexOf(status)<0) throw new Error("Status tidak valid.");
    if(me.username===username && status==="Nonaktif") throw new Error("Super Admin yang sedang login tidak dapat dinonaktifkan.");
    var sh=_userSheet_(),h=_userHeaders_(sh),last=sh.getLastRow(),d=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
    for(var i=0;i<d.length;i++) if(String(d[i][_col_(h,"Username")-1]).trim()===username) {
      sh.getRange(i+2,_col_(h,"Status")).setValue(status); return {success:true,message:"Status pengguna berhasil diubah."};
    }
    throw new Error("Pengguna tidak ditemukan.");
  } catch(e){return {success:false,message:e.message||String(e)};}
}

// ─── UPLOAD TO DRIVE — OPTIMIZED: kurangi variabel sementara ───
function uploadToDrive(base64Data, mimeType, fileName, subFolder) {
  try {
    var parentFolder = DriveApp.getFolderById('18mX5enwadKXVgbg8QGAY0d0gxbxA30V0');

    subFolder = subFolder.toString().toLowerCase().replace(/[^a-z0-9_\-]/g, '') || 'dokumen';

    var subFolders = parentFolder.getFoldersByName(subFolder);
    var targetFolder = subFolders.hasNext() ? subFolders.next() : parentFolder.createFolder(subFolder);

    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
    var file = targetFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    var fileId = file.getId();
    return {
      success: true,
      url: 'https://drive.google.com/file/d/' + fileId + '/view',
      thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400',
      fileId: fileId
    };
  } catch (e) {
    return { success: false, message: "Gagal mengunggah file ke Drive: " + e.toString() };
  }
}

// ─── DELETE FROM DRIVE (tetap sama) ───
function deleteFromDrive(fileId) {
  try {
    if (!fileId) return { success: false, message: "File ID tidak diberikan." };
    DriveApp.getFileById(fileId).setTrashed(true);
    return { success: true, message: "File berhasil dihapus dari Drive." };
  } catch (e) {
    return { success: false, message: "Gagal menghapus file: " + e.toString() };
  }
}

// ─── UPLOAD DOKUMEN RESERVASI (FITUR 4) — DENGAN VALIDASI TIPE & UKURAN ───
// Wrapper khusus untuk 3 dokumen reservasi (Surat Permohonan/Persetujuan/SIP).
// Dibuat sebagai fungsi TERPISAH (bukan mengubah uploadToDrive() yang lama)
// supaya validasi PDF/JPG/PNG & 10MB ini TIDAK memengaruhi alur upload lain
// yang sudah berjalan (foto penghuni, HK, Water Monitoring, dll.).
function uploadDocumentValidated(base64Data, mimeType, fileName, subFolder) {
  var validasi = _validateDocUpload_(base64Data, mimeType);
  if (!validasi.valid) {
    return { success: false, message: validasi.message };
  }
  return uploadToDrive(base64Data, mimeType, fileName, subFolder);
}

// ─── SAVE RESERVASI — OPTIMIZED: Date.now(), eliminasi variabel redundan ───
function saveReservasi(formData) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };

    _ensurePenghuniSchema_(sheet);
    var id = "RSN-" + Date.now();

    sheet.appendRow([
      id,
      formData.tglReservasi || "",
      formData.nama || "",
      formData.jk || "",
      formData.nip || "",
      formData.instansi || "",
      formData.unitKerja || "",
      formData.hp || "",
      formData.email || "",
      formData.statusKepegawaian || "",
      formData.lainnya || "",
      formData.statusPerkawinan || "",
      formData.namaPasangan || "",
      formData.jmlAnak || "0",
      formData.tipePenghuni || "",
      formData.jmlPenghuni || "1",
      formData.rusun || "",
      formData.tower || "",
      formData.unit || "",
      formData.kamar || "",
      formData.rencanaCheckIn || "",
      formData.rencanaCheckOut || "",
      "", "", "", "",
      formData.kebutuhanKhusus || "",
      formData.keterangan || "",
      "Reserved",
      formData.dokPersetujuan || "",
      formData.fotoPenghuni || "",
      formData.rencanaCheckOutJam || "12:00", // AF: jam checkout (dipakai Auto Check-Out)
      ""                                       // AG: Auto_CheckOut (kosong = belum pernah auto)
    ]);

    _logActivity_("Reservasi Baru", id, formData.nama || "", "Reservasi baru dibuat oleh admin.", "Manual");
    return { success: true, message: "Reservasi berhasil disimpan dengan ID: " + id };
  } catch (e) {
    return { success: false, message: "Gagal menyimpan data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache(); // status Occupied unit HK ikut berubah bila data Penghuni berubah
  }
}

// ─── SUBMIT RESERVASI PUBLIK (dari Formulir Reservasi Mandiri, ?app=publik) ───
// Sama seperti saveReservasi(), tapi status diset "Menunggu Verifikasi" (bukan
// langsung "Reserved") karena data diisi sendiri oleh calon penghuni tanpa
// login — admin/resepsionis WAJIB meninjau & menyetujui lewat tab
// "Verifikasi Reservasi" sebelum reservasi dianggap sah/aktif.
function submitReservasiPublik(formData) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    formData = formData || {};
    var email = String(formData.email || "").trim();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { success: false, message: "Email aktif wajib diisi agar QR Check-In dapat dikirim setelah pengajuan disetujui." };
    }

    _ensurePenghuniSchema_(sheet);
    var id = "RSN-" + Date.now();

    sheet.appendRow([
      id,
      formData.tglReservasi || "",
      formData.nama || "",
      formData.jk || "",
      formData.nip || "",
      formData.instansi || "",
      formData.unitKerja || "",
      formData.hp || "",
      email,
      formData.statusKepegawaian || "",
      formData.lainnya || "",
      formData.statusPerkawinan || "",
      formData.namaPasangan || "",
      formData.jmlAnak || "0",
      formData.tipePenghuni || "",
      formData.jmlPenghuni || "1",
      formData.rusun || "",
      formData.tower || "",
      formData.unit || "",
      formData.kamar || "",
      formData.rencanaCheckIn || "",
      formData.rencanaCheckOut || "",
      "", "", "", "",
      formData.kebutuhanKhusus || "",
      formData.keterangan || "",
      "Pending",
      formData.dokPersetujuan || "",
      formData.fotoPenghuni || "",
      formData.rencanaCheckOutJam || "12:00",
      ""
    ]);

    _logActivity_("Pengajuan Reservasi Masuk", id, formData.nama || "", "Pengajuan mandiri diterima dengan status Pending.", "Formulir Publik");
    return { success: true, message: "Pengajuan berhasil dikirim dengan ID: " + id + ". Status saat ini Pending. QR Check-In akan dikirim ke email setelah disetujui petugas.", id: id, status: "Pending" };
  } catch (e) {
    return { success: false, message: "Gagal mengirim data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache();
  }
}

// ─── OCCUPANCY SNAPSHOT (untuk Formulir Reservasi Mandiri) ───
// Formulir publik TIDAK memakai login, sehingga TIDAK BOLEH diberi akses ke
// getDataPenghuni() (berisi Nama, NIP, No HP, Email, dst. seluruh penghuni).
// Fungsi ini hanya mengirim kolom yang benar-benar dibutuhkan untuk
// menghitung sisa kapasitas kamar (Rusun/Tower/Unit/Kamar/Jumlah/Status),
// tanpa data pribadi apa pun, agar calon penghuni tetap bisa melihat kamar
// mana yang masih tersedia sebelum submit.
function getKamarOccupancySnapshot() {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return [];

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];

    // Kolom: P=Jumlah_Penghuni_Kamar(16), Q=Rusun(17), R=Tower(18),
    // S=Nomor_Unit(19), T=Kamar(20), AC=Status_Reservasi(29)
    var data = sheet.getRange(2, 1, lastRow - 1, 31).getValues();
    var result = new Array(data.length);
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      result[i] = {
        Jumlah_Penghuni_Kamar: row[15],
        Rusun: row[16],
        Tower: row[17],
        Nomor_Unit: row[18],
        Kamar: row[19],
        Status_Reservasi: row[28]
      };
    }
    return result;
  } catch (e) {
    return [];
  }
}

// ─── VERIFIKASI RESERVASI PUBLIK (disetujui admin/resepsionis) ───
// Mengubah status dari "Menunggu Verifikasi" menjadi "Reserved" sehingga
// reservasi resmi aktif & tampil normal di seluruh dashboard (sama seperti
// reservasi yang diinput langsung oleh admin).
// Pemohon pada Formulir Reservasi Mandiri TIDAK memilih Rusun/Tower/Nomor Unit sendiri
// (karena tidak tahu lokasi mana yang dialokasikan untuk tamu & unit mana yang masih
// tersedia). Ketiga data itu WAJIB diisi oleh admin/petugas di sini, saat verifikasi,
// berdasarkan ketersediaan unit yang sebenarnya. "Kamar" (tipe kamar) tetap memakai
// pilihan pemohon dari formulir, kolom ini hanya melengkapi lokasi penempatannya.
function verifikasiReservasiPublik(idReservasi, rusun, tower, unit) {
  var tokenRecord = null;
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    if (!idReservasi) return { success: false, message: "ID Reservasi tidak valid." };
    if (!rusun || !tower || !unit) {
      return { success: false, message: "Rusun, Tower, dan Nomor Unit wajib dipilih sebelum pengajuan disetujui." };
    }

    var matches = sheet.getRange("A:A").createTextFinder(idReservasi).matchEntireCell(true).findAll();
    if (matches.length === 0) return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan." };

    var row = matches[0].getRow();
    var statusLama = String(sheet.getRange(row, 29).getValue() || "").trim();
    if (["Pending", "Menunggu Verifikasi"].indexOf(statusLama) === -1) {
      return { success: false, message: "Pengajuan ini sudah diproses. Status saat ini: " + (statusLama || "-") + "." };
    }

    var nama = String(sheet.getRange(row, 3).getValue() || "").trim();
    var email = String(sheet.getRange(row, 9).getValue() || "").trim();
    var kamar = String(sheet.getRange(row, 20).getValue() || "").trim();
    var checkIn = sheet.getRange(row, 21).getDisplayValue();
    var checkOut = sheet.getRange(row, 22).getDisplayValue();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { success: false, message: "Email calon penghuni belum valid. Lengkapi email terlebih dahulu agar Token dan QR Check-In dapat dikirim." };
    }

    tokenRecord = _createCheckInTokenRecord_(idReservasi, email);
    try {
      _sendCheckInQrEmail_({
        email: email, nama: nama, idReservasi: idReservasi,
        rusun: rusun, tower: tower, unit: unit, kamar: kamar,
        checkIn: checkIn, checkOut: checkOut,
        token: tokenRecord.token, qrPayload: tokenRecord.qrPayload
      });
      tokenRecord.sheet.getRange(tokenRecord.row, 6).setValue(new Date());
    } catch (emailError) {
      tokenRecord.sheet.getRange(tokenRecord.row, 7).setValue("EMAIL_FAILED");
      return { success: false, message: "Pengajuan belum disetujui karena QR gagal dikirim ke " + email + ": " + emailError.message };
    }

    try {
      sheet.getRange(row, 17, 1, 3).setValues([[rusun, tower, unit]]);
      sheet.getRange(row, 29).setValue("Reserved");
      _stampUpdated_(sheet, row, "Verifikator");
      _logActivity_("Reservasi Disetujui + QR", idReservasi, nama,
        "Disetujui di " + rusun + "/Tower " + tower + "/Unit " + unit + "; Token dan QR Check-In dikirim ke " + email + ".", "Verifikasi");
    } catch (writeError) {
      tokenRecord.sheet.getRange(tokenRecord.row, 7).setValue("REVOKED");
      throw writeError;
    }

    return {
      success: true,
      message: "Pengajuan disetujui. Token dan QR Check-In telah dikirim ke " + email + ".",
      id: idReservasi,
      status: "Reserved",
      emailSent: true
    };
  } catch (e) {
    return { success: false, message: "Gagal memverifikasi data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache();
  }
}

// ─── TOLAK RESERVASI PUBLIK (ditolak admin/resepsionis) ───
// Mengubah status menjadi "Ditolak" (data TETAP disimpan sebagai riwayat,
// tidak dihapus) & mencatat alasan penolakan pada kolom Keterangan agar
// bisa dijelaskan ke calon penghuni bila diperlukan.
function tolakReservasiPublik(idReservasi, alasan) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    if (!idReservasi) return { success: false, message: "ID Reservasi tidak valid." };

    var finder = sheet.getRange("A:A").createTextFinder(idReservasi);
    var matches = finder.findAll();
    if (matches.length === 0) {
      return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan (mungkin sudah diproses)." };
    }

    var row = matches[0].getRow();
    var keteranganLama = String(sheet.getRange(row, 28, 1, 1).getValue() || "").trim();
    var catatanTolak = "Ditolak: " + (alasan || "Tidak ada alasan yang dicantumkan.");
    var keteranganBaru = keteranganLama ? (keteranganLama + " | " + catatanTolak) : catatanTolak;

    sheet.getRange(row, 28, 1, 1).setValue(keteranganBaru);
    sheet.getRange(row, 29, 1, 1).setValue("Ditolak");

    var namaPemohonTolak = sheet.getRange(row, 3).getValue();
    _logActivity_("Reservasi Ditolak", idReservasi, namaPemohonTolak, catatanTolak, "Manual");
    return { success: true, message: "Reservasi berhasil ditolak." };
  } catch (e) {
    return { success: false, message: "Gagal menolak data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache(); // status Occupied unit HK ikut berubah bila data Penghuni berubah
  }
}

// ─── CACHE LAYER untuk getDataPenghuni() & getAllAnggotaPenghuni() ───
// Sheet dibaca ulang secara penuh (semua baris x banyak kolom) setiap kali fetchData()
// dipanggil dari frontend — termasuk auto-sync tiap 5 menit & setiap admin
// menyimpan/mengedit/menghapus/check-in/check-out satu data saja. Semakin banyak
// baris di sheet, semakin lambat proses baca ini. Cache di sini membuat panggilan
// yang beruntun (mis. beberapa admin/TV mode aktif bersamaan, tab lain yang
// switch, atau auto-sync yang tumpang tindih dalam jendela waktu TTL) tidak perlu
// baca ulang sheet dari nol — cukup ambil dari cache (jauh lebih cepat).
// Cache otomatis dikosongkan begitu ada perubahan data (lihat _invalidatePenghuniCache()
// / _invalidateAnggotaCache_()).
//
// PERBAIKAN PERFORMA: CacheService Apps Script membatasi SETIAP key maksimal
// ~100KB. Sebelumnya payload di atas 95.000 karakter (kira-kira sudah tercapai
// di ±150-200 baris reservasi, karena sheet ini punya banyak kolom) otomatis
// TIDAK di-cache sama sekali — artinya begitu data bertambah seiring waktu,
// cache berhenti bekerja total dan SETIAP refresh membaca ulang seluruh sheet.
// Solusinya: pecah payload besar menjadi beberapa potongan (chunk) di bawah
// batas 100KB, masing-masing disimpan sebagai key terpisah, lalu digabung
// kembali saat dibaca. Dengan begitu cache tetap berfungsi walau datanya besar.
var CACHE_KEY_PENGHUNI = 'data_penghuni_cache_v2';
var CACHE_TTL_SECONDS = 45; // dinaikkan dari 20 detik agar hit-rate lebih tinggi
var CACHE_CHUNK_MAX_CHARS = 90000; // aman di bawah batas ±100KB per key
var CACHE_CHUNK_MAX_COUNT = 60;    // batas wajar (~5MB); di atas ini, lewati cache saja

// Simpan string besar sebagai beberapa chunk cache. Aman dipanggil untuk
// payload berapa pun — jika ternyata terlalu besar (lebih dari
// CACHE_CHUNK_MAX_COUNT potongan), caching dilewati saja (bukan error),
// karena cache hanyalah optimasi, bukan sumber data utama.
function _cachePutChunked_(cache, baseKey, str, ttlSeconds) {
  try {
    var total = str.length;
    var chunkCount = Math.ceil(total / CACHE_CHUNK_MAX_CHARS);
    if (chunkCount > CACHE_CHUNK_MAX_COUNT) return; // terlalu besar, lewati cache
    var payload = {};
    for (var i = 0; i < chunkCount; i++) {
      payload[baseKey + '_c' + i] = str.substring(i * CACHE_CHUNK_MAX_CHARS, (i + 1) * CACHE_CHUNK_MAX_CHARS);
    }
    payload[baseKey + '_meta'] = String(chunkCount);
    cache.putAll(payload, ttlSeconds); // satu panggilan RPC untuk semua chunk sekaligus
  } catch (e) {
    // Abaikan kegagalan cache — data Spreadsheet tetap dikembalikan tanpa cache.
  }
}

// Ambil kembali & gabungkan chunk. Mengembalikan null jika cache kosong/hilang
// sebagian (mis. sebagian chunk sudah expired) — dalam hal ini fungsi pemanggil
// akan fallback membaca ulang dari Spreadsheet seperti biasa (aman, tidak error).
function _cacheGetChunked_(cache, baseKey) {
  try {
    var metaStr = cache.get(baseKey + '_meta');
    if (!metaStr) return null;
    var n = parseInt(metaStr, 10);
    if (!n || n <= 0) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(baseKey + '_c' + i);
    var got = cache.getAll(keys); // satu panggilan RPC untuk semua chunk sekaligus
    var parts = new Array(n);
    for (var j = 0; j < n; j++) {
      var part = got[baseKey + '_c' + j];
      if (part == null) return null; // ada chunk yang hilang -> anggap cache miss
      parts[j] = part;
    }
    return parts.join('');
  } catch (e) {
    return null;
  }
}

// Hapus seluruh chunk milik satu baseKey (jumlah chunk dibaca dari meta
// terlebih dahulu supaya tidak ada chunk lama yang tertinggal di cache).
function _cacheRemoveChunked_(cache, baseKey) {
  try {
    var metaStr = cache.get(baseKey + '_meta');
    var n = metaStr ? parseInt(metaStr, 10) : 0;
    var keys = [baseKey + '_meta'];
    for (var i = 0; i < n; i++) keys.push(baseKey + '_c' + i);
    cache.removeAll(keys); // satu panggilan RPC untuk semua key sekaligus
  } catch (e) {
    // Abaikan — jika gagal invalidasi, cache akan expired sendiri sesuai TTL.
  }
}

function _invalidatePenghuniCache() {
  try {
    _cacheRemoveChunked_(CacheService.getScriptCache(), CACHE_KEY_PENGHUNI);
  } catch (e) {
    // Abaikan — jika gagal invalidasi, cache akan expired sendiri maks. sesuai TTL.
  }
}

// ─── GET DATA PENGHUNI — OPTIMIZED: getValues(), pre-sized array, + cache ───
// Fungsi ini TETAP DIPERTAHANKAN agar frontend lama tidak rusak.
// Untuk performa terbaik, frontend sebaiknya migrasi ke getDataPenghuniPaginated().
function getDataPenghuni() {
  try {
    var ss = _getSS();
    if (!ss) {
      return { success: false, error: 'Spreadsheet tidak terhubung. Pastikan Code.gs terikat pada Google Spreadsheet atau isi Script Property SPREADSHEET_ID.' };
    }

    var sheet = ss.getSheetByName('Penghuni');
    if (!sheet) {
      return { success: false, error: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase() pada project yang terhubung ke Spreadsheet database." };
    }

    // Cache hanya dipakai jika payload masih dapat diserialisasi dengan aman.
    var cache = CacheService.getScriptCache();
    var cachedStr = _cacheGetChunked_(cache, CACHE_KEY_PENGHUNI);
    if (cachedStr) {
      try {
        var cachedParsed = JSON.parse(cachedStr);
        if (Array.isArray(cachedParsed)) return { success: true, data: cachedParsed };
      } catch (eCached) {
        _cacheRemoveChunked_(cache, CACHE_KEY_PENGHUNI);
      }
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };

    _ensurePenghuniSchema_(sheet);
    // Baca seluruh kolom database Penghuni (termasuk Rencana_Check_Out_Jam & Auto_CheckOut).
    var data = sheet.getRange(2, 1, lastRow - 1, PENGHUNI_HEADERS_FULL.length).getValues();

    var headers = PENGHUNI_HEADERS_FULL;

    var hLen = headers.length;
    var dLen = data.length;
    var result = new Array(dLen); // Pre-sized, lebih cepat dari push()

    for (var i = 0; i < dLen; i++) {
      var obj = {};
      var row = data[i];
      for (var j = 0; j < hLen; j++) {
        obj[headers[j]] = row[j] != null ? String(row[j]).trim() : "";
      }
      result[i] = obj;
    }

    var payload = { success: true, data: result };
    try {
      var serialized = JSON.stringify(result);
      // Cache di-chunk (lihat _cachePutChunked_) sehingga TIDAK lagi dibatasi
      // ±95.000 karakter seperti sebelumnya — payload besar tetap ter-cache.
      _cachePutChunked_(cache, CACHE_KEY_PENGHUNI, serialized, CACHE_TTL_SECONDS);
    } catch (eCacheWrite) {
      // abaikan kegagalan cache; data Spreadsheet tetap dikembalikan
    }
    return payload;
  } catch (e) {
    console.error('getDataPenghuni ERROR: ' + (e && e.stack ? e.stack : e));
    return { success: false, error: String(e && e.message ? e.message : e), stack: String(e && e.stack ? e.stack : '') };
  }
}

// Diagnostik koneksi Spreadsheet untuk membantu memastikan Web App membaca
// database yang benar. Tidak mengembalikan data pribadi penghuni.
function getSpreadsheetHealth() {
  try {
    var ss = _getSS();
    if (!ss) return { success:false, error:'Active Spreadsheet tidak tersedia.' };
    var sh = ss.getSheetByName('Penghuni');
    return { success:true, spreadsheetId:ss.getId(), spreadsheetName:ss.getName(), sheetFound:!!sh, sheetName:sh ? sh.getName() : 'Penghuni', lastRow:sh ? sh.getLastRow() : 0, lastColumn:sh ? sh.getLastColumn() : 0 };
  } catch(e) {
    return { success:false, error:String(e && e.message ? e.message : e) };
  }
}


// ═══════════════════════════════════════════════════════════════
// FUNGSI BARU — Untuk performa maksimal, gunakan di frontend:
// ═══════════════════════════════════════════════════════════════

/**
 * getDataPenghuniPaginated(page, pageSize, searchQuery, filterStatus)
 * 
 * Mengambil data halaman per halaman — TIDAK memuat seluruh sheet ke memori.
 * Cocok untuk tabel yang di-refresh setelah upload.
 * 
 * @param {number} page        - Halaman ke berapa (mulai dari 1)
 * @param {number} pageSize    - Jumlah data per halaman (misal 20)
 * @param {string} searchQuery - Kata kunci pencarian (cari di Nama, ID, NIP)
 * @param {string} filterStatus - Filter status: "Reserved", "Checked In", "Checked Out", atau ""
 * @returns {Object} { data: Array, total: number, page: number, totalPages: number }
 */
function getDataPenghuniPaginated(page, pageSize, searchQuery, filterStatus) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { data: [], total: 0, page: 1, totalPages: 0 };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { data: [], total: 0, page: 1, totalPages: 0 };

    _ensurePenghuniSchema_(sheet);
    var data = sheet.getRange(2, 1, lastRow - 1, PENGHUNI_HEADERS_FULL.length).getValues();

    var searchLower = (searchQuery || "").toLowerCase();
    var hasSearch = searchLower.length > 0;
    var hasFilter = filterStatus && filterStatus !== "";

    // Filter dalam satu pass — tanpa membuat array perantara berlebihan
    var filtered = [];
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var pass = true;

      if (hasFilter && String(row[28] || "").trim() !== filterStatus) pass = false;
      if (pass && hasSearch) {
        var haystack = String(row[0] || "").toLowerCase() + " " +
                       String(row[2] || "").toLowerCase() + " " +
                       String(row[4] || "").toLowerCase();
        if (haystack.indexOf(searchLower) === -1) pass = false;
      }
      if (pass) filtered.push(row);
    }

    var total = filtered.length;
    var totalPages = Math.max(1, Math.ceil(total / pageSize));
    if (page > totalPages) page = totalPages;
    if (page < 1) page = 1;

    var start = (page - 1) * pageSize;
    var end = Math.min(start + pageSize, total);

    var headers = PENGHUNI_HEADERS_FULL;

    var hLen = headers.length;
    var result = new Array(end - start);
    for (var i = start; i < end; i++) {
      var obj = {};
      var row = filtered[i];
      for (var j = 0; j < hLen; j++) {
        obj[headers[j]] = row[j] != null ? String(row[j]).trim() : "";
      }
      result[i - start] = obj;
    }

    return { data: result, total: total, page: page, totalPages: totalPages };
  } catch (e) {
    return { data: [], total: 0, page: 1, totalPages: 0 };
  }
}

/**
 * getDashboardStats()
 * 
 * Mengambil angka statistik dashboard TANPA memuat semua kolom.
 * Hanya membaca 1 kolom (Status) — jauh lebih ringan dari getDataPenghuni().
 * 
 * @returns {Object} { total, reserved, checkedIn, checkedOut }
 */
function getDashboardStats() {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { total: 0, reserved: 0, checkedIn: 0, checkedOut: 0 };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { total: 0, reserved: 0, checkedIn: 0, checkedOut: 0 };

    // Hanya baca kolom Status (kolom 29) — bukan 31 kolom
    var statusData = sheet.getRange(2, 29, lastRow - 1, 1).getValues();

    var reserved = 0, checkedIn = 0, checkedOut = 0;
    for (var i = 0; i < statusData.length; i++) {
      var s = String(statusData[i][0]).trim();
      if (s === "Reserved") reserved++;
      else if (s === "Checked In") checkedIn++;
      else if (s === "Checked Out") checkedOut++;
    }

    return {
      total: statusData.length,
      reserved: reserved,
      checkedIn: checkedIn,
      checkedOut: checkedOut
    };
  } catch (e) {
    return { total: 0, reserved: 0, checkedIn: 0, checkedOut: 0 };
  }
}

/**
 * getSingleData(idReservasi)
 * 
 * Mengambil SATU baris data berdasarkan ID — tanpa memuat seluruh sheet.
 * Cocok untuk modal detail/edit.
 * 
 * @param {string} idReservasi
 * @returns {Object|null} Data penghuni atau null jika tidak ditemukan
 */
function getSingleData(idReservasi) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet || !idReservasi) return null;

    // TextFinder langsung mencari di kolom A tanpa load semua data ke JS
    var matches = sheet.getRange("A:A").createTextFinder(idReservasi).findAll();
    if (matches.length === 0) return null;

    var row = matches[0].getRow();
    _ensurePenghuniSchema_(sheet);
    var values = sheet.getRange(row, 1, 1, PENGHUNI_HEADERS_FULL.length).getValues()[0];

    var headers = PENGHUNI_HEADERS_FULL;

    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = values[j] != null ? String(values[j]).trim() : "";
    }
    return obj;
  } catch (e) {
    return null;
  }
}

// ─── UPDATE LOG KELUAR MASUK — OPTIMIZED: TextFinder menggantikan loop ───
// Sebelumnya: memuat SEMUA data lalu loop O(n) untuk cari ID
// Sekarang: TextFinder cari langsung di sheet — Google menangani pencarian di server
// Tahap 3: parameter ke-5 (editedBy, opsional) = username petugas untuk
// audit trail. Pemanggil lama dengan 4 argumen tetap berjalan (fallback
// ke akun Google/"system").
function updateLogKeluarMasuk(idReservasi, type, jam, tanggal, editedBy) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet tidak ditemukan" };

    // TextFinder: pencarian langsung di spreadsheet, TANPA load semua data ke memori
    var finder = sheet.getRange("A:A").createTextFinder(idReservasi);
    var matches = finder.findAll();

    if (matches.length === 0) {
      return { success: false, message: "Data tidak ditemukan. (ID: " + idReservasi + ")" };
    }

    var row = matches[0].getRow();
    _ensurePenghuniSchema_(sheet);
    var namaPenghuni = sheet.getRange(row, 3).getValue();
    var editor = _resolveEditor_(editedBy);
    var oldObj = _readPenghuniRowObj_(sheet, row);

    if (type === "CHECK_IN") {
      // Tahap 3 — validasi "tidak boleh double check-in": unit yang sama tidak
      // boleh punya dua penghuni Checked In sekaligus, dan reservasi yang sudah
      // Checked In tidak boleh di-check-in ulang.
      if (String(oldObj.Status_Reservasi || "") === "Checked In") {
        return { success: false, message: "Reservasi ini sudah berstatus Checked In." };
      }
      var selfAnggotaCheckIn = getAnggotaByReservasi(idReservasi);
      var headcountCheckIn = _hitungKepalaDewasa_((selfAnggotaCheckIn && selfAnggotaCheckIn.data) || []);
      var ov = _checkUnitOverlap_(oldObj.Rusun, oldObj.Tower, oldObj.Nomor_Unit, oldObj.Rencana_Check_In, oldObj.Rencana_Check_Out, idReservasi, oldObj.Kamar, headcountCheckIn);
      if (ov.conflictWithCheckedIn) {
        // FIX: sekarang berbasis KAPASITAS per-Kamar (Kamar Utama maks. 2
        // orang, Kamar Anak maks. 1 orang, bayi/anak-anak tidak dihitung).
        // ov.conflictWithCheckedIn hanya terisi bila kapasitas Kamar ini
        // BENAR-BENAR sudah penuh -- jadi tidak perlu pengecekan tambahan.
        return {
          success: false,
          message: "Kamar (" + (oldObj.Kamar || "Unit") + ") sudah penuh (" + ov.conflictWithCheckedIn.terisi + "/" + ov.conflictWithCheckedIn.kapasitas +
            " orang), masih dihuni " + ov.conflictWithCheckedIn.nama + ". Check-In hanya bisa dilakukan setelah ada yang Check-Out."
        };
      }
      // Fitur 5: blokir Check-In bila status masih "Waiting Check-In" (unit
      // masih dihuni penghuni sebelumnya). Status lain (Reserved, Ready
      // Check-In, atau bahkan tanpa status/legacy) tetap diperbolehkan agar
      // admin masih bisa melakukan override manual bila diperlukan.
      var statusSekarang = String(sheet.getRange(row, 29).getValue() || "").trim();
      if (statusSekarang === "Waiting Check-In") {
        return { success: false, message: "Menunggu penghuni sebelumnya checkout. Unit ini belum bisa Check-In." };
      }

      sheet.getRange(row, 23).setValue(jam);       // W: Aktual_CheckIn_Jam
      sheet.getRange(row, 24).setValue(tanggal);   // X: Aktual_CheckIn_Tgl
      sheet.getRange(row, 29).setValue("Checked In"); // AC: Status
      sheet.getRange(row, COL_AUTO_CHECKOUT).setValue(""); // reset penanda auto (masa tinggal baru)
      sheet.getRange(row, COL_AUTO_CHECKOUT_AT).setValue("");
      _stampUpdated_(sheet, row, editor);
      _writeAuditDiff_(idReservasi, namaPenghuni, oldObj,
        { Status_Reservasi: "Checked In", Aktual_CheckIn_Jam: jam, Aktual_CheckIn_Tgl: tanggal }, editor, "Manual");
      _logActivity_("Check-In", idReservasi, namaPenghuni, "Check-In manual oleh petugas (" + editor + ").", "Manual");
    } else if (type === "CHECK_OUT") {
      sheet.getRange(row, 25).setValue(jam);       // Y: Aktual_CheckOut_Jam
      sheet.getRange(row, 26).setValue(tanggal);   // Z: Aktual_CheckOut_Tgl
      sheet.getRange(row, 29).setValue("Checked Out"); // AC: Status
      sheet.getRange(row, COL_AUTO_CHECKOUT).setValue(""); // check-out MANUAL, bukan otomatis
      sheet.getRange(row, COL_AUTO_CHECKOUT_AT).setValue("");
      _stampUpdated_(sheet, row, editor);
      _writeAuditDiff_(idReservasi, namaPenghuni, oldObj,
        { Status_Reservasi: "Checked Out", Aktual_CheckOut_Jam: jam, Aktual_CheckOut_Tgl: tanggal }, editor, "Manual");
      _logActivity_("Check-Out Manual", idReservasi, namaPenghuni, "Check-Out manual oleh petugas (" + editor + ").", "Manual");
      // Unit baru saja kosong -> reservasi "Waiting Check-In" di unit ini bisa
      // langsung naik ke "Ready Check-In" tanpa menunggu scheduler per jam.
      try { runOccupancyStatusRefresh(); } catch (eRefresh) { /* abaikan */ }
    }

    return { success: true, message: "Status " + type + " berhasil diperbarui!" };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache(); // status Occupied unit HK ikut berubah bila data Penghuni berubah
  }
}

// ─── UPDATE RESERVASI (EDIT DATA PENGHUNI) — TextFinder, tanpa load semua data ───
// Dipanggil dari frontend saat admin mengedit data penghuni di tabel "Daftar Penghuni"
// untuk memperbaiki kesalahan input saat reservasi.
// CATATAN: Aktual_CheckIn/CheckOut (kolom 23-26) dan Status_Reservasi (kolom 29)
// SENGAJA TIDAK DISENTUH agar histori check-in/check-out & status penghuni
// tidak ikut hilang/berubah saat admin hanya membetulkan data (nama, instansi, kamar, dll).
function updateReservasi(idReservasi, formData) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    if (!idReservasi) return { success: false, message: "ID Reservasi tidak valid." };

    var finder = sheet.getRange("A:A").createTextFinder(idReservasi);
    var matches = finder.findAll();
    if (matches.length === 0) {
      return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan (mungkin sudah dihapus/diubah)." };
    }

    var row = matches[0].getRow();
    _ensurePenghuniSchema_(sheet);
    var editor = _resolveEditor_(formData);
    var oldObj = _readPenghuniRowObj_(sheet, row);

    // Kolom B–V (2–22): Tanggal_Reservasi s/d Rencana_Check_Out
    sheet.getRange(row, 2, 1, 21).setValues([[
      formData.tglReservasi || "",
      formData.nama || "",
      formData.jk || "",
      formData.nip || "",
      formData.instansi || "",
      formData.unitKerja || "",
      formData.hp || "",
      formData.email || "",
      formData.statusKepegawaian || "",
      formData.lainnya || "",
      formData.statusPerkawinan || "",
      formData.namaPasangan || "",
      formData.jmlAnak || "0",
      formData.tipePenghuni || "",
      formData.jmlPenghuni || "1",
      formData.rusun || "",
      formData.tower || "",
      formData.unit || "",
      formData.kamar || "",
      formData.rencanaCheckIn || "",
      formData.rencanaCheckOut || ""
    ]]);

    // Kolom AA–AB (27–28): Kebutuhan_Khusus, Keterangan
    sheet.getRange(row, 27, 1, 2).setValues([[
      formData.kebutuhanKhusus || "",
      formData.keterangan || ""
    ]]);

    // Kolom AD–AE (30–31): dokPersetujuan, fotoPenghuni
    // Jika admin tidak mengunggah ulang file baru, frontend akan mengirim ulang
    // URL lama sehingga tautan dokumen/foto tidak hilang.
    sheet.getRange(row, 30, 1, 2).setValues([[
      formData.dokPersetujuan || "",
      formData.fotoPenghuni || ""
    ]]);

    // Kolom AF (32): Rencana_Check_Out_Jam — sebelumnya TIDAK PERNAH tersimpan
    // sehingga Auto Check-Out selalu memakai default 12:00. Sekarang ikut
    // diperbarui agar konsisten dengan yang diisi admin di form edit.
    sheet.getRange(row, COL_RENCANA_CHECKOUT_JAM).setValue(formData.rencanaCheckOutJam || "12:00");

    // Tahap 3 — audit trail per field + stempel editor.
    _stampUpdated_(sheet, row, editor);
    var nChanged = _writeAuditDiff_(idReservasi, formData.nama || "", oldObj, _readPenghuniRowObj_(sheet, row), editor, "Manual");
    _logActivity_("Data Diperbarui", idReservasi, formData.nama || "", "Data reservasi/penghuni diperbarui oleh " + editor + " (" + nChanged + " field berubah).", "Manual");
    return { success: true, message: "Data penghuni berhasil diperbarui!" };
  } catch (e) {
    return { success: false, message: "Gagal memperbarui data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache(); // status Occupied unit HK ikut berubah bila data Penghuni berubah
  }
}

// ─── DELETE RESERVASI (HAPUS DATA PENGHUNI) — TextFinder, langsung deleteRow ───
// Dipanggil dari frontend saat admin menghapus data penghuni yang salah input
// pada tabel "Daftar Penghuni" (setelah konfirmasi via modal).
function deleteReservasi(idReservasi) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    if (!idReservasi) return { success: false, message: "ID Reservasi tidak valid." };

    var finder = sheet.getRange("A:A").createTextFinder(idReservasi);
    var matches = finder.findAll();
    if (matches.length === 0) {
      return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan (mungkin sudah dihapus sebelumnya)." };
    }

    var row = matches[0].getRow();
    var namaDihapus = sheet.getRange(row, 3).getValue();
    sheet.deleteRow(row);

    // Fitur 2: hapus juga seluruh anggota tambahan yang terhubung ke reservasi ini
    // supaya tidak ada data "yatim" tertinggal di sheet Anggota_Penghuni.
    _replaceAnggotaForReservasi_(idReservasi, []);

    _logActivity_("Reservasi Dihapus", idReservasi, namaDihapus, "Data penghuni dihapus oleh admin.", "Manual");
    return { success: true, message: "Data penghuni berhasil dihapus!" };
  } catch (e) {
    return { success: false, message: "Gagal menghapus data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache(); // status Occupied unit HK ikut berubah bila data Penghuni berubah
  }
}

// ═══════════════════════════════════════════════════════════════
// FITUR 5 — RESERVASI BOLEH DIBUAT MESKI UNIT MASIH TERISI
// ═══════════════════════════════════════════════════════════════
// KAPASITAS PER-KAMAR (permintaan baru): pengecekan konflik SEKARANG
// menghitung KEPALA (orang), bukan cuma "kamar sama = penuh":
//   - Kamar Utama : maksimal 2 orang dewasa. Bayi TIDAK dihitung ke batas
//     ini (boleh nambah bayi berapa pun tanpa mengurangi kuota 2 orang).
//   - Kamar Anak  : maksimal 1 orang dewasa per Kamar Anak. Anak-anak yang
//     menyertai TIDAK dihitung ke batas ini.
// "Orang dewasa" di sini = Penghuni Utama (selalu dihitung) + anggota yang
// Hubungan-nya BUKAN "Bayi"/"Anak ke-...".
function _kamarCapacityLimit_(kamar) {
  var k = String(kamar || "").trim();
  if (k.indexOf("Kamar Utama") === 0) return 2;
  if (k.indexOf("Kamar Anak") === 0) return 1;
  // FIX: Kamar kosong/tidak dikenal (data lama sebelum kolom Kamar ada,
  // atau baris legacy) dulu di-default ke kapasitas 1 -- ini yang
  // menyebabkan SATU Unit yang sudah punya penghuni di kamar mana pun
  // langsung dianggap "penuh" untuk permintaan baru di kamar lain yang
  // sebenarnya masih kosong. Kembalikan null = TIDAK ADA batas kapasitas
  // untuk kasus ambigu ini (sama seperti perilaku sebelum fitur kapasitas
  // per-Kamar ditambahkan) -- _checkUnitOverlap_ melewati pengecekan
  // kapasitas bila kapasitas null.
  return null;
}
function _isChildOrBabyHubungan_(h) {
  var s = String(h || "").trim();
  return s === "Bayi" || s.indexOf("Anak") === 0;
}
// Hitung jumlah "orang dewasa" dalam satu reservasi (Penghuni Utama + anggota
// yang bukan anak/bayi). anggotaList boleh berisi object dari form ({hubungan:...})
// ATAU dari sheet Anggota_Penghuni ({Hubungan:...}) — keduanya didukung.
function _hitungKepalaDewasa_(anggotaList) {
  var count = 1; // Penghuni Utama selalu dihitung
  (anggotaList || []).forEach(function (a) {
    var h = (a && (a.hubungan || a.Hubungan)) || "";
    if (!_isChildOrBabyHubungan_(h)) count++;
  });
  return count;
}

// ═══════════════════════════════════════════════════════════════
// Status baru yang dipakai: "Reserved", "Waiting Check-In", "Ready Check-In",
// "Checked In" (lama), "Checked Out" (lama). Aturan konflik dihitung per
// UNIT (Rusun+Tower+Nomor_Unit) — bukan lagi per Kamar — karena satu
// reservasi sekarang mewakili SATU unit untuk satu keluarga/rombongan
// (lihat Fitur 6). Data lama (per-Kamar) tetap terbaca & tetap dihitung
// dengan aturan yang sama, jadi tidak ada perubahan pada baris lama.
var STATUS_AKTIF_MENDATANG = ["Reserved", "Waiting Check-In", "Ready Check-In"];

// Mengecek konflik jadwal + KAPASITAS untuk sebuah Unit+Kamar pada rentang
// tanggal [checkIn, checkOut]. Mengembalikan:
//   { conflictWithCheckedIn: <row|null>, conflictWithPending: <row|null> }
// - conflictWithCheckedIn: KAPASITAS Kamar ini SUDAH PENUH oleh penghuni yang
//   SEDANG Checked In (mis. Kamar Utama sudah 2 orang). Ini BUKAN error —
//   sesuai Fitur 5, reservasi tetap boleh dibuat, hanya saja statusnya akan
//   menjadi "Waiting Check-In". Kalau kapasitas MASIH CUKUP (mis. Kamar
//   Utama baru terisi 1 dari 2), TIDAK dianggap konflik sama sekali.
// - conflictWithPending: ada reservasi lain (Reserved/Waiting/Ready) yang
//   rentang tanggalnya tumpang-tindih DAN total kepala (termasuk milik
//   permintaan ini) akan melebihi kapasitas Kamar. Ini KONFLIK NYATA dan
//   HARUS ditolak.
// newHeadcount: jumlah "orang dewasa" pada reservasi yang SEDANG diminta
//   (lihat _hitungKepalaDewasa_). Kalau tidak diisi (undefined/0) dan
//   excludeId diisi, dihitung otomatis dari data anggota reservasi itu
//   sendiri di Sheet (dipakai saat Check-In/Perpanjang, bukan saat create,
//   karena saat create anggotaList sudah tersedia langsung di pemanggil).
function _checkUnitOverlap_(rusun, tower, unit, checkInStr, checkOutStr, excludeId, kamar, newHeadcount) {
  var result = { conflictWithCheckedIn: null, conflictWithPending: null };
  var sheet = _getSheet("Penghuni");
  if (!sheet || !rusun || !unit) return result;

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return result;

  var reqStart = new Date(checkInStr);
  var reqEnd = new Date(checkOutStr);
  var reqValid = !isNaN(reqStart.getTime()) && !isNaN(reqEnd.getTime());
  var kamarNorm = kamar ? String(kamar).trim() : "";
  var kapasitas = _kamarCapacityLimit_(kamarNorm);

  var headcountBaru = newHeadcount && newHeadcount > 0 ? newHeadcount : 0;
  if (!headcountBaru) {
    if (excludeId) {
      var selfAnggota = getAnggotaByReservasi(excludeId);
      headcountBaru = _hitungKepalaDewasa_((selfAnggota && selfAnggota.data) || []);
    } else {
      headcountBaru = 1; // fallback aman: minimal 1 orang (Penghuni Utama)
    }
  }

  // Peta ID_Reservasi -> daftar anggota, diambil SEKALI (bukan per baris)
  // supaya tidak berulang kali baca Sheet Anggota_Penghuni.
  var anggotaMap = null;
  function _anggotaOf(id) {
    if (anggotaMap === null) {
      anggotaMap = {};
      var all = getAllAnggotaPenghuni();
      (all && all.data || []).forEach(function (a) {
        var rid = String(a.ID_Reservasi || "");
        if (!anggotaMap[rid]) anggotaMap[rid] = [];
        anggotaMap[rid].push(a);
      });
    }
    return anggotaMap[String(id)] || [];
  }

  var data = sheet.getRange(2, 1, lastRow - 1, 29).getValues(); // cukup s/d kolom AC (Status_Reservasi)

  var headcountCheckedIn = 0;    // total orang dewasa yg SEDANG Checked In di Kamar ini
  var contohCheckedInNama = null;
  var contohCheckedInCheckOut = null;
  var pendingRows = [];          // baris pending/reserved yang tanggalnya overlap

  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    var id = String(r[0] || "");
    if (excludeId && id === String(excludeId)) continue;
    if (String(r[16] || "") !== String(rusun)) continue;         // Rusun
    if (String(r[17] || "") !== String(tower)) continue;         // Tower
    if (String(r[18] || "") !== String(unit)) continue;          // Nomor_Unit
    // Satu Unit bisa dihuni beberapa Kamar (Utama/Anak 1/Anak 2) sekaligus
    // oleh penghuni berbeda -> konflik & kapasitas hanya relevan bila
    // Kamar-nya sama.
    var kamarLain = String(r[19] || "").trim();
    if (kamarNorm && kamarLain && kamarLain !== kamarNorm) continue;
    // Baris lama (legacy) tanpa kolom Kamar terisi: tidak jelas Kamar-nya
    // apa, jadi tidak dihitung ke kapasitas Kamar manapun (longgar, sama
    // seperti perilaku sebelumnya) — supaya Kamar lain yang spesifik &
    // masih kosong tetap bisa diisi/di-Check-In.
    if (!kamarLain && !!kamarNorm) continue;

    var status = String(r[28] || "").trim(); // Status_Reservasi
    if (status === "Checked In") {
      headcountCheckedIn += _hitungKepalaDewasa_(_anggotaOf(id));
      if (contohCheckedInNama === null) { contohCheckedInNama = r[2]; contohCheckedInCheckOut = r[21]; }
      continue;
    }
    if (STATUS_AKTIF_MENDATANG.indexOf(status) === -1) continue; // Checked Out/Ditolak/lainnya -> abaikan
    if (!reqValid) continue;
    var otherStart = new Date(String(r[20] || "")); // Rencana_Check_In
    var otherEnd = new Date(String(r[21] || ""));    // Rencana_Check_Out
    if (isNaN(otherStart.getTime()) || isNaN(otherEnd.getTime())) continue;

    // Dua rentang tanggal overlap jika mulaiA < selesaiB DAN mulaiB < selesaiA.
    if (reqStart < otherEnd && otherStart < reqEnd) {
      pendingRows.push({ id: id, nama: r[2], checkIn: r[20], checkOut: r[21], headcount: _hitungKepalaDewasa_(_anggotaOf(id)) });
    }
  }

  // Kapasitas terlampaui oleh penghuni yang SEDANG Checked In?
  // (kapasitas === null berarti Kamar kosong/tidak dikenal -> tidak ada
  // batas yang bisa ditegakkan, jangan blokir.)
  if (kapasitas !== null && contohCheckedInNama !== null && (headcountCheckedIn + headcountBaru) > kapasitas) {
    result.conflictWithCheckedIn = { id: null, nama: contohCheckedInNama, kamar: kamarNorm, checkOut: contohCheckedInCheckOut, terisi: headcountCheckedIn, kapasitas: kapasitas };
  }

  // Kapasitas terlampaui oleh reservasi lain yang jadwalnya tumpang-tindih?
  if (kapasitas !== null && pendingRows.length > 0) {
    var totalPendingHeadcount = pendingRows.reduce(function (s, p) { return s + p.headcount; }, 0);
    if ((totalPendingHeadcount + headcountBaru) > kapasitas) {
      var contohPending = pendingRows[0];
      result.conflictWithPending = { id: contohPending.id, nama: contohPending.nama, checkIn: contohPending.checkIn, checkOut: contohPending.checkOut };
    }
  }

  return result;
}


// Validasi ukuran & tipe file dokumen (Fitur 4): PDF/JPG/PNG, maksimal 10 MB.
// base64Data BOLEH kosong (dokumen memang opsional di beberapa alur, mis.
// tidak ganti file saat edit) — dalam hal itu validasi dilewati.
function _validateDocUpload_(base64Data, mimeType) {
  if (!base64Data) return { valid: true };
  var allowed = ["application/pdf", "image/jpeg", "image/jpg", "image/png"];
  if (mimeType && allowed.indexOf(mimeType) === -1) {
    return { valid: false, message: "Format file tidak didukung. Gunakan PDF, JPG, atau PNG." };
  }
  // Perkiraan ukuran asli dari panjang string base64 (setiap 4 karakter ≈ 3 byte).
  var approxBytes = Math.floor((base64Data.length * 3) / 4);
  var maxBytes = 10 * 1024 * 1024; // 10 MB
  if (approxBytes > maxBytes) {
    return { valid: false, message: "Ukuran file melebihi 10 MB." };
  }
  return { valid: true };
}

// ═══════════════════════════════════════════════════════════════
// ATURAN HUBUNGAN & KAPASITAS ANGGOTA PER JENIS KAMAR — DIHAPUS.
// Sebelumnya kapasitas dikunci 2 orang/kamar (termasuk Penghuni Utama) dan
// anggota ke-2+ harus berstatus pasangan/anak. Atas keputusan pengelola,
// KEDUA pembatasan ini dihapus: satu Kamar boleh diisi anggota keluarga
// dalam jumlah bebas (mis. keluarga besar 4 orang atau lebih) dengan jenis
// hubungan apa pun (Orang Tua, ART, Saudara, Ajudan, Pendamping, dst.).
// Fungsi-fungsi di bawah DIPERTAHANKAN (bukan dihapus) agar seluruh
// pemanggil existing (saveReservasiLengkap/updateReservasiLengkap) tetap
// berjalan, namun kini selalu meloloskan validasi.
// ═══════════════════════════════════════════════════════════════
var KAMAR_CAPACITY_ANGGOTA = {}; // Dikosongkan: tidak ada lagi batas kapasitas per Kamar.
function _isAnakHubungan_(h) {
  return typeof h === "string" && h.indexOf("Anak") === 0;
}
function _isPasanganHubungan_(h) {
  return h === "Istri" || h === "Suami";
}
function _validateAnggotaKamarRules_(kamar, primaryJk, anggotaList) {
  return { valid: true }; // Tidak ada lagi pembatasan kapasitas & hubungan per Kamar.
}

// ═══════════════════════════════════════════════════════════════
// FITUR 6 — RESERVASI SATU UNIT, SATU FORM (penghuni utama + anggota +
// 3 dokumen sekaligus dalam satu submit).
// ═══════════════════════════════════════════════════════════════
// formData: sama seperti saveReservasi(), ditambah 3 field dokumen terpisah
//   (dokSuratPermohonan, dokPersetujuan, dokSIP — masing-masing berisi URL
//   hasil upload, BUKAN base64; upload file dilakukan lewat uploadToDrive()
//   terlebih dulu di frontend seperti alur lama).
// anggotaList: array of { nama, nik, jk, tglLahir, hubungan, hubunganLainnya, hp }
function saveReservasiLengkap(formData, anggotaList) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan. Jalankan setupDatabase terlebih dahulu." };
    _ensurePenghuniSchema_(sheet);

    if (!formData || !formData.rusun || !formData.unit) {
      return { success: false, message: "Rusun/Unit wajib diisi." };
    }
    if (!formData.rencanaCheckIn || !formData.rencanaCheckOut) {
      return { success: false, message: "Tanggal Check-In dan Check-Out wajib diisi." };
    }
    if (formData.rencanaCheckOut < formData.rencanaCheckIn) {
      return { success: false, message: "Tanggal Check-Out tidak boleh sebelum Check-In." };
    }
    if (formData.tglReservasi && formData.rencanaCheckIn < formData.tglReservasi) {
      return { success: false, message: "Tanggal Check-In tidak boleh sebelum Tanggal Reservasi." };
    }

    var aturanAnggota = _validateAnggotaKamarRules_(formData.kamar, formData.jk, anggotaList);
    if (!aturanAnggota.valid) {
      return { success: false, message: aturanAnggota.message };
    }

    var overlap = _checkUnitOverlap_(formData.rusun, formData.tower, formData.unit, formData.rencanaCheckIn, formData.rencanaCheckOut, null, formData.kamar, _hitungKepalaDewasa_(anggotaList));
    if (overlap.conflictWithPending) {
      return {
        success: false,
        message: "Unit ini sudah memiliki reservasi lain (" + overlap.conflictWithPending.nama + ") pada rentang tanggal " +
          overlap.conflictWithPending.checkIn + " s/d " + overlap.conflictWithPending.checkOut + ". Pilih tanggal lain atau unit lain."
      };
    }

    // Tentukan status awal (Fitur 5).
    var status;
    var todayStr = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, "yyyy-MM-dd");
    if (overlap.conflictWithCheckedIn) {
      status = "Waiting Check-In"; // unit masih dihuni penghuni lama -> menunggu
    } else if (formData.rencanaCheckIn <= todayStr) {
      status = "Ready Check-In";   // sudah waktunya & unit kosong -> siap check-in
    } else {
      status = "Reserved";         // reservasi untuk masa depan
    }

    var id = "RSN-" + Date.now();
    var editor = _resolveEditor_(formData);
    var nowTs = new Date();

    sheet.appendRow([
      id,
      formData.tglReservasi || "",
      formData.nama || "",
      formData.jk || "",
      formData.nip || "",
      formData.instansi || "",
      formData.unitKerja || "",
      formData.hp || "",
      formData.email || "",
      formData.statusKepegawaian || "",
      formData.lainnya || "",
      formData.statusPerkawinan || "",
      formData.namaPasangan || "",
      formData.jmlAnak || "0",
      formData.tipePenghuni || "",
      String((anggotaList || []).length + 1), // Jumlah_Penghuni_Kamar = seluruh anggota + penghuni utama
      formData.rusun || "",
      formData.tower || "",
      formData.unit || "",
      formData.kamar || "",
      formData.rencanaCheckIn || "",
      formData.rencanaCheckOut || "",
      "", "", "", "",
      formData.kebutuhanKhusus || "",
      formData.keterangan || "",
      status,
      formData.dokPersetujuan || "",
      formData.fotoPenghuni || "",
      formData.rencanaCheckOutJam || "12:00",
      "",
      formData.dokSuratPermohonan || "",
      formData.dokSIP || "",
      // ── Tahap 3 (AJ–AQ) ──
      nowTs,                                             // Created_At
      nowTs,                                             // Updated_At
      editor,                                            // Edited_By
      "",                                                // Auto_CheckOut_At
      formData.relationshipStatus || "",                 // Relationship_Status — hanya diisi untuk penghuni berkeluarga (Status_Perkawinan = Kawin); kosong = sama seperti sebelumnya
      "", "", ""                                         // Notif_H3_At, Notif_H1_At, Notif_Ready_At
    ]);

    _replaceAnggotaForReservasi_(id, anggotaList || []);

    _logActivity_("Reservasi Baru", id, formData.nama || "",
      "Reservasi baru (" + ((anggotaList || []).length + 1) + " penghuni) dibuat oleh " + editor + ", status: " + status + ".", "Manual");
    if (status === "Waiting Check-In") {
      _logActivity_("Notifikasi Waiting Check-In", id, formData.nama || "",
        "Kamar " + (formData.kamar || "") + " sudah penuh (" + overlap.conflictWithCheckedIn.terisi + "/" + overlap.conflictWithCheckedIn.kapasitas + " orang, masih dihuni " + overlap.conflictWithCheckedIn.nama + ", rencana check-out " + overlap.conflictWithCheckedIn.checkOut + "). Reservasi menunggu Kamar kosong.", "Sistem");
    }

    return { success: true, message: "Reservasi berhasil disimpan dengan ID: " + id + " (status: " + status + ").", id: id, status: status };
  } catch (e) {
    return { success: false, message: "Gagal menyimpan data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateAnggotaCache_();
    _invalidateHKBundleCache();
  }
}

// Versi edit dari saveReservasiLengkap(): memperbarui baris reservasi +
// mengganti seluruh daftar anggotanya sekaligus.
function updateReservasiLengkap(idReservasi, formData, anggotaList) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan." };
    if (!idReservasi) return { success: false, message: "ID Reservasi tidak valid." };
    _ensurePenghuniSchema_(sheet);

    var finder = sheet.getRange("A:A").createTextFinder(idReservasi);
    var matches = finder.findAll();
    if (matches.length === 0) {
      return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan (mungkin sudah dihapus/diubah)." };
    }

    if (formData.rencanaCheckIn && formData.rencanaCheckOut && formData.rencanaCheckOut < formData.rencanaCheckIn) {
      return { success: false, message: "Tanggal Check-Out tidak boleh sebelum Check-In." };
    }
    if (formData.tglReservasi && formData.rencanaCheckIn && formData.rencanaCheckIn < formData.tglReservasi) {
      return { success: false, message: "Tanggal Check-In tidak boleh sebelum Tanggal Reservasi." };
    }

    var aturanAnggota = _validateAnggotaKamarRules_(formData.kamar, formData.jk, anggotaList);
    if (!aturanAnggota.valid) {
      return { success: false, message: aturanAnggota.message };
    }

    var overlap = _checkUnitOverlap_(formData.rusun, formData.tower, formData.unit, formData.rencanaCheckIn, formData.rencanaCheckOut, idReservasi, formData.kamar, _hitungKepalaDewasa_(anggotaList));
    if (overlap.conflictWithPending) {
      return {
        success: false,
        message: "Unit ini sudah memiliki reservasi lain (" + overlap.conflictWithPending.nama + ") pada rentang tanggal " +
          overlap.conflictWithPending.checkIn + " s/d " + overlap.conflictWithPending.checkOut + ". Pilih tanggal lain atau unit lain."
      };
    }

    var row = matches[0].getRow();
    var editor = _resolveEditor_(formData);
    var oldObj = _readPenghuniRowObj_(sheet, row);
    var statusSaatIni = String(oldObj.Status_Reservasi || "").trim();

    // Status "Checked In"/"Checked Out" TIDAK diubah otomatis lewat form edit
    // (itu hasil aksi Check-In/Check-Out, bukan hasil edit data). Untuk status
    // yang masih berupa rencana (Reserved/Waiting/Ready/Menunggu Verifikasi/
    // Ditolak), status dihitung ulang mengikuti aturan Fitur 5 yang sama
    // seperti saat membuat reservasi baru.
    var statusBaru = statusSaatIni;
    if (STATUS_AKTIF_MENDATANG.indexOf(statusSaatIni) !== -1) {
      var todayStr = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, "yyyy-MM-dd");
      if (overlap.conflictWithCheckedIn) {
        statusBaru = "Waiting Check-In";
      } else if (formData.rencanaCheckIn && formData.rencanaCheckIn <= todayStr) {
        statusBaru = "Ready Check-In";
      } else {
        statusBaru = "Reserved";
      }
    }

    sheet.getRange(row, 2, 1, 21).setValues([[
      formData.tglReservasi || "",
      formData.nama || "",
      formData.jk || "",
      formData.nip || "",
      formData.instansi || "",
      formData.unitKerja || "",
      formData.hp || "",
      formData.email || "",
      formData.statusKepegawaian || "",
      formData.lainnya || "",
      formData.statusPerkawinan || "",
      formData.namaPasangan || "",
      formData.jmlAnak || "0",
      formData.tipePenghuni || "",
      String((anggotaList || []).length + 1),
      formData.rusun || "",
      formData.tower || "",
      formData.unit || "",
      formData.kamar || "",
      formData.rencanaCheckIn || "",
      formData.rencanaCheckOut || ""
    ]]);

    sheet.getRange(row, 27, 1, 2).setValues([[
      formData.kebutuhanKhusus || "",
      formData.keterangan || ""
    ]]);

    sheet.getRange(row, 29).setValue(statusBaru);

    sheet.getRange(row, 30, 1, 2).setValues([[
      formData.dokPersetujuan || "",
      formData.fotoPenghuni || ""
    ]]);

    sheet.getRange(row, COL_RENCANA_CHECKOUT_JAM).setValue(formData.rencanaCheckOutJam || "12:00");
    sheet.getRange(row, COL_DOK_SURAT_PERMOHONAN).setValue(formData.dokSuratPermohonan || "");
    sheet.getRange(row, COL_DOK_SIP).setValue(formData.dokSIP || "");
    // Status penghuni hanya untuk yang berkeluarga; bila tidak, dikosongkan.
    sheet.getRange(row, COL_RELATIONSHIP_STATUS).setValue(String(formData.statusPerkawinan || "") === "Kawin" ? (formData.relationshipStatus || "") : "");
    // Bila tanggal check-out digeser, notifikasi H-3/H-1 harus bisa dikirim ulang.
    if (String(oldObj.Rencana_Check_Out || "") !== String(formData.rencanaCheckOut || "")) {
      sheet.getRange(row, COL_NOTIF_H3_AT, 1, 2).setValues([["", ""]]);
    }

    // Tahap 3 — audit trail per field (nilai lama vs baru) + stempel editor.
    _stampUpdated_(sheet, row, editor);
    var nChanged = _writeAuditDiff_(idReservasi, formData.nama || "", oldObj, _readPenghuniRowObj_(sheet, row), editor, "Manual");

    _replaceAnggotaForReservasi_(idReservasi, anggotaList || []);

    _logActivity_("Data Diperbarui", idReservasi, formData.nama || "",
      "Data reservasi/penghuni + " + (anggotaList || []).length + " anggota diperbarui oleh " + editor + " (" + nChanged + " field berubah).", "Manual");
    return { success: true, message: "Data penghuni berhasil diperbarui!", status: statusBaru };
  } catch (e) {
    return { success: false, message: "Gagal memperbarui data: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateAnggotaCache_();
    _invalidateHKBundleCache();
  }
}

// Statistik unit untuk dashboard occupancy (Fitur 5). CATATAN PENTING:
// aplikasi ini tidak memiliki tabel master "seluruh unit yang ada" (Unit
// hanyalah pilihan bebas di form) — sehingga "Unit Kosong" di sini dihitung
// dari unit-unit yang PERNAH punya riwayat reservasi (bukan seluruh unit
// fisik yang ada di kompleks). Ini dijelaskan juga di dokumentasi.
function getOccupancyDashboardStats() {
  try {
    var sheet = _getSheet("Penghuni");
    var totalUnit = _totalUnitMaster_();
    if (!sheet) return { success: true, unitTerisi: 0, unitKosong: totalUnit, waitingCheckIn: 0, readyCheckIn: 0 };
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, unitTerisi: 0, unitKosong: totalUnit, waitingCheckIn: 0, readyCheckIn: 0 };

    var data = sheet.getRange(2, 1, lastRow - 1, 29).getValues();
    var unitOccupied = {};
    var waitingCheckIn = 0, readyCheckIn = 0;

    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      var status = String(r[28] || "").trim();
      if (status === "Waiting Check-In") waitingCheckIn++;
      if (status === "Ready Check-In") readyCheckIn++;

      var key = r[16] + "|" + r[17] + "|" + r[18]; // Rusun|Tower|Unit
      if (status === "Checked In") unitOccupied[key] = true;
    }

    var unitTerisi = Object.keys(unitOccupied).length;
    return {
      success: true,
      unitTerisi: unitTerisi,
      // Unit kosong harus berbasis master unit fisik, bukan jumlah reservasi pending.
      unitKosong: Math.max(0, totalUnit - unitTerisi),
      waitingCheckIn: waitingCheckIn,
      readyCheckIn: readyCheckIn
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ═══════════════════════════════════════════════════════════════
// FITUR 1 — AUTO CHECK-OUT OTOMATIS (scheduler + catch-up saat app dibuka)
// ═══════════════════════════════════════════════════════════════
// Zona waktu operasional Rusun ASN IKN: WITA (UTC+8). "Etc/GMT-8" pada
// Apps Script/Java TimeZone berarti UTC+8 (tanda pada alias Etc/GMT dibalik).
var RUSUN_TIMEZONE = "Etc/GMT-8";

// Memindai seluruh penghuni berstatus "Checked In" yang tanggal+jam Rencana
// Check-Out-nya sudah lewat, lalu mengubah statusnya menjadi "Checked Out"
// secara otomatis (menandai Auto_CheckOut = "Ya" agar bisa dibedakan dari
// check-out manual oleh petugas). Dipanggil oleh:
//   1) Trigger terjadwal (lihat _ensureAutoCheckOutTrigger_) — berjalan di
//      server TANPA perlu ada admin yang membuka aplikasi.
//   2) Frontend saat aplikasi dibuka/disinkronkan (catch-up jika ada yang
//      terlewat selagi trigger belum sempat berjalan).
function runAutoCheckOutScan() {
  var lock = LockService.getScriptLock();
  var gotLock = false;
  try {
    gotLock = lock.tryLock(15000);
  } catch (eLock) {
    gotLock = false;
  }
  if (!gotLock) {
    return { success: false, message: "Proses Auto Check-Out lain sedang berjalan, dilewati.", processed: 0 };
  }

  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan.", processed: 0 };
    _ensurePenghuniSchema_(sheet);

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, processed: 0 };

    var data = sheet.getRange(2, 1, lastRow - 1, COL_AUTO_CHECKOUT).getValues();
    var now = new Date();
    var updates = [];
    var logRows = [];

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var status = String(row[28] || "").trim(); // AC: Status_Reservasi
      if (status !== "Checked In") continue;

      var outDateStr = String(row[21] || "").trim(); // V: Rencana_Check_Out
      if (!outDateStr) continue;
      var outTimeStr = String(row[COL_RENCANA_CHECKOUT_JAM - 1] || "").trim() || "12:00"; // AF

      var target = new Date(outDateStr + "T" + (/^\d{2}:\d{2}$/.test(outTimeStr) ? outTimeStr : "12:00") + ":00");
      if (isNaN(target.getTime())) continue;
      if (now < target) continue; // belum lewat waktunya

      var sheetRow = i + 2;
      var jamStr = Utilities.formatDate(now, RUSUN_TIMEZONE, "HH:mm");
      var tglStr = Utilities.formatDate(now, RUSUN_TIMEZONE, "yyyy-MM-dd");

      updates.push({ row: sheetRow, jam: jamStr, tgl: tglStr });
      logRows.push([
        "LOG-" + Date.now() + "-" + i,
        new Date(),
        "Auto Check-Out",
        row[0],
        row[2],
        "Otomatis check-out karena melewati batas waktu (" + outDateStr + " " + outTimeStr + ")",
        "Scheduler"
      ]);
    }

    updates.forEach(function (u) {
      sheet.getRange(u.row, 25).setValue(u.jam);            // Y: Aktual_CheckOut_Jam
      sheet.getRange(u.row, 26).setValue(u.tgl);             // Z: Aktual_CheckOut_Tgl
      sheet.getRange(u.row, 29).setValue("Checked Out");     // AC: Status_Reservasi
      sheet.getRange(u.row, COL_AUTO_CHECKOUT).setValue("Ya"); // AG: Auto_CheckOut
      // Tahap 3: timestamp eksekusi + stempel editor "system" + audit trail
      sheet.getRange(u.row, COL_AUTO_CHECKOUT_AT).setValue(now);
      _stampUpdated_(sheet, u.row, "system (auto check-out)");
      _writeAuditDiff_(data[u.row - 2][0], data[u.row - 2][2], { Status_Reservasi: "Checked In", Aktual_CheckOut_Jam: "", Aktual_CheckOut_Tgl: "" },
        { Status_Reservasi: "Checked Out", Aktual_CheckOut_Jam: u.jam, Aktual_CheckOut_Tgl: u.tgl }, "system (auto check-out)", "Scheduler");
    });

    if (logRows.length > 0) _logActivityBatch_(logRows);
    if (updates.length > 0) {
      _invalidatePenghuniCache();
      _invalidateHKBundleCache();
    }

    return { success: true, processed: updates.length };
  } catch (e) {
    return { success: false, message: e.toString(), processed: 0 };
  } finally {
    lock.releaseLock();
  }
}

// Memasang trigger terjadwal (setiap jam) yang menjalankan runAutoCheckOutScan()
// di server, TANPA perlu ada yang membuka aplikasi. Idempotent — mengecek
// trigger yang sudah ada terlebih dahulu agar tidak terpasang dobel.
function _ensureAutoCheckOutTrigger_() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    var already = triggers.some(function (t) {
      return t.getHandlerFunction() === "runScheduledMaintenance";
    });
    if (already) return "Scheduler Auto Check-Out & Refresh Status sudah aktif.";

    ScriptApp.newTrigger("runScheduledMaintenance")
      .timeBased()
      .everyHours(1)
      .create();
    return "Scheduler Auto Check-Out & Refresh Status berhasil dipasang (berjalan tiap 1 jam).";
  } catch (e) {
    // Biasanya gagal karena izin OAuth belum diberikan saat setupDatabase()
    // dijalankan lewat pemanggilan tak langsung. Admin cukup menjalankan
    // installAutoCheckOutTrigger() sekali secara manual dari editor Apps Script.
    return "Scheduler belum terpasang otomatis (" + e.toString() + "). Jalankan fungsi installAutoCheckOutTrigger() sekali dari editor Apps Script.";
  }
}

// Dipanggil manual (sekali) oleh admin dari editor Apps Script apabila
// pemasangan otomatis lewat setupDatabase() gagal karena izin OAuth.
function installAutoCheckOutTrigger() {
  return _ensureAutoCheckOutTrigger_();
}

// Fungsi yang benar-benar dipanggil oleh trigger terjadwal. Menjalankan
// KEDUA proses pemeliharaan otomatis secara berurutan:
//   1) Auto Check-Out (Fitur 1)
//   2) Refresh status Waiting/Ready Check-In (Fitur 5)
// Digabung dalam satu fungsi supaya hanya perlu SATU trigger terjadwal.
function runScheduledMaintenance() {
  var coResult = runAutoCheckOutScan();
  var statusResult = runOccupancyStatusRefresh();
  // Tahap 3: notifikasi H-3 / H-1 sebelum check-out (dicatat sekali per tahap).
  var notifResult = runNotificationScan();
  return { success: true, autoCheckOut: coResult, statusRefresh: statusResult, notifikasi: notifResult };
}

// ═══════════════════════════════════════════════════════════════
// FITUR 5 (lanjutan) — refresh otomatis status Waiting/Ready Check-In.
// ═══════════════════════════════════════════════════════════════
// Dipanggil oleh scheduler (tiap jam) & saat aplikasi dibuka. Menaikkan:
//   - "Reserved"         -> "Ready Check-In"   saat tgl Check-In sudah tiba.
//   - "Waiting Check-In" -> "Ready Check-In"   saat tgl Check-In sudah tiba
//                                               DAN unit sudah tidak ada
//                                               penghuni lama yang Checked In.
// Status "Waiting Check-In" yang unitnya MASIH ada penghuni Checked In
// dibiarkan apa adanya (menunggu, sesuai Fitur 5).
function runOccupancyStatusRefresh() {
  var lock = LockService.getScriptLock();
  var gotLock = false;
  try { gotLock = lock.tryLock(15000); } catch (eLock) { gotLock = false; }
  if (!gotLock) return { success: false, message: "Proses lain sedang berjalan, dilewati.", processed: 0 };

  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: true, processed: 0 };
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, processed: 0 };

    var data = sheet.getRange(2, 1, lastRow - 1, 29).getValues();
    var todayStr = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, "yyyy-MM-dd");

    // Peta ID_Reservasi -> anggota (untuk hitung kepala dewasa), diambil sekali.
    var anggotaMapRefresh = {};
    (function () {
      var all = getAllAnggotaPenghuni();
      (all && all.data || []).forEach(function (a) {
        var rid = String(a.ID_Reservasi || "");
        if (!anggotaMapRefresh[rid]) anggotaMapRefresh[rid] = [];
        anggotaMapRefresh[rid].push(a);
      });
    })();

    // Peta unit+Kamar -> total ORANG DEWASA yang sedang Checked In di Kamar
    // tsb saat ini (bukan sekadar boolean "ada/tidak"), supaya kapasitas
    // per-Kamar (Kamar Utama 2 orang, Kamar Anak 1 orang) dihormati: kalau
    // baru terisi 1 dari 2 kuota Kamar Utama, reservasi lain yang menunggu
    // TETAP harus bisa dipromosikan ke "Ready Check-In".
    // Satu Unit bisa dihuni beberapa Kamar (Utama/Anak 1/Anak 2) sekaligus
    // oleh penghuni berbeda, jadi kunci peta HARUS menyertakan Kamar —
    // kalau tidak, penghuni Checked In di satu Kamar akan salah dianggap
    // "unit masih penuh" untuk Kamar lain yang sebenarnya kosong.
    var unitHeadcount = {};
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][28] || "").trim() === "Checked In") {
        var key = data[i][16] + "|" + data[i][17] + "|" + data[i][18] + "|" + String(data[i][19] || "").trim();
        var hc = _hitungKepalaDewasa_(anggotaMapRefresh[String(data[i][0] || "")] || []);
        unitHeadcount[key] = (unitHeadcount[key] || 0) + hc;
      }
    }

    var updates = [];
    var logRows = [];
    for (var j = 0; j < data.length; j++) {
      var row = data[j];
      var status = String(row[28] || "").trim();
      if (status !== "Reserved" && status !== "Waiting Check-In") continue;

      var checkInDate = String(row[20] || "").trim();
      if (!checkInDate || checkInDate > todayStr) continue; // belum waktunya

      var key2 = row[16] + "|" + row[17] + "|" + row[18] + "|" + String(row[19] || "").trim();
      var kapasitas2 = _kamarCapacityLimit_(String(row[19] || ""));
      var headcountIni = _hitungKepalaDewasa_(anggotaMapRefresh[String(row[0] || "")] || []);
      var masihPenuh = kapasitas2 !== null && ((unitHeadcount[key2] || 0) + headcountIni) > kapasitas2;

      var statusBaru = null;
      if (status === "Reserved" && !masihPenuh) statusBaru = "Ready Check-In";
      else if (status === "Waiting Check-In" && !masihPenuh) statusBaru = "Ready Check-In";

      if (statusBaru) {
        updates.push({ row: j + 2, status: statusBaru, from: status, id: row[0], nama: row[2] });
        logRows.push(["LOG-" + Date.now() + "-" + j, new Date(), "Status Diperbarui", row[0], row[2],
          "Status otomatis berubah dari '" + status + "' menjadi '" + statusBaru + "'.", "Scheduler"]);
        // Tahap 3 — notifikasi "unit siap ditempati" untuk reservasi yang tadinya menunggu.
        if (status === "Waiting Check-In") {
          logRows.push(["LOG-" + Date.now() + "-R" + j, new Date(), "Notifikasi Unit Siap", row[0], row[2],
            "Unit " + row[16] + " T" + row[17] + " U" + row[18] + " sudah kosong. Reservasi siap Check-In.", "Sistem"]);
        }
      }
    }

    _ensurePenghuniSchema_(sheet);
    var nowRefresh = new Date();
    updates.forEach(function (u) {
      sheet.getRange(u.row, 29).setValue(u.status);
      _writeAuditDiff_(u.id, u.nama, { Status_Reservasi: u.from }, { Status_Reservasi: u.status }, "system (scheduler)", "Scheduler");
      if (u.from === "Waiting Check-In") sheet.getRange(u.row, COL_NOTIF_READY_AT).setValue(nowRefresh);
    });
    if (logRows.length > 0) _logActivityBatch_(logRows);
    if (updates.length > 0) { _invalidatePenghuniCache(); _invalidateHKBundleCache(); }

    return { success: true, processed: updates.length };
  } catch (e) {
    return { success: false, message: e.toString(), processed: 0 };
  } finally {
    lock.releaseLock();
  }
}

// Statistik untuk 3 indikator dashboard yang diminta:
// "Auto Check-Out Hari Ini", "Sudah Auto Check-Out", "Terlambat Check-Out".
function getAutoCheckOutDashboardStats() {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: true, hariIni: 0, totalAuto: 0, terlambat: 0 };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, hariIni: 0, totalAuto: 0, terlambat: 0 };

    _ensurePenghuniSchema_(sheet);
    var data = sheet.getRange(2, 1, lastRow - 1, COL_AUTO_CHECKOUT).getValues();
    var now = new Date();
    var todayStr = Utilities.formatDate(now, RUSUN_TIMEZONE, "yyyy-MM-dd");

    var hariIni = 0, totalAuto = 0, terlambat = 0;
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var status = String(row[28] || "").trim();
      var autoFlag = String(row[COL_AUTO_CHECKOUT - 1] || "").trim();
      var tglCheckoutAktual = String(row[25] || "").trim();

      if (autoFlag === "Ya") {
        totalAuto++;
        if (tglCheckoutAktual === todayStr) hariIni++;
      }

      if (status === "Checked In") {
        var outDateStr = String(row[21] || "").trim();
        var outTimeStr = String(row[COL_RENCANA_CHECKOUT_JAM - 1] || "").trim() || "12:00";
        if (outDateStr) {
          var target = new Date(outDateStr + "T" + (/^\d{2}:\d{2}$/.test(outTimeStr) ? outTimeStr : "12:00") + ":00");
          if (!isNaN(target.getTime()) && now >= target) terlambat++;
        }
      }
    }

    return { success: true, hariIni: hariIni, totalAuto: totalAuto, terlambat: terlambat };
  } catch (e) {
    return { success: false, message: e.toString(), hariIni: 0, totalAuto: 0, terlambat: 0 };
  }
}

// ═══════════════════════════════════════════════════════════════
// TAHAP 3 — PERPANJANG MASA HUNI (fungsi ini dipanggil frontend lewat tombol
// "Perpanjang Sewa" pada notifikasi H-1, tetapi SEBELUMNYA TIDAK ADA di
// Code.gs — bug lama: tombol selalu gagal "function not found").
// ═══════════════════════════════════════════════════════════════
function perpanjangSewa(idReservasi, tglCheckOutBaru, dokSipBaru, editedBy) {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: false, message: "Sheet 'Penghuni' tidak ditemukan." };
    if (!idReservasi || !tglCheckOutBaru) return { success: false, message: "ID Reservasi dan tanggal check-out baru wajib diisi." };

    var matches = sheet.getRange("A:A").createTextFinder(idReservasi).findAll();
    if (matches.length === 0) return { success: false, message: "Data dengan ID " + idReservasi + " tidak ditemukan." };
    var row = matches[0].getRow();
    _ensurePenghuniSchema_(sheet);
    var editor = _resolveEditor_(editedBy);
    var oldObj = _readPenghuniRowObj_(sheet, row);

    if (oldObj.Rencana_Check_In && String(tglCheckOutBaru) < String(oldObj.Rencana_Check_In)) {
      return { success: false, message: "Tanggal Check-Out baru tidak boleh sebelum tanggal Check-In." };
    }
    // Perpanjangan tidak boleh menabrak reservasi lain yang sudah antre di unit ini.
    var ov = _checkUnitOverlap_(oldObj.Rusun, oldObj.Tower, oldObj.Nomor_Unit, oldObj.Rencana_Check_In, tglCheckOutBaru, idReservasi, oldObj.Kamar);
    if (ov.conflictWithPending) {
      return { success: false, message: "Perpanjangan bentrok dengan reservasi " + ov.conflictWithPending.nama + " (" + ov.conflictWithPending.checkIn + " s/d " + ov.conflictWithPending.checkOut + ") di unit yang sama." };
    }

    sheet.getRange(row, 22).setValue(tglCheckOutBaru); // V: Rencana_Check_Out
    if (dokSipBaru) sheet.getRange(row, COL_DOK_SIP).setValue(dokSipBaru);
    sheet.getRange(row, COL_NOTIF_H3_AT, 1, 2).setValues([["", ""]]); // reset agar H-3/H-1 dikirim ulang untuk tanggal baru
    _stampUpdated_(sheet, row, editor);
    _writeAuditDiff_(idReservasi, oldObj.Nama_Penghuni, oldObj, { Rencana_Check_Out: tglCheckOutBaru, dokSIP: dokSipBaru || oldObj.dokSIP }, editor, "Manual");
    _logActivity_("Perpanjang Masa Huni", idReservasi, oldObj.Nama_Penghuni,
      "Rencana Check-Out diperpanjang dari " + oldObj.Rencana_Check_Out + " menjadi " + tglCheckOutBaru + " oleh " + editor + ".", "Manual");
    return { success: true, message: "Masa huni berhasil diperpanjang sampai " + tglCheckOutBaru + "." };
  } catch (e) {
    return { success: false, message: "Gagal memperpanjang: " + e.toString() };
  } finally {
    _invalidatePenghuniCache();
    _invalidateHKBundleCache();
  }
}

// ═══════════════════════════════════════════════════════════════
// TAHAP 3 — NOTIFIKASI SISTEM
// ═══════════════════════════════════════════════════════════════
// runNotificationScan(): dijalankan scheduler (tiap jam) + saat aplikasi
// dibuka. Untuk setiap penghuni Checked In, bila hari ini = H-3 atau H-1
// (atau sudah lewat titik itu dan belum pernah dicatat), tulis satu baris
// Log_Aktivitas ("Notifikasi H-3"/"Notifikasi H-1") dan stempel kolom
// Notif_H3_At/Notif_H1_At agar tidak dobel. E-mail ke penghuni HANYA
// dikirim bila Script Property NOTIF_EMAIL_ENABLED = "true" (default mati,
// menghindari kuota MailApp terpakai tanpa disengaja).
function _notifEmailEnabled_() {
  try { return String(PropertiesService.getScriptProperties().getProperty("NOTIF_EMAIL_ENABLED") || "").toLowerCase() === "true"; }
  catch (e) { return false; }
}

function _daysBetween_(todayStr, targetStr) {
  var a = new Date(todayStr + "T00:00:00"), b = new Date(targetStr + "T00:00:00");
  if (isNaN(a.getTime()) || isNaN(b.getTime())) return null;
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

function runNotificationScan() {
  try {
    var sheet = _getSheet("Penghuni");
    if (!sheet) return { success: true, processed: 0 };
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, processed: 0 };
    _ensurePenghuniSchema_(sheet);

    var data = sheet.getRange(2, 1, lastRow - 1, PENGHUNI_HEADERS_FULL.length).getValues();
    var now = new Date();
    var todayStr = Utilities.formatDate(now, RUSUN_TIMEZONE, "yyyy-MM-dd");
    var emailOn = _notifEmailEnabled_();
    var logRows = [];
    var processed = 0;

    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      if (String(r[28] || "").trim() !== "Checked In") continue;
      var outStr = String(r[21] || "").trim();
      if (!outStr) continue;
      var sisa = _daysBetween_(todayStr, outStr);
      if (sisa === null) continue;

      var tahapan = [
        { hari: 3, col: COL_NOTIF_H3_AT, label: "H-3" },
        { hari: 1, col: COL_NOTIF_H1_AT, label: "H-1" }
      ];
      for (var t = 0; t < tahapan.length; t++) {
        var th = tahapan[t];
        var sudah = String(r[th.col - 1] || "").trim();
        if (sudah) continue;
        if (sisa > th.hari) continue;   // belum waktunya
        if (sisa < 0) continue;         // sudah lewat check-out: ranah auto check-out, bukan pengingat
        // Catat pengingat (dan kirim e-mail bila diaktifkan)
        var detail = "Pengingat " + th.label + ": rencana check-out " + outStr + " " + (String(r[COL_RENCANA_CHECKOUT_JAM - 1] || "12:00")) +
          " untuk unit " + r[16] + " T" + r[17] + " U" + r[18] + ".";
        logRows.push(["LOG-" + Date.now() + "-N" + i + t, now, "Notifikasi " + th.label, r[0], r[2], detail, "Sistem"]);
        sheet.getRange(i + 2, th.col).setValue(now);
        processed++;
        if (emailOn && r[8]) {
          try {
            MailApp.sendEmail({
              to: String(r[8]),
              subject: "[Rusun ASN IKN] Pengingat Check-Out " + th.label + " — " + outStr,
              body: "Yth. " + r[2] + ",\n\n" + detail + "\n\nMohon menyiapkan proses check-out atau menghubungi petugas untuk perpanjangan.\n\nPesan ini dibuat otomatis oleh sistem."
            });
          } catch (eMail) { /* abaikan kegagalan e-mail */ }
        }
      }
    }
    if (logRows.length > 0) _logActivityBatch_(logRows);
    return { success: true, processed: processed, emailEnabled: emailOn };
  } catch (e) {
    return { success: false, message: e.toString(), processed: 0 };
  }
}

// Daftar notifikasi aktif untuk panel "Notifikasi Sistem" di dashboard.
// Dihitung langsung dari sheet (bukan dari log) agar selalu mencerminkan
// kondisi terkini. Kategori:
//   - checkoutH3 / checkoutH1  : penghuni Checked In dengan sisa hari 2–3 / 0–1
//   - waitingCheckIn           : reservasi menunggu unit kosong (unit belum tersedia)
//   - readyCheckIn             : unit sudah siap ditempati
//   - autoCheckOutHariIni      : yang baru saja di-auto-check-out hari ini
function getNotifikasiSistem() {
  try {
    var sheet = _getSheet("Penghuni");
    var out = { success: true, checkoutH3: [], checkoutH1: [], waitingCheckIn: [], readyCheckIn: [], autoCheckOutHariIni: [] };
    if (!sheet) return out;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return out;
    _ensurePenghuniSchema_(sheet);

    var data = sheet.getRange(2, 1, lastRow - 1, PENGHUNI_HEADERS_FULL.length).getValues();
    var todayStr = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, "yyyy-MM-dd");

    // Peta unit -> penghuni Checked In (untuk keterangan pada Waiting Check-In)
    var unitCheckedIn = {};
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][28] || "").trim() === "Checked In") {
        unitCheckedIn[data[i][16] + "|" + data[i][17] + "|" + data[i][18]] = { nama: data[i][2], checkOut: String(data[i][21] || "") };
      }
    }

    for (var j = 0; j < data.length; j++) {
      var r = data[j];
      var status = String(r[28] || "").trim();
      var item = { id: r[0], nama: r[2], rusun: r[16], tower: r[17], unit: r[18], kamar: r[19],
        checkIn: String(r[20] || ""), checkOut: String(r[21] || ""), jamCheckOut: String(r[COL_RENCANA_CHECKOUT_JAM - 1] || "12:00"), status: status };

      if (status === "Checked In") {
        var sisa = _daysBetween_(todayStr, item.checkOut);
        if (sisa === null) continue;
        item.sisaHari = sisa;
        if (sisa >= 0 && sisa <= 1) out.checkoutH1.push(item);
        else if (sisa >= 2 && sisa <= 3) out.checkoutH3.push(item);
      } else if (status === "Waiting Check-In") {
        var occ = unitCheckedIn[r[16] + "|" + r[17] + "|" + r[18]];
        item.dihuniOleh = occ ? occ.nama : "";
        item.perkiraanKosong = occ ? occ.checkOut : "";
        out.waitingCheckIn.push(item);
      } else if (status === "Ready Check-In") {
        out.readyCheckIn.push(item);
      } else if (status === "Checked Out" && String(r[COL_AUTO_CHECKOUT - 1] || "").trim() === "Ya" && String(r[25] || "").trim() === todayStr) {
        out.autoCheckOutHariIni.push(item);
      }
    }
    return out;
  } catch (e) {
    return { success: false, message: e.toString(), checkoutH3: [], checkoutH1: [], waitingCheckIn: [], readyCheckIn: [], autoCheckOutHariIni: [] };
  }
}

// ═══════════════════════════════════════════════════════════════
// TAHAP 3 — STATISTIK DASHBOARD TAMBAHAN (occupancy + dokumen)
// ═══════════════════════════════════════════════════════════════
// Total unit fisik diturunkan dari master yang SUDAH ADA di modul HK
// (HK_TOWER_MAP x HK_LANTAI_PER_TOWER x HK_UNIT_PER_LANTAI) — sehingga
// "Unit Kosong" kini = total unit fisik - unit terisi, bukan lagi hanya
// unit yang pernah punya riwayat (keterbatasan Tahap 2).
function _totalUnitMaster_() {
  var towers = 0;
  Object.keys(HK_TOWER_MAP).forEach(function (k) { towers += HK_TOWER_MAP[k]; });
  return towers * HK_LANTAI_PER_TOWER * HK_UNIT_PER_LANTAI;
}

function getDashboardStatsTahap3() {
  try {
    var sheet = _getSheet("Penghuni");
    var res = {
      success: true, totalUnit: _totalUnitMaster_(), unitTerisi: 0, unitKosong: 0,
      waitingCheckIn: 0, readyCheckIn: 0, checkInHariIni: 0, checkOutHariIni: 0,
      autoCheckOutHariIni: 0, unitBaruTersedia: 0, penghuniBaruCheckOut: 0,
      dokPermohonanLengkap: 0, dokPersetujuanLengkap: 0, dokSIPLengkap: 0, dokSemuaLengkap: 0, reservasiAktif: 0,
      dokumenList: []
    };
    if (!sheet) return res;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) { res.unitKosong = res.totalUnit; return res; }
    _ensurePenghuniSchema_(sheet);

    var data = sheet.getRange(2, 1, lastRow - 1, PENGHUNI_HEADERS_FULL.length).getValues();
    var todayStr = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, "yyyy-MM-dd");
    var unitOccupied = {};
    var unitFreedToday = {};

    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      var status = String(r[28] || "").trim();
      var key = r[16] + "|" + r[17] + "|" + r[18];
      if (status === "Checked In") unitOccupied[key] = true;
      if (status === "Waiting Check-In") res.waitingCheckIn++;
      if (status === "Ready Check-In") res.readyCheckIn++;
      if (String(r[23] || "").trim() === todayStr && status === "Checked In") res.checkInHariIni++;
      if (String(r[25] || "").trim() === todayStr && status === "Checked Out") {
        res.checkOutHariIni++;
        res.penghuniBaruCheckOut++;
        unitFreedToday[key] = true;
        if (String(r[COL_AUTO_CHECKOUT - 1] || "").trim() === "Ya") res.autoCheckOutHariIni++;
      }

      // Kelengkapan dokumen — hanya reservasi yang masih aktif/berjalan.
      if (status && status !== "Checked Out" && status !== "Ditolak") {
        res.reservasiAktif++;
        var adaPermohonan = !!String(r[COL_DOK_SURAT_PERMOHONAN - 1] || "").trim();
        var adaPersetujuan = !!String(r[29] || "").trim();
        var adaSIP = !!String(r[COL_DOK_SIP - 1] || "").trim();
        if (adaPermohonan) res.dokPermohonanLengkap++;
        if (adaPersetujuan) res.dokPersetujuanLengkap++;
        if (adaSIP) res.dokSIPLengkap++;
        if (adaPermohonan && adaPersetujuan && adaSIP) res.dokSemuaLengkap++;
        res.dokumenList.push({ id: r[0], nama: r[2], rusun: r[16], tower: r[17], unit: r[18], status: status,
          permohonan: adaPermohonan, persetujuan: adaPersetujuan, sip: adaSIP });
      }
    }

    res.unitTerisi = Object.keys(unitOccupied).length;
    res.unitKosong = Math.max(0, res.totalUnit - res.unitTerisi);
    Object.keys(unitFreedToday).forEach(function (k) { if (!unitOccupied[k]) res.unitBaruTersedia++; });
    return res;
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}


// ═══════════════════════════════════════════════════════════════
// MODUL HOUSEKEEPING — Backend (Sheet: Housekeeping, Maintenance)
// ═══════════════════════════════════════════════════════════════
// "Rusun" SENGAJA ditambahkan di posisi PALING AKHIR agar semua referensi kolom
// berbasis indeks tetap (mis. completeMaintenance) tidak bergeser/rusak.
var HK_HEADERS = ["ID","Tanggal","Tower","Lantai","No_Unit","Status_Lama","Status_Baru","Petugas","Supervisor","Mulai","Selesai","Durasi","Nilai_Kebersihan","Inspection","Catatan","Foto_Sebelum","Foto_Sesudah","QR_Unit","Checklist_JSON","Rusun"];
var MT_HEADERS = ["ID","Tanggal","Tower","Unit","Jenis","Prioritas","Status","Teknisi","Mulai","Selesai","Foto","Catatan","Rusun"];

function setupHousekeepingDatabase() {
  var ss = _getSS();
  if (!ss) return "Error: Script harus terikat dengan Spreadsheet.";
  var s1 = ss.getSheetByName("Housekeeping");
  if (!s1) {
    s1 = ss.insertSheet("Housekeeping");
    s1.appendRow(HK_HEADERS);
    s1.getRange(1,1,1,HK_HEADERS.length).setFontWeight("bold").setBackground("#d0e0d0");
    s1.setFrozenRows(1);
  }
  var s2 = ss.getSheetByName("Maintenance");
  if (!s2) {
    s2 = ss.insertSheet("Maintenance");
    s2.appendRow(MT_HEADERS);
    s2.getRange(1,1,1,MT_HEADERS.length).setFontWeight("bold").setBackground("#f4cccc");
    s2.setFrozenRows(1);
  }
  _ensureHKRusunColumn();
  return "Setup sheet Housekeeping & Maintenance selesai.";
}

// Migrasi idempotent: pastikan sheet Housekeeping & Maintenance yang SUDAH ADA
// (dibuat sebelum kolom "Rusun" ditambahkan) mendapat header kolom "Rusun" di akhir.
// Baris lama yang belum punya nilai Rusun akan tetap kosong (ditangani sebagai fallback
// di getHKUnitStatus), baris baru akan otomatis terisi.
function _ensureHKRusunColumn() {
  [["Housekeeping", HK_HEADERS], ["Maintenance", MT_HEADERS]].forEach(function(pair){
    var sh = _getSheet(pair[0]);
    if (!sh) return;
    var headers = pair[1];
    var lastCol = sh.getLastColumn();
    var current = lastCol > 0 ? sh.getRange(1,1,1,lastCol).getValues()[0] : [];
    if (current.indexOf("Rusun") === -1) {
      sh.getRange(1, headers.length).setValue("Rusun").setFontWeight("bold").setBackground(pair[0] === "Housekeeping" ? "#d0e0d0" : "#f4cccc");
    }
  });
}

// Parameter ke-3 (opsional) "omit" berisi nama kolom yang tidak dibutuhkan pemanggil.
// Kolom tersebut TIDAK ikut ditarik dari Spreadsheet: fungsi ini menyusun rentang kolom
// bersambung yang benar-benar dipakai, lalu membaca tiap rentang secara terpisah.
// Penting untuk kolom foto (dapat berisi data URL base64 hingga 50.000 karakter per sel).
// Tanpa "omit", perilaku fungsi ini identik dengan sebelumnya (satu pembacaan rentang penuh).
// Migrasi kolom "Rusun" bersifat idempoten dan hanya perlu terjadi SEKALI. Sebelumnya
// dijalankan pada setiap pembacaan bundel HK — 4 panggilan Spreadsheet API tambahan
// (getLastColumn + getValues untuk 2 sheet) pada tiap permintaan pengguna.
// Penanda disimpan di Script Properties; jalankan setupHousekeepingDatabase() secara
// manual apabila struktur kolom perlu diperiksa ulang.
var _HK_RUSUN_COL_CHECKED = false;
function _ensureHKRusunColumnOnce() {
  if (_HK_RUSUN_COL_CHECKED) return;
  _HK_RUSUN_COL_CHECKED = true;
  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('HK_RUSUN_COL_OK') === '1') return;
    _ensureHKRusunColumn();
    props.setProperty('HK_RUSUN_COL_OK', '1');
  } catch (e) {
    try { _ensureHKRusunColumn(); } catch (e2) {}
  }
}

function _readSheetObjects(name, headers, omit) {
  var sh = _getSheet(name);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last <= 1) return [];
  var nRows = last - 1;

  var skip = {};
  if (omit && omit.length) for (var s = 0; s < omit.length; s++) skip[omit[s]] = true;

  var runs = [], startCol = -1;
  for (var c = 0; c < headers.length; c++) {
    var need = !skip[headers[c]];
    if (need && startCol < 0) startCol = c;
    if ((!need || c === headers.length - 1) && startCol >= 0) {
      runs.push([startCol, need ? c : c - 1]);
      startCol = -1;
    }
  }
  if (!runs.length) return [];

  var out = new Array(nRows);
  for (var i = 0; i < nRows; i++) out[i] = {};
  for (var r = 0; r < runs.length; r++) {
    var a = runs[r][0], b = runs[r][1];
    var vals = sh.getRange(2, a + 1, nRows, b - a + 1).getValues();
    for (var k = 0; k < nRows; k++) {
      var row = vals[k], o = out[k];
      for (var j = a; j <= b; j++) o[headers[j]] = row[j - a] != null ? String(row[j - a]) : "";
    }
  }
  return out.reverse();
}

function saveHousekeeping(p) {
  try {
    var sh = _getSheet("Housekeeping");
    if (!sh) { setupHousekeepingDatabase(); sh = _getSheet("Housekeeping"); }
    var id = "HK-" + Date.now();
    var now = new Date();
    var tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    // "Tanggal" menyimpan TANGGAL + JAM lengkap (bukan tanggal saja) supaya saat dibaca kembali
    // di frontend/laporan PDF, waktu checklist yang sebenarnya (bukan jam 00:00 buatan) ikut terbawa.
    var tgl = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
    var jam = Utilities.formatDate(now, tz, "HH:mm");
    sh.appendRow([id, tgl, p.tower||"", p.lantai||"", p.unit||"", "Vacant", "Waiting Inspection", p.petugas||"", "", jam, jam, "0m", +p.score||0, "Pending", p.catatan||"", p.fotoBefore||"", p.fotoAfter||"", "", p.checklist||"", p.rusun||""]);
    return { success:true, message:"Checklist tersimpan (ID: "+id+"). Menunggu inspeksi supervisor." };
  } catch (e) { return { success:false, message:e.toString() }; }
  finally { _invalidateHKBundleCache(); }
}

function updateInspeksiHK(id, statusBaru) {
  try {
    var sh = _getSheet("Housekeeping");
    if (!sh) return { success:false, message:"Sheet Housekeeping tidak ditemukan." };
    var m = sh.getRange("A:A").createTextFinder(id).findAll();
    if (!m.length) return { success:false, message:"ID tidak ditemukan." };
    var r = m[0].getRow();
    sh.getRange(r, 7).setValue(statusBaru);      // Status_Baru
    sh.getRange(r, 14).setValue(statusBaru === "Available" ? "Lulus" : "Gagal");
    sh.getRange(r, 11).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "HH:mm"));
    return { success:true, message:"Inspeksi diperbarui → " + statusBaru };
  } catch (e) { return { success:false, message:e.toString() }; }
  finally { _invalidateHKBundleCache(); }
}

// ─── SUBMIT INSPEKSI SUPERVISOR — alur baru: Terima (+skor) / Tolak (+alasan wajib) ───
// Dipakai oleh Aplikasi HK (Panel Supervisor). Supervisor tidak lagi mengisi checklist —
// hanya menerima/menolak hasil kerja petugas HK berdasarkan info ringkas + inspeksi lapangan.
// decision: 'approve' | 'reject'
// payload : { skor, catatan, supervisor }
//   - approve: skor (0-100) WAJIB → Status_Baru="Selesai", Inspection="Lulus",
//              skor otomatis tersimpan sebagai evaluasi kinerja petugas (sheet Kinerja_HK).
//   - reject : catatan (alasan) WAJIB → Status_Baru="Ditolak", Inspection="Gagal".
function submitInspeksiHK(id, decision, payload) {
  try {
    payload = payload || {};
    var sh = _getSheet("Housekeeping");
    if (!sh) return { success:false, message:"Sheet Housekeeping tidak ditemukan." };
    var m = sh.getRange("A:A").createTextFinder(id).findAll();
    if (!m.length) return { success:false, message:"ID tidak ditemukan." };
    var r = m[0].getRow();

    var colStatus = HK_HEADERS.indexOf("Status_Baru") + 1;
    var colInsp   = HK_HEADERS.indexOf("Inspection") + 1;
    var colNilai  = HK_HEADERS.indexOf("Nilai_Kebersihan") + 1;
    var colSup    = HK_HEADERS.indexOf("Supervisor") + 1;
    var colSelesai= HK_HEADERS.indexOf("Selesai") + 1;
    var colCatatan= HK_HEADERS.indexOf("Catatan") + 1;
    var colPetugas= HK_HEADERS.indexOf("Petugas") + 1;
    var colTower  = HK_HEADERS.indexOf("Tower") + 1;
    var colUnit   = HK_HEADERS.indexOf("No_Unit") + 1;

    var now = new Date();
    var tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    var jam = Utilities.formatDate(now, tz, "HH:mm");
    var rowVals = sh.getRange(r, 1, 1, HK_HEADERS.length).getValues()[0];
    var petugas = rowVals[colPetugas - 1] || "";
    var tower   = rowVals[colTower - 1] || "";
    var unit    = rowVals[colUnit - 1] || "";
    var catatanLama = rowVals[colCatatan - 1] || "";

    if (decision === "approve") {
      if (payload.skor === undefined || payload.skor === null || payload.skor === "") {
        return { success:false, message:"Nilai/skor wajib diisi untuk menerima pekerjaan." };
      }
      var skor = Math.max(0, Math.min(100, +payload.skor || 0));

      sh.getRange(r, colStatus).setValue("Selesai");
      sh.getRange(r, colInsp).setValue("Lulus");
      sh.getRange(r, colNilai).setValue(skor);
      sh.getRange(r, colSup).setValue(payload.supervisor || "");
      sh.getRange(r, colSelesai).setValue(jam);
      if (payload.catatan) {
        sh.getRange(r, colCatatan).setValue((catatanLama ? catatanLama + " | " : "") + "Catatan Supervisor: " + payload.catatan);
      }

      // Nilai dari Supervisor otomatis tersimpan sebagai evaluasi kinerja petugas HK.
      if (petugas) {
        saveKinerjaHK({
          petugas: petugas,
          skor: skor,
          catatan: "Approve inspeksi T" + tower + "/" + unit + (payload.catatan ? " — " + payload.catatan : ""),
          periode: Utilities.formatDate(now, tz, "yyyy-MM"),
          dinilaiOleh: payload.supervisor || ""
        });
      }
      return { success:true, message:"Pekerjaan diterima. Nilai " + skor + " tersimpan sebagai evaluasi kinerja " + petugas + "." };
    }

    if (decision === "reject") {
      var alasan = String(payload.catatan || "").trim();
      if (!alasan) return { success:false, message:"Alasan penolakan / catatan perbaikan wajib diisi." };

      sh.getRange(r, colStatus).setValue("Ditolak");
      sh.getRange(r, colInsp).setValue("Gagal");
      sh.getRange(r, colSup).setValue(payload.supervisor || "");
      sh.getRange(r, colSelesai).setValue(jam);
      sh.getRange(r, colCatatan).setValue((catatanLama ? catatanLama + " | " : "") + "Ditolak Supervisor: " + alasan);

      return { success:true, message:"Pekerjaan ditolak. " + petugas + " perlu mengerjakan ulang & mengirim ulang checklist." };
    }

    return { success:false, message:"Keputusan tidak valid." };
  } catch (e) {
    return { success:false, message:e.toString() };
  } finally {
    _invalidateHKBundleCache();
  }
}

function saveMaintenance(p) {
  try {
    var sh = _getSheet("Maintenance");
    if (!sh) { setupHousekeepingDatabase(); sh = _getSheet("Maintenance"); }
    var id = "MT-" + Date.now();
    var tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    // "Tanggal"/"Mulai" menyimpan TANGGAL + JAM lengkap (bukan tanggal saja) supaya laporan PDF
    // menampilkan waktu laporan kerusakan yang sebenarnya, bukan jam 00:00 buatan.
    var tgl = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
    sh.appendRow([id, tgl, p.tower||"", p.unit||"", p.jenis||"", p.prioritas||"Sedang", "Open", p.teknisi||"", tgl, "", p.foto||"", p.catatan||"", p.rusun||""]);
    return { success:true, message:"Maintenance dicatat (ID: "+id+")." };
  } catch (e) { return { success:false, message:e.toString() }; }
  finally { _invalidateHKBundleCache(); }
}

function completeMaintenance(id) {
  try {
    var sh = _getSheet("Maintenance");
    if (!sh) return { success:false, message:"Sheet Maintenance tidak ditemukan." };
    var m = sh.getRange("A:A").createTextFinder(id).findAll();
    if (!m.length) return { success:false, message:"ID tidak ditemukan." };
    var r = m[0].getRow();
    sh.getRange(r, 7).setValue("Selesai");
    sh.getRange(r,10).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss"));
    return { success:true, message:"Maintenance ditandai selesai." };
  } catch (e) { return { success:false, message:e.toString() }; }
  finally { _invalidateHKBundleCache(); }
}

// ─── CACHE LAYER untuk getHousekeepingBundle() ───
// Fungsi ini dipanggil setiap kali pengguna membuka/berpindah ke tab Housekeeping
// mana pun (Dashboard HK, Checklist Unit, dst — lihat refreshHousekeeping() di
// index.html/HK.html), dan sebelumnya SELALU membaca ULANG penuh sheet
// "Housekeeping" + "Maintenance", DITAMBAH getHKUnitStatus() yang membaca ULANG
// sheet "Penghuni" secara penuh (terpisah dari pembacaan Penghuni untuk
// getDataPenghuni()) dan membangun ulang seluruh peta ribuan unit — pekerjaan berat
// yang diulang-ulang walau datanya belum tentu berubah dalam rentang beberapa detik
// (mis. beberapa admin/perangkat TV Mode aktif bersamaan, atau pengguna bolak-balik
// antar tab HK). Cache singkat (15 detik) di sini membuat panggilan yang beruntun
// tidak perlu membaca ulang 3 sheet + membangun ulang peta unit dari nol setiap kali.
// Cache otomatis dikosongkan begitu ada perubahan data HK/Maintenance terkait
// (lihat _invalidateHKBundleCache(), dipanggil dari saveHousekeeping,
// updateInspeksiHK, submitInspeksiHK, saveMaintenance, completeMaintenance).
var CACHE_KEY_HK_BUNDLE = 'hk_bundle_cache_v2';        // bundel penuh (dengan units) — Aplikasi HK (HK.html)
var CACHE_KEY_HK_BUNDLE_LEAN = 'hk_bundle_lean_v2';    // bundel ringkas (tanpa units) — Dashboard HK (index.html)
var CACHE_TTL_HK_BUNDLE_SECONDS = 15;
// CacheService membatasi ukuran SETIAP item (± 100 KB). Bundel HK melampaui batas itu,
// sehingga penyinggahan yang dirancang sebelumnya tidak pernah aktif sekali pun dan
// setiap permintaan selalu membaca ulang seluruh sheet. Bundel kini dipecah menjadi
// beberapa potongan di bawah batas tersebut dan disatukan kembali saat dibaca.
var CACHE_CHUNK_CHARS = 90000;
var CACHE_MAX_CHUNKS = 12;              // batas atas ± 1,08 juta karakter

function _hkCacheKeys(key, n) {
  var ks = [key + '#m'];
  for (var i = 0; i < n; i++) ks.push(key + '#' + i);
  return ks;
}

function _hkCacheGet(cache, key) {
  var meta = cache.get(key + '#m');
  if (!meta) return null;
  var n = parseInt(meta, 10);
  if (!(n > 0) || n > CACHE_MAX_CHUNKS) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(key + '#' + i);
  var got = cache.getAll(keys) || {};
  var buf = '';
  for (var j = 0; j < n; j++) {
    var part = got[key + '#' + j];
    // Masa berlaku tiap potongan dihitung terpisah. Bila ada satu potongan yang
    // hilang, seluruh isi singgahan dianggap tidak ada dan data dibaca ulang.
    if (part == null) return null;
    buf += part;
  }
  return buf;
}

function _hkCachePut(cache, key, str) {
  var n = Math.ceil(str.length / CACHE_CHUNK_CHARS);
  if (n < 1 || n > CACHE_MAX_CHUNKS) return;
  var obj = {};
  for (var i = 0; i < n; i++) obj[key + '#' + i] = str.substring(i * CACHE_CHUNK_CHARS, (i + 1) * CACHE_CHUNK_CHARS);
  obj[key + '#m'] = String(n);
  cache.putAll(obj, CACHE_TTL_HK_BUNDLE_SECONDS);
}

// ─── ANTREAN INSPEKSI SUPERVISOR ───
// Dipanggil saat halaman "Inspeksi Unit" (index.html) atau Panel Supervisor (HK.html)
// dibuka. Hanya baris berstatus "Waiting Inspection" yang dibaca, LENGKAP dengan kolom
// foto, sehingga thumbnail sebelum/sesudah tetap tersedia tanpa membebani setiap
// pemuatan dashboard dengan seluruh isi kolom foto.
function getInspeksiHKPending() {
  var cache = CacheService.getScriptCache();
  var cached = _hkCacheGet(cache, CACHE_KEY_HK_INSPEKSI);
  if (cached) {
    try {
      var parsed = JSON.parse(cached);
      if (parsed && parsed.length !== undefined) return parsed;
    } catch (eC) { _hkCacheDrop(cache, CACHE_KEY_HK_INSPEKSI); }
  }

  var sh = _getSheet("Housekeeping");
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last <= 1) return [];

  // Langkah 1: baca HANYA kolom status untuk menemukan baris mana yang relevan.
  var colStatus = HK_HEADERS.indexOf("Status_Baru") + 1;
  var statuses = sh.getRange(2, colStatus, last - 1, 1).getValues();
  var rowNums = [];
  for (var i = 0; i < statuses.length; i++) {
    if (String(statuses[i][0] || "").trim() === HK_STATUS_MENUNGGU_INSPEKSI) rowNums.push(i + 2);
  }
  if (!rowNums.length) return [];
  if (rowNums.length > HK_INSPEKSI_MAX_ROWS) rowNums = rowNums.slice(rowNums.length - HK_INSPEKSI_MAX_ROWS);

  // Langkah 2: gabungkan baris berdekatan menjadi rentang, lalu baca rentangnya saja.
  var ranges = [];
  var mulai = rowNums[0], akhir = rowNums[0];
  for (var k = 1; k < rowNums.length; k++) {
    if (rowNums[k] - akhir <= HK_INSPEKSI_GAP_MERGE) { akhir = rowNums[k]; }
    else { ranges.push([mulai, akhir]); mulai = akhir = rowNums[k]; }
  }
  ranges.push([mulai, akhir]);
  if (ranges.length > HK_INSPEKSI_MAX_RANGES) {
    ranges = [[rowNums[0], rowNums[rowNums.length - 1]]];
  }

  var perlu = {};
  for (var n = 0; n < rowNums.length; n++) perlu[rowNums[n]] = true;

  var out = [];
  for (var r = 0; r < ranges.length; r++) {
    var a = ranges[r][0], b = ranges[r][1];
    var vals = sh.getRange(a, 1, b - a + 1, HK_HEADERS.length).getValues();
    for (var v = 0; v < vals.length; v++) {
      if (!perlu[a + v]) continue;
      var o = {};
      for (var j = 0; j < HK_HEADERS.length; j++) o[HK_HEADERS[j]] = vals[v][j] != null ? String(vals[v][j]) : "";
      out.push(o);
    }
  }
  out.reverse();   // terbaru lebih dahulu, konsisten dengan _readSheetObjects()

  try { _hkCachePut(cache, CACHE_KEY_HK_INSPEKSI, JSON.stringify(out)); } catch (eW) {}
  return out;
}

function _hkCacheDrop(cache, key) {
  var meta = cache.get(key + '#m');
  var n = meta ? parseInt(meta, 10) : 0;
  cache.removeAll(_hkCacheKeys(key, (n > 0 && n <= CACHE_MAX_CHUNKS) ? n : CACHE_MAX_CHUNKS));
}

// Kolom yang TIDAK dipakai oleh antarmuka mana pun (index.html maupun HK.html) namun
// berukuran paling besar. Dikecualikan dari bundel agar tidak dibaca, tidak diubah menjadi
// teks, tidak diserialkan, dan tidak dikirim melalui jaringan pada setiap pemuatan.
// "Checklist_JSON" TETAP disertakan karena dipakai untuk penilaian inspeksi.
// Kolom foto TETAP dibutuhkan pada panel inspeksi supervisor (thumbnail sebelum/sesudah),
// tetapi HANYA untuk baris yang benar-benar menunggu inspeksi — bukan untuk seluruh
// riwayat. Baris tersebut diambil terpisah melalui getInspeksiHKPending().
var HK_BUNDLE_OMIT = ["Foto_Sebelum", "Foto_Sesudah"];
var CACHE_KEY_HK_INSPEKSI = 'hk_inspeksi_pending_v1';
var HK_STATUS_MENUNGGU_INSPEKSI = 'Waiting Inspection';
var HK_INSPEKSI_MAX_ROWS = 200;         // batas aman antrean yang dikirim sekali jalan
var HK_INSPEKSI_GAP_MERGE = 5;          // baris berjarak <= 5 dibaca dalam satu rentang
var HK_INSPEKSI_MAX_RANGES = 25;        // di atas ini, baca satu blok min..max saja

function _invalidateHKBundleCache() {
  try {
    var c = CacheService.getScriptCache();
    _hkCacheDrop(c, CACHE_KEY_HK_BUNDLE);
    _hkCacheDrop(c, CACHE_KEY_HK_BUNDLE_LEAN);
    _hkCacheDrop(c, CACHE_KEY_HK_INSPEKSI);
  } catch (e) {
    // Abaikan — jika gagal invalidasi, cache akan expired sendiri maks. 15 detik kemudian.
  }
}

// options.withUnits === false  → daftar "units" tidak dihitung sama sekali.
// Dashboard HK pada index.html membangun daftar unitnya sendiri di sisi peramban dan
// TIDAK pernah membaca bundle.units, sehingga sebelumnya 3.060 objek unit dihitung,
// diserialkan, dikirim, lalu dibuang. Aplikasi HK (HK.html) tetap memerlukannya dan
// memanggil fungsi ini tanpa argumen — perilaku bawaan tidak berubah.
function getHousekeepingBundle(options) {
  var withUnits = !(options && options.withUnits === false);
  var cacheKey = withUnits ? CACHE_KEY_HK_BUNDLE : CACHE_KEY_HK_BUNDLE_LEAN;
  var cache = CacheService.getScriptCache();
  var cached = _hkCacheGet(cache, cacheKey);
  if (cached) {
    try {
      var cachedParsed = JSON.parse(cached);
      if (cachedParsed && cachedParsed.housekeeping && cachedParsed.maintenance && cachedParsed.units) {
        return cachedParsed;
      }
    } catch (eCached) {
      _hkCacheDrop(cache, cacheKey);
    }
  }

  _ensureHKRusunColumnOnce();

  // Sheet "Housekeeping" dan "Maintenance" dibaca SEKALI, lalu hasilnya diteruskan ke
  // getHKUnitStatus(). Sebelumnya kedua sheet itu dibaca dua kali per permintaan.
  var hk = _readSheetObjects("Housekeeping", HK_HEADERS, HK_BUNDLE_OMIT);
  var mt = _readSheetObjects("Maintenance", MT_HEADERS);
  var bundle = {
    housekeeping: hk,
    maintenance:  mt,
    units:        withUnits ? getHKUnitStatus(hk, mt) : []
  };

  try {
    // Jangan jadikan cache sebagai titik kegagalan utama pembacaan Spreadsheet.
    _hkCachePut(cache, cacheKey, JSON.stringify(bundle));
  } catch (eCacheWrite) {
    // abaikan kegagalan cache; data tetap dikembalikan
  }

  return bundle;
}

// ─── Integrasi status unit: Penghuni (WebApp induk) + HK + Maintenance ───
// Default: setiap unit di Penghuni yang tidak dihuni "Checked In" = Available (sudah dibersihkan).
// Digunakan juga oleh WebApp HK terpisah untuk sinkron unit kosong.
// ─── Akses WebApp HK terpisah — kode akses (bukan username/password per-orang) ───
// Kode disimpan di Script Properties agar mudah diganti Admin tanpa ubah kode program.
// Default: PETUGAS = "HK2025", SUPERVISOR = "SPV2025" (WAJIB diganti oleh Admin).
function verifyHKAccess(code) {
  try {
    var props = PropertiesService.getScriptProperties();
    var kodePetugas = props.getProperty('HK_CODE_PETUGAS') || 'HK2025';
    var kodeSupervisor = props.getProperty('HK_CODE_SUPERVISOR') || 'SPV2025';
    var input = String(code || '').trim();
    if (!input) return { success: false, message: 'Kode akses wajib diisi.' };
    if (input === kodeSupervisor) return { success: true, role: 'supervisor' };
    if (input === kodePetugas) return { success: true, role: 'petugas' };
    return { success: false, message: 'Kode akses salah. Hubungi Admin/Supervisor.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Dipanggil dari Panel Admin (WebApp utama) untuk mengganti kode akses HK.
function setHKAccessCode(kodePetugas, kodeSupervisor) {
  try {
    var props = PropertiesService.getScriptProperties();
    kodePetugas = String(kodePetugas || '').trim();
    kodeSupervisor = String(kodeSupervisor || '').trim();
    if (!kodePetugas || !kodeSupervisor) return { success: false, message: 'Kedua kode wajib diisi.' };
    if (kodePetugas === kodeSupervisor) return { success: false, message: 'Kode Petugas dan Supervisor tidak boleh sama.' };
    props.setProperty('HK_CODE_PETUGAS', kodePetugas);
    props.setProperty('HK_CODE_SUPERVISOR', kodeSupervisor);
    return { success: true, message: 'Kode akses Housekeeping berhasil diperbarui.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Dipanggil dari Panel Admin untuk menampilkan kode akses saat ini (mis. untuk dibagikan ulang).
function getHKAccessCodeInfo() {
  var props = PropertiesService.getScriptProperties();
  return {
    kodePetugas: props.getProperty('HK_CODE_PETUGAS') || 'HK2025',
    kodeSupervisor: props.getProperty('HK_CODE_SUPERVISOR') || 'SPV2025'
  };
}

// Mengambil URL Web App yang sedang aktif untuk dibagikan sebagai link Aplikasi Housekeeping.
function getHKAppUrl() {
  try {
    var url = ScriptApp.getService().getUrl();
    if (!url) return { success: false, message: 'URL Web App tidak ditemukan. Pastikan sudah di-Deploy.' };
    return { success: true, url: url + '?app=hk' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ═══════════════════════════════════════════════════════════════
// MODUL KINERJA HK — Penilaian kinerja petugas Housekeeping
// Skor Otomatis  = dihitung sistem dari data Checklist (nilai kebersihan + tingkat lulus inspeksi)
// Skor Supervisor = penilaian manual yang diinput langsung oleh Supervisor di Aplikasi HK
// Khusus untuk role Supervisor — tidak tampil di tampilan Petugas HK.
// ═══════════════════════════════════════════════════════════════
var KJ_HEADERS = ["ID","Tanggal","Periode","Petugas","Skor_Supervisor","Catatan","Dinilai_Oleh"];

function setupKinerjaDatabase() {
  var ss = _getSS();
  if (!ss) return "Error: Script harus terikat dengan Spreadsheet.";
  var s = ss.getSheetByName("Kinerja_HK");
  if (!s) {
    s = ss.insertSheet("Kinerja_HK");
    s.appendRow(KJ_HEADERS);
    s.getRange(1,1,1,KJ_HEADERS.length).setFontWeight("bold").setBackground("#fde9d9");
    s.setFrozenRows(1);
  }
  return "Setup sheet Kinerja HK selesai.";
}

// Hitung skor kinerja OTOMATIS per petugas dari data Housekeeping.
// periode: format "yyyy-MM" (mis. "2026-07"); kosongkan untuk seluruh data.
function computeHKPerformance(periode) {
  var hk = _readSheetObjects("Housekeeping", HK_HEADERS);
  if (periode) hk = hk.filter(function (h) { return String(h.Tanggal || "").indexOf(periode) === 0; });

  var byPetugas = {};
  hk.forEach(function (h) {
    var nama = String(h.Petugas || "").trim();
    if (!nama) return;
    if (!byPetugas[nama]) byPetugas[nama] = { petugas: nama, jumlahChecklist: 0, totalNilai: 0, lulus: 0, gagal: 0, pending: 0 };
    var b = byPetugas[nama];
    b.jumlahChecklist++;
    b.totalNilai += (+h.Nilai_Kebersihan || 0);
    if (h.Inspection === "Lulus") b.lulus++;
    else if (h.Inspection === "Gagal") b.gagal++;
    else b.pending++;
  });

  return Object.keys(byPetugas).map(function (nama) {
    var b = byPetugas[nama];
    var rataNilai = b.jumlahChecklist ? Math.round(b.totalNilai / b.jumlahChecklist) : 0;
    var totalDinilai = b.lulus + b.gagal;
    var tingkatLulus = totalDinilai ? Math.round((b.lulus / totalDinilai) * 100) : 0;
    // Bobot: 60% rata-rata nilai kebersihan checklist, 40% tingkat lulus inspeksi supervisor
    var skorOtomatis = totalDinilai ? Math.round(rataNilai * 0.6 + tingkatLulus * 0.4) : rataNilai;
    return {
      petugas: nama, jumlahChecklist: b.jumlahChecklist, rataNilai: rataNilai,
      lulus: b.lulus, gagal: b.gagal, pending: b.pending, tingkatLulus: tingkatLulus, skorOtomatis: skorOtomatis
    };
  }).sort(function (a, b) { return b.skorOtomatis - a.skorOtomatis; });
}

// Simpan penilaian MANUAL Supervisor terhadap seorang petugas untuk suatu periode.
function saveKinerjaHK(p) {
  try {
    var sh = _getSheet("Kinerja_HK");
    if (!sh) { setupKinerjaDatabase(); sh = _getSheet("Kinerja_HK"); }
    if (!p || !p.petugas) return { success: false, message: "Nama petugas wajib diisi." };
    var id = "KJ-" + Date.now();
    var now = new Date();
    var tgl = Utilities.formatDate(now, Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd");
    var periode = p.periode || tgl.slice(0, 7);
    var skor = Math.max(0, Math.min(100, +p.skor || 0));
    sh.appendRow([id, tgl, periode, p.petugas, skor, p.catatan || "", p.dinilaiOleh || ""]);
    return { success: true, message: "Penilaian kinerja " + p.petugas + " tersimpan." };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Bundle untuk tab "Kinerja HK" di Aplikasi HK (khusus Supervisor):
// gabungan skor otomatis (dihitung real-time) + riwayat penilaian manual Supervisor.
function getKinerjaBundle(periode) {
  return {
    periode: periode || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM"),
    auto: computeHKPerformance(periode),
    manual: _readSheetObjects("Kinerja_HK", KJ_HEADERS)
  };
}

// Struktur induk jumlah tower per Rusun (konsisten dengan dashboard admin —
// lihat buildHKUnitStatus() di index.html): setiap Rusun = N tower x 10 lantai x 6 unit.
// Ini SUMBER UTAMA daftar Tower/Lantai/Unit, bukan hasil turunan dari data Penghuni,
// sehingga SEMUA unit tetap tampil di Aplikasi HK walau belum pernah punya penghuni.
var HK_TOWER_MAP = { 'ASN-1': 9, 'ASN-2': 8, 'ASN-3': 6, 'ASN-4': 8, 'BIN': 3, 'POLRI': 4, 'PASPAMPRES': 9, 'HVT': 4 };
var HK_LANTAI_PER_TOWER = 10;
var HK_UNIT_PER_LANTAI = 6;

// hkRows / mtRows (opsional): hasil pembacaan sheet yang sudah tersedia di pemanggil.
// Bila tidak diberikan, fungsi ini membaca sendiri seperti sebelumnya.
function getHKUnitStatus(hkRows, mtRows) {
  // 1) Bangun daftar master SEMUA unit (Rusun x Tower x Lantai x Unit), status default "Available".
  var unitMap = {};
  Object.keys(HK_TOWER_MAP).forEach(function(rusun){
    var towers = HK_TOWER_MAP[rusun];
    for (var t = 1; t <= towers; t++) {
      for (var f = 1; f <= HK_LANTAI_PER_TOWER; f++) {
        for (var u = 1; u <= HK_UNIT_PER_LANTAI; u++) {
          var unit = f * 100 + u;
          var key = rusun + "|" + t + "|" + unit;
          unitMap[key] = { rusun: rusun, tower: t, unit: unit, occupied: false };
        }
      }
    }
  });

  // 2) Tandai unit yang sedang dihuni (Checked In) dari sheet Penghuni.
  var shP = _getSheet("Penghuni");
  if (shP && shP.getLastRow() > 1) {
    var headers = shP.getRange(1,1,1, shP.getLastColumn()).getValues()[0];
    var idx = {}; headers.forEach(function(h,i){ idx[h] = i; });
    var rows = shP.getRange(2,1, shP.getLastRow()-1, headers.length).getValues();
    rows.forEach(function(r){
      var stat = r[idx["Status_Reservasi"]] || "";
      if (String(stat) !== "Checked In") return;
      var rusun = r[idx["Rusun"]] || "";
      var tower = parseInt(r[idx["Tower"]], 10);
      var unit  = parseInt(r[idx["Nomor_Unit"]], 10);
      if (!rusun || isNaN(tower) || isNaN(unit)) return;
      var key = rusun + "|" + tower + "|" + unit;
      if (unitMap[key]) unitMap[key].occupied = true;
    });
  }

  // 3) Overlay status HK (checklist) & Maintenance terbaru.
  // Catatan kompatibilitas: baris yang ditulis SEBELUM kolom "Rusun" ditambahkan tidak
  // punya nilai Rusun. Baris seperti itu di-index juga ke peta "legacy" (kunci Tower|Unit
  // saja) sebagai fallback, agar riwayat lama tetap terbaca di dashboard status unit.
  var hk = hkRows || _readSheetObjects("Housekeeping", HK_HEADERS, HK_BUNDLE_OMIT);
  var mt = mtRows || _readSheetObjects("Maintenance", MT_HEADERS);
  var hkLatest = {}, hkLatestLegacy = {};
  hk.forEach(function(h){
    var tower = parseInt(h.Tower,10), unit = parseInt(h.No_Unit,10);
    if (isNaN(tower) || isNaN(unit)) return;
    if (h.Rusun) {
      var k = h.Rusun + "|" + tower + "|" + unit;
      if (!hkLatest[k] || String(h.Tanggal||"") >= String(hkLatest[k].Tanggal||"")) hkLatest[k] = h;
    } else {
      var kl = tower + "|" + unit;
      if (!hkLatestLegacy[kl] || String(h.Tanggal||"") >= String(hkLatestLegacy[kl].Tanggal||"")) hkLatestLegacy[kl] = h;
    }
  });
  var mtOpen = {}, mtOpenLegacy = {};
  mt.forEach(function(m){
    if ((m.Status||"") === "Selesai") return;
    var tower = parseInt(m.Tower,10), unit = parseInt(m.Unit,10);
    if (isNaN(tower) || isNaN(unit)) return;
    if (m.Rusun) mtOpen[m.Rusun + "|" + tower + "|" + unit] = true;
    else mtOpenLegacy[tower + "|" + unit] = true;
  });

  var out = [];
  Object.keys(unitMap).forEach(function(k){
    var u = unitMap[k];
    var legacyKey = u.tower + "|" + u.unit;
    var status = "Available";
    if (u.occupied) status = "Occupied";
    if (mtOpen[k] || mtOpenLegacy[legacyKey]) status = "Maintenance";
    var h = hkLatest[k] || hkLatestLegacy[legacyKey];
    if (h) {
      var s = h.Status_Baru || "";
      if (s === "Waiting Inspection" || s === "Cleaning") status = s;
      else if (s === "Maintenance") status = "Maintenance";
      else if (s === "Ditolak") status = !u.occupied && !mtOpen[k] && !mtOpenLegacy[legacyKey] ? "Cleaning" : status; // ditolak → perlu dikerjakan ulang
      else if ((s === "Available" || s === "Selesai") && !u.occupied) status = "Available";
    }
    out.push({ tower: u.tower, unit: u.unit, rusun: u.rusun, status: status });
  });
  return out;
}

// ═══════════════════════════════════════════════════════════════
// MODUL BARU: WATER USAGE MONITORING / MONITORING PENGGUNAAN AIR
// ═══════════════════════════════════════════════════════════════
// Mengikuti struktur induk Rusun→Tower→Lantai→Unit yang SUDAH ADA
// (HK_TOWER_MAP / HK_LANTAI_PER_TOWER / HK_UNIT_PER_LANTAI) sebagai
// SUMBER TUNGGAL hierarki lokasi, sehingga operator tidak perlu
// mengetik ulang identitas unit dan sistem otomatis mengikuti jumlah
// Rusun/Tower yang sudah dikonfigurasi di modul Housekeeping.
// Tidak ada fitur/sheet/menu lama yang diubah atau dihapus.

// PENTING: "Foto_Meter" SENGAJA ditambahkan di posisi PALING AKHIR (setelah Histori_JSON).
// Migrasi kolom pada setupWaterDatabase() selalu MENAMBAHKAN kolom baru yang belum ada
// di posisi paling kanan sheet — dengan menaruh Foto_Meter di akhir array ini juga,
// urutan array selalu cocok dengan urutan kolom fisik di sheet Air_Meter yang sudah
// terlanjur dibuat sebelumnya, sehingga data lama tidak pernah salah baca/geser kolom.
var WATER_HEADERS = [
  "ID","Tanggal","Rusun","Tower","Lantai","Unit",
  "Meter_Awal","Meter_Akhir","Pemakaian",
  "Rata_Rata_Historis","Persen_Perubahan","Status_Anomali",
  "Petugas","Catatan","Status_Data","CreatedAt","UpdatedAt","Histori_JSON",
  "Foto_Meter"
];
var CACHE_KEY_WATER_BUNDLE = 'water_bundle_cache_v1';
var CACHE_TTL_WATER_BUNDLE_SECONDS = 15;
var WATER_HISTORY_LOOKBACK = 10; // jumlah pencatatan sebelumnya (per unit) yang dipakai untuk hitung rata-rata normal

function setupWaterDatabase() {
  var ss = _getSS();
  if (!ss) return "Error: Script harus terikat dengan Spreadsheet.";
  var sh = ss.getSheetByName("Air_Meter");
  if (!sh) {
    sh = ss.insertSheet("Air_Meter");
    sh.appendRow(WATER_HEADERS);
    sh.getRange(1,1,1,WATER_HEADERS.length).setFontWeight("bold").setBackground("#cfe2f3");
    sh.setFrozenRows(1);
  } else {
    // Migrasi ringan jika sheet lama sudah ada tapi kolom belum lengkap.
    var lastCol = sh.getLastColumn();
    var current = lastCol > 0 ? sh.getRange(1,1,1,lastCol).getValues()[0] : [];
    WATER_HEADERS.forEach(function(h){
      if (current.indexOf(h) === -1) sh.getRange(1, sh.getLastColumn()+1).setValue(h).setFontWeight("bold").setBackground("#cfe2f3");
    });
  }
  return "Setup sheet Air_Meter (Water Usage Monitoring) selesai.";
}

function _invalidateWaterBundleCache() {
  try { CacheService.getScriptCache().remove(CACHE_KEY_WATER_BUNDLE); } catch (e) { /* abaikan */ }
}

// Struktur hierarki lokasi untuk dropdown bertingkat Rusun→Tower→Lantai→Unit.
// Menggunakan ULANG HK_TOWER_MAP (satu-satunya sumber kebenaran jumlah tower
// per Rusun di seluruh aplikasi) agar konsisten dengan modul Housekeeping.
function getWaterLocationTree() {
  var tree = [];
  Object.keys(HK_TOWER_MAP).forEach(function(rusun){
    var towers = HK_TOWER_MAP[rusun];
    for (var t = 1; t <= towers; t++) {
      for (var f = 1; f <= HK_LANTAI_PER_TOWER; f++) {
        for (var u = 1; u <= HK_UNIT_PER_LANTAI; u++) {
          var unit = f * 100 + u;
          tree.push({ rusun: rusun, tower: t, lantai: f, unit: unit });
        }
      }
    }
  });
  return tree;
}

function getWaterBundle() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(CACHE_KEY_WATER_BUNDLE);
  if (cached) {
    try {
      var parsed = JSON.parse(cached);
      if (parsed && parsed.readings) return parsed;
    } catch (eCached) { cache.remove(CACHE_KEY_WATER_BUNDLE); }
  }

  var sh = _getSheet("Air_Meter");
  if (!sh) { setupWaterDatabase(); sh = _getSheet("Air_Meter"); }

  var bundle = {
    readings: _readSheetObjects("Air_Meter", WATER_HEADERS),
    locations: getWaterLocationTree()
  };

  try {
    var serialized = JSON.stringify(bundle);
    if (serialized.length < 950000) cache.put(CACHE_KEY_WATER_BUNDLE, serialized, CACHE_TTL_WATER_BUNDLE_SECONDS);
  } catch (eCacheWrite) { /* abaikan — cache bukan titik kegagalan utama */ }

  return bundle;
}

function _waterUnitKey_(rusun, tower, unit) {
  return String(rusun) + "|" + String(tower) + "|" + String(unit);
}

// Menghitung rata-rata pemakaian historis (m3) untuk satu unit berdasarkan
// hingga WATER_HISTORY_LOOKBACK pencatatan sebelumnya (Status_Data != Dibatalkan).
function _waterHistoricalAvg_(existingReadings, rusun, tower, unit, excludeId) {
  var key = _waterUnitKey_(rusun, tower, unit);
  var rows = existingReadings.filter(function(r){
    return r.Status_Data !== "Dibatalkan" && r.ID !== excludeId && _waterUnitKey_(r.Rusun, r.Tower, r.Unit) === key;
  });
  rows.sort(function(a,b){ return String(b.Tanggal||"").localeCompare(String(a.Tanggal||"")); });
  rows = rows.slice(0, WATER_HISTORY_LOOKBACK);
  if (!rows.length) return null;
  var sum = 0, n = 0;
  rows.forEach(function(r){ var v = parseFloat(r.Pemakaian); if (!isNaN(v)) { sum += v; n++; } });
  if (!n) return null;
  return sum / n;
}

// Klasifikasi status anomali berdasarkan perbandingan pemakaian aktual vs rata-rata historis.
function _waterAnomaliStatus_(pemakaian, rataRata) {
  if (rataRata == null || rataRata <= 0) return { status: "Normal", persen: 0 };
  var persen = ((pemakaian - rataRata) / rataRata) * 100;
  var status = "Normal";
  if (persen >= 100) status = "Anomali";
  else if (persen >= 50) status = "Tinggi";
  else if (persen >= 20) status = "Waspada";
  return { status: status, persen: Math.round(persen * 10) / 10 };
}

// p = { rusun, tower, lantai, unit, tanggal (yyyy-MM-dd), meterAwal, meterAkhir, petugas, catatan, confirmDuplicate }
function saveWaterReading(p) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!p || !p.rusun || !p.tower || !p.unit || !p.tanggal) {
      return { success: false, message: "Rusun, Tower, Unit, dan Tanggal wajib dipilih terlebih dahulu." };
    }
    var meterAwal = parseFloat(p.meterAwal);
    var meterAkhir = parseFloat(p.meterAkhir);
    if (isNaN(meterAwal) || isNaN(meterAkhir)) {
      return { success: false, message: "Meter awal dan meter akhir harus berupa angka." };
    }
    if (meterAkhir < meterAwal) {
      return { success: false, message: "Meter akhir tidak boleh lebih kecil dari meter awal." };
    }

    var sh = _getSheet("Air_Meter");
    if (!sh) { setupWaterDatabase(); sh = _getSheet("Air_Meter"); }

    var existing = _readSheetObjects("Air_Meter", WATER_HEADERS);

    // Cek pencatatan ganda unit + tanggal yang sama (tanpa konfirmasi eksplisit).
    var dup = existing.some(function(r){
      return r.Status_Data !== "Dibatalkan" &&
        String(r.Tanggal) === String(p.tanggal) &&
        _waterUnitKey_(r.Rusun, r.Tower, r.Unit) === _waterUnitKey_(p.rusun, p.tower, p.unit);
    });
    if (dup && !p.confirmDuplicate) {
      return { success: false, duplicate: true, message: "Sudah ada pencatatan untuk unit ini pada tanggal yang sama. Konfirmasi untuk tetap menyimpan sebagai catatan tambahan." };
    }

    var pemakaian = Math.round((meterAkhir - meterAwal) * 1000) / 1000;
    var avg = _waterHistoricalAvg_(existing, p.rusun, p.tower, p.unit, null);
    var anomali = _waterAnomaliStatus_(pemakaian, avg);

    var id = "WTR-" + Date.now();
    var now = new Date();
    var tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    var stamp = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");

    sh.appendRow([
      id, p.tanggal, p.rusun, p.tower, p.lantai || Math.floor(p.unit/100), p.unit,
      meterAwal, meterAkhir, pemakaian,
      avg != null ? Math.round(avg*1000)/1000 : "", anomali.persen, anomali.status,
      p.petugas || "", p.catatan || "", "Aktif", stamp, stamp, "[]", p.foto || ""
    ]);

    return {
      success: true,
      message: anomali.status === "Anomali" ? "Data tersimpan. ⚠ Pemakaian terdeteksi ANOMALI dibanding rata-rata normal unit." : "Data pencatatan air berhasil disimpan.",
      id: id, pemakaian: pemakaian, statusAnomali: anomali.status
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    _invalidateWaterBundleCache();
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// Edit/koreksi data dengan tetap mempertahankan histori perubahan (Histori_JSON).
function updateWaterReading(id, p) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var sh = _getSheet("Air_Meter");
    if (!sh) return { success: false, message: "Sheet Air_Meter belum tersedia." };

    var finder = sh.getRange(2, 1, Math.max(sh.getLastRow()-1, 0), 1).createTextFinder(id).matchEntireCell(true);
    var found = finder.findNext();
    if (!found) return { success: false, message: "Data dengan ID " + id + " tidak ditemukan." };
    var row = found.getRow();

    var meterAwal = parseFloat(p.meterAwal);
    var meterAkhir = parseFloat(p.meterAkhir);
    if (isNaN(meterAwal) || isNaN(meterAkhir)) return { success: false, message: "Meter awal dan meter akhir harus berupa angka." };
    if (meterAkhir < meterAwal) return { success: false, message: "Meter akhir tidak boleh lebih kecil dari meter awal." };

    var rowVals = sh.getRange(row, 1, 1, WATER_HEADERS.length).getValues()[0];
    var oldSnapshot = {};
    WATER_HEADERS.forEach(function(h, i){ oldSnapshot[h] = rowVals[i]; });

    var histori = [];
    try { histori = JSON.parse(rowVals[WATER_HEADERS.indexOf("Histori_JSON")] || "[]"); } catch (eH) { histori = []; }
    histori.push({
      Tanggal: oldSnapshot.Tanggal, Meter_Awal: oldSnapshot.Meter_Awal, Meter_Akhir: oldSnapshot.Meter_Akhir,
      Pemakaian: oldSnapshot.Pemakaian, Petugas: oldSnapshot.Petugas, Catatan: oldSnapshot.Catatan,
      Foto_Meter: oldSnapshot.Foto_Meter,
      DiubahPada: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss")
    });

    var existing = _readSheetObjects("Air_Meter", WATER_HEADERS);
    var pemakaian = Math.round((meterAkhir - meterAwal) * 1000) / 1000;
    var avg = _waterHistoricalAvg_(existing, oldSnapshot.Rusun, oldSnapshot.Tower, oldSnapshot.Unit, id);
    var anomali = _waterAnomaliStatus_(pemakaian, avg);
    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

    sh.getRange(row, 1, 1, WATER_HEADERS.length).setValues([[
      id, p.tanggal || oldSnapshot.Tanggal, oldSnapshot.Rusun, oldSnapshot.Tower, oldSnapshot.Lantai, oldSnapshot.Unit,
      meterAwal, meterAkhir, pemakaian,
      avg != null ? Math.round(avg*1000)/1000 : "", anomali.persen, anomali.status,
      p.petugas != null ? p.petugas : oldSnapshot.Petugas, p.catatan != null ? p.catatan : oldSnapshot.Catatan,
      p.statusData || oldSnapshot.Status_Data || "Aktif", oldSnapshot.CreatedAt, now, JSON.stringify(histori),
      p.foto != null ? p.foto : oldSnapshot.Foto_Meter
    ]]);

    return { success: true, message: "Data pencatatan air berhasil diperbarui (histori perubahan tersimpan)." };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    _invalidateWaterBundleCache();
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// Membatalkan data (soft-delete) — histori tetap tersimpan demi keperluan audit.
function cancelWaterReading(id, alasan) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var sh = _getSheet("Air_Meter");
    if (!sh) return { success: false, message: "Sheet Air_Meter belum tersedia." };
    var finder = sh.getRange(2, 1, Math.max(sh.getLastRow()-1, 0), 1).createTextFinder(id).matchEntireCell(true);
    var found = finder.findNext();
    if (!found) return { success: false, message: "Data dengan ID " + id + " tidak ditemukan." };
    var row = found.getRow();
    var colStatus = WATER_HEADERS.indexOf("Status_Data") + 1;
    var colCatatan = WATER_HEADERS.indexOf("Catatan") + 1;
    var colUpdated = WATER_HEADERS.indexOf("UpdatedAt") + 1;
    sh.getRange(row, colStatus).setValue("Dibatalkan");
    if (alasan) sh.getRange(row, colCatatan).setValue((sh.getRange(row, colCatatan).getValue() || "") + " [Dibatalkan: " + alasan + "]");
    sh.getRange(row, colUpdated).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss"));
    return { success: true, message: "Data dibatalkan." };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    _invalidateWaterBundleCache();
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// ─── Akses WebApp Petugas Water Meter (mobile) — kode akses terpisah dari HK ───
// Kode disimpan di Script Properties agar mudah diganti Admin tanpa ubah kode program.
// Default: PETUGAS = "AIR2025", SUPERVISOR = "SPVAIR2025" (WAJIB diganti oleh Admin).
function verifyWaterAccess(code) {
  try {
    var props = PropertiesService.getScriptProperties();
    var kodePetugas = props.getProperty('WATER_CODE_PETUGAS') || 'AIR2025';
    var kodeSupervisor = props.getProperty('WATER_CODE_SUPERVISOR') || 'SPVAIR2025';
    var input = String(code || '').trim();
    if (!input) return { success: false, message: 'Kode akses wajib diisi.' };
    if (input === kodeSupervisor) return { success: true, role: 'supervisor' };
    if (input === kodePetugas) return { success: true, role: 'petugas' };
    return { success: false, message: 'Kode akses salah. Hubungi Admin/Supervisor.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Dipanggil dari Panel Admin (WebApp utama) untuk mengganti kode akses Petugas Water Meter.
function setWaterAccessCode(kodePetugas, kodeSupervisor) {
  try {
    var props = PropertiesService.getScriptProperties();
    kodePetugas = String(kodePetugas || '').trim();
    kodeSupervisor = String(kodeSupervisor || '').trim();
    if (!kodePetugas || !kodeSupervisor) return { success: false, message: 'Kedua kode wajib diisi.' };
    if (kodePetugas === kodeSupervisor) return { success: false, message: 'Kode Petugas dan Supervisor tidak boleh sama.' };
    props.setProperty('WATER_CODE_PETUGAS', kodePetugas);
    props.setProperty('WATER_CODE_SUPERVISOR', kodeSupervisor);
    return { success: true, message: 'Kode akses Petugas Water Meter berhasil diperbarui.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Mengembalikan alamat URL Form Petugas Water Meter (?app=water) agar admin bisa
// menyalin & membagikannya ke HP petugas tanpa perlu mengetik/mengingat URL manual.
function getWaterFormUrl() {
  try {
    var url = ScriptApp.getService().getUrl();
    if (!url) return { success: false, message: 'URL Web App tidak ditemukan. Pastikan sudah di-Deploy.' };
    return { success: true, url: url + '?app=water' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Riwayat pencatatan milik satu petugas saja (dipakai oleh WaterForm.html — tab "Riwayat Saya").
function getWaterReadingsByPetugas(nama) {
  try {
    var all = _readSheetObjects("Air_Meter", WATER_HEADERS);
    var n = String(nama || '').trim().toLowerCase();
    if (!n) return [];
    return all.filter(function (r) { return String(r.Petugas || '').trim().toLowerCase() === n; }).slice(0, 50);
  } catch (e) {
    return [];
  }
}

/**
 * ================================================================
 * SERVER PDF REPORT — RUSUN TERPADU IKN
 * ================================================================
 *
 * Renderer:
 *   Google Slides -> PDF Blob
 *
 * Tujuan:
 *   - Dipanggil oleh Cron / Time Trigger
 *   - Tidak membutuhkan browser
 *   - Tidak membutuhkan jsPDF / Chart.js
 *   - Tidak membutuhkan Advanced Google Service
 *   - Menghasilkan Blob application/pdf
 *
 * Struktur:
 *   PAGE 1 : Executive Infographic
 *   PAGE 2 : Dashboard Keterhunian
 *   PAGE 3 : Rincian per Rusun
 *   (Halaman Rincian Unit per-unit DIHAPUS — laporan otomatis ini
 *    HANYA berisi rekap/dashboard, sama seperti Dashboard Visual)
 *
 * Data:
 *   Sheet Penghuni
 *
 * ================================================================
 */

function generateServerPDFReport() {

  var started = new Date();

  try {

    // ============================================================
    // 1. KONFIGURASI
    // ============================================================

    var PDF_TZ = (typeof RUSUN_TIMEZONE !== 'undefined')
      ? RUSUN_TIMEZONE
      : 'Etc/GMT-8';

    var PDF_RUSUN = [
      'ASN-1',
      'ASN-2',
      'ASN-3',
      'ASN-4',
      'BIN',
      'POLRI',
      'PASPAMPRES',
      'HVT'
    ];

    var PDF_TOWER_MAP = {
      'ASN-1': 9,
      'ASN-2': 8,
      'ASN-3': 6,
      'ASN-4': 8,
      'BIN': 3,
      'POLRI': 4,
      'PASPAMPRES': 9,
      'HVT': 4
    };

    var PDF_UNIT_PER_TOWER = 60;
    var PDF_UNIT_PER_LANTAI = 6;
    var PDF_LANTAI = 10;

    var COLORS = {
      navy: '#0F172A',
      slate: '#334155',
      muted: '#64748B',
      light: '#F8FAFC',
      border: '#E2E8F0',
      white: '#FFFFFF',

      blue: '#3B82F6',
      green: '#10B981',
      amber: '#F59E0B',
      red: '#EF4444',
      purple: '#8B5CF6',
      indigo: '#6366F1',
      orange: '#F97316',
      teal: '#14B8A6'
    };

    var RUSUN_COLORS = {
      'ASN-1': '#3B82F6',
      'ASN-2': '#10B981',
      'ASN-3': '#F59E0B',
      'ASN-4': '#F43F5E',
      'BIN': '#6366F1',
      'POLRI': '#64748B',
      'PASPAMPRES': '#14B8A6',
      'HVT': '#F97316'
    };


    // ============================================================
    // 2. AMBIL DATA PENGHUNI
    // ============================================================

    var result = getDataPenghuni();

    if (!result || !result.success) {
      throw new Error(
        'Gagal mengambil data Penghuni: ' +
        ((result && (result.error || result.message)) || 'Unknown error')
      );
    }

    var appData = result.data || [];

    Logger.log(
      'PDF REPORT: jumlah record Penghuni = ' + appData.length
    );


    // ============================================================
    // 3. DATA AGGREGATION
    // ============================================================

    // DEFINISI RESMI — HARUS identik dengan isStatusBelumCheckIn() di
    // index.html (Dashboard Visual), yang dikomentari di sana sebagai
    // "disepakati agar Dashboard & Laporan PDF selalu sinkron". Sebelumnya
    // blok ini memakai daftar status berbeda ('Reservasi'/'Booked'/
    // 'Menunggu Verifikasi') yang TIDAK ada di kosakata status aplikasi
    // ('Reserved'/'Waiting Check-In'/'Ready Check-In'/kosong) — akibatnya
    // angka Reservasi di PDF otomatis bisa menyimpang dari Dashboard.
    // Diperbaiki agar mengambil data yang sama persis dengan Dashboard.
    var reservasi = appData.filter(function(d) {

      var s = String(d.Status_Reservasi || '').trim();

      return (
        !s ||
        s === 'Reserved' ||
        s === 'Waiting Check-In' ||
        s === 'Ready Check-In'
      );

    }).length;


    var aktif = appData.filter(function(d) {

      return String(d.Status_Reservasi || '').trim() === 'Checked In';

    });


    var sudahKeluar = appData.filter(function(d) {

      return String(d.Status_Reservasi || '').trim() === 'Checked Out';

    }).length;


    var penghuniAktif = aktif.length;

    var totalPenghuni = reservasi + penghuniAktif;


    var permanen = aktif.filter(function(d) {
      return String(d.Tipe_Penghuni || '').trim() === 'Permanen';
    }).length;


    var temporary = aktif.filter(function(d) {
      return String(d.Tipe_Penghuni || '').trim() === 'Temporary';
    }).length;


    var harian = aktif.filter(function(d) {
      return String(d.Tipe_Penghuni || '').trim() === 'Harian';
    }).length;


    // ============================================================
    // 4. CANONICAL UNIT MAP
    // ============================================================

    var unitMap = {};

    aktif.forEach(function(d) {

      var rusun = String(d.Rusun || '').trim();

      if (!PDF_TOWER_MAP[rusun]) return;

      var tower = _pdfParseNumber_(d.Tower);
      var nomor = _pdfParseNumber_(d.Nomor_Unit);

      if (!tower || !nomor) return;

      if (
        tower < 1 ||
        tower > PDF_TOWER_MAP[rusun]
      ) return;

      var lantai = Math.floor(nomor / 100);
      var urut = nomor % 100;

      if (
        lantai < 1 ||
        lantai > PDF_LANTAI ||
        urut < 1 ||
        urut > PDF_UNIT_PER_LANTAI
      ) return;

      var key = rusun + '|' + tower + '|' + nomor;

      if (!unitMap[key]) {

        unitMap[key] = {
          key: key,
          rusun: rusun,
          tower: tower,
          nomor: nomor,
          lantai: lantai,
          penghuni: []
        };

      }

      unitMap[key].penghuni.push(d);

    });


    var units = Object.keys(unitMap).map(function(k) {
      return unitMap[k];
    });


    // ============================================================
    // 5. RINGKASAN PER RUSUN
    // ============================================================

    var perRusun = [];

    PDF_RUSUN.forEach(function(rusun) {

      var towerCount = PDF_TOWER_MAP[rusun];

      var totalUnit = towerCount * PDF_UNIT_PER_TOWER;

      var rusunUnits = units.filter(function(u) {
        return u.rusun === rusun;
      });

      var unitTerisi = rusunUnits.length;

      var unitKosong = totalUnit - unitTerisi;

      var penghuni = aktif.filter(function(d) {

        return String(d.Rusun || '').trim() === rusun;

      }).length;

      var pct = totalUnit
        ? (unitTerisi / totalUnit) * 100
        : 0;

      perRusun.push({

        rusun: rusun,
        towers: towerCount,
        totalUnit: totalUnit,
        unitTerisi: unitTerisi,
        unitKosong: unitKosong,
        penghuni: penghuni,
        pct: pct

      });

    });


    // ============================================================
    // 6. GLOBAL UNIT KPI
    // ============================================================

    var totalTower = 0;
    var totalUnit = 0;

    PDF_RUSUN.forEach(function(rusun) {

      totalTower += PDF_TOWER_MAP[rusun];

      totalUnit +=
        PDF_TOWER_MAP[rusun] *
        PDF_UNIT_PER_TOWER;

    });


    var unitTerisi = units.length;

    var unitKosong = Math.max(
      0,
      totalUnit - unitTerisi
    );


    var pctUnitTerisi = totalUnit
      ? (unitTerisi / totalUnit) * 100
      : 0;


    var rataPenghuniPerUnit = unitTerisi
      ? penghuniAktif / unitTerisi
      : 0;


    // ============================================================
    // 7. KATEGORI PENGHUNI
    // ============================================================

    function getKategori(d) {

      var inst = String(d.Instansi || '').toLowerCase();
      var lain = String(d.Lainnya || '').toLowerCase();

      if (
        inst.indexOf('otorita') >= 0 ||
        inst.indexOf('oikn') >= 0 ||
        inst.indexOf('ibu kota') >= 0
      ) {
        return 'ASN OIKN';
      }

      if (
        inst.indexOf('polri') >= 0 ||
        inst.indexOf('kepolisian') >= 0 ||
        lain.indexOf('polri') >= 0 ||
        lain.indexOf('polisi') >= 0
      ) {
        return 'POLRI';
      }

      if (
        inst.indexOf('tni') >= 0 ||
        inst.indexOf('tentara') >= 0 ||
        inst.indexOf('paspampres') >= 0 ||
        lain.indexOf('tni') >= 0
      ) {
        return 'TNI';
      }

      if (
        inst.indexOf('konsultan') >= 0 ||
        lain.indexOf('konsultan') >= 0
      ) {
        return 'Konsultan';
      }

      if (
        inst.indexOf('kontraktor') >= 0 ||
        lain.indexOf('kontraktor') >= 0
      ) {
        return 'Kontraktor';
      }

      if (
        inst.indexOf('bank') >= 0 ||
        lain.indexOf('bank') >= 0
      ) {
        return 'Investor - Bank';
      }

      if (
        inst.indexOf('rumah sakit') >= 0 ||
        inst.indexOf('rs.') >= 0 ||
        lain.indexOf('rumah sakit') >= 0
      ) {
        return 'Investor - Rumah Sakit';
      }

      if (
        inst.indexOf('sekolah') >= 0 ||
        lain.indexOf('sekolah') >= 0
      ) {
        return 'Investor - Sekolah';
      }

      if (
        inst.indexOf('investor') >= 0
      ) {
        return 'Investor - Lainnya';
      }

      if (
        String(d.Status_Kepegawaian || '')
          .toLowerCase()
          .indexOf('asn') >= 0
      ) {
        return 'ASN Kementerian Lainnya';
      }

      return 'Lain-lain';

    }


    var kategoriMap = {};

    aktif.forEach(function(d) {

      var k = getKategori(d);

      if (!kategoriMap[k]) {
        kategoriMap[k] = 0;
      }

      kategoriMap[k]++;

    });


    var kategori = Object.keys(kategoriMap)
      .map(function(k) {

        return {
          label: k,
          value: kategoriMap[k]
        };

      })
      .sort(function(a, b) {

        return b.value - a.value;

      });


    // ============================================================
    // 8. TREND 30 HARI
    // ============================================================

    var today = new Date();

    var trend = [];

    for (var day = 29; day >= 0; day--) {

      var dt = new Date(today);

      dt.setDate(dt.getDate() - day);

      var dateStr = Utilities.formatDate(
        dt,
        PDF_TZ,
        'yyyy-MM-dd'
      );

      var count = 0;

      aktif.forEach(function(d) {

        var ci = String(
          d.Aktual_CheckIn_Tgl || ''
        ).substring(0, 10);

        var co = String(
          d.Aktual_CheckOut_Tgl || ''
        ).substring(0, 10);

        if (!ci) return;

        if (
          ci <= dateStr &&
          (!co || co > dateStr)
        ) {
          count++;
        }

      });

      trend.push({
        date: dateStr,
        value: count
      });

    }


    // ============================================================
    // 9. BUAT GOOGLE SLIDES TEMPORARY
    // ============================================================

    var now = new Date();

    var tanggalSaja = Utilities.formatDate(
      now,
      PDF_TZ,
      'dd MMMM yyyy'
    );

    var tanggalJam = Utilities.formatDate(
      now,
      PDF_TZ,
      'dd MMMM yyyy HH:mm'
    );


    var fileName =
      'Laporan_Dashboard_Keterhunian_Rusun_IKN_' +
      Utilities.formatDate(now, PDF_TZ, 'yyyy-MM-dd');


    // PERBAIKAN: SlidesApp.create() TIDAK punya setPageWidth()/setPageHeight()
    // (percobaan sebelumnya salah — API itu tidak ada, terbukti dari error
    // runtime "presentation.setPageWidth is not a function"). Ukuran halaman
    // Slides HANYA bisa ditentukan SAAT presentasi dibuat, dan hanya lewat
    // Slides API tingkat lanjut (advanced service "Slides", bukan SlidesApp
    // biasa). Trik resmi: buat presentasi lewat Slides.Presentations.create()
    // dengan pageSize eksplisit, lalu buka ID hasilnya via SlidesApp.openById()
    // supaya seluruh kode di bawah (insertShape/insertTextBox dst., yang
    // memang didesain untuk kanvas 960 x 540 pt — lihat header rect lebar
    // 960, footer/nomor halaman di y=510-540) tetap bisa dipakai tanpa
    // diubah sama sekali.
    if (typeof Slides === 'undefined' || !Slides.Presentations || typeof Slides.Presentations.create !== 'function') {
      throw new Error(
        'Advanced Service "Slides API" belum diaktifkan pada project Apps Script ini. ' +
        'Buka Apps Script Editor > Services (ikon +) > tambahkan "Slides API" (identifier: Slides), lalu jalankan ulang.'
      );
    }

    var createdPresentation = Slides.Presentations.create({
      title: fileName + ' - TEMP',
      pageSize: {
        width: { magnitude: 960, unit: 'PT' },
        height: { magnitude: 540, unit: 'PT' }
      }
    });

    var presentation = SlidesApp.openById(createdPresentation.presentationId);


    var slides = presentation.getSlides();

    // Slide pertama sudah dibuat otomatis.
    var slide1 = slides[0];

    // Baca UKURAN HALAMAN SEBENARNYA (bukan asumsi 960x540) dan hitung
    // faktor skala — lihat komentar di _pdfSetCanvasScale_ di atas untuk
    // alasan lengkapnya. Semua fungsi gambar (_pdfRect_/_pdfText_/dst.)
    // membaca _PDF_SCALE_X_/_PDF_SCALE_Y_/_PDF_SCALE_F_ secara otomatis.
    _pdfSetCanvasScale_(
      presentation.getPageWidth(),
      presentation.getPageHeight()
    );

    _pdfClearSlide_(slide1);

    // ============================================================
    // PAGE 1
    // ============================================================

    _pdfBuildPage1_(
      slide1,
      {
        totalPenghuni: totalPenghuni,
        reservasi: reservasi,
        penghuniAktif: penghuniAktif,
        permanen: permanen,
        temporary: temporary,
        harian: harian,
        sudahKeluar: sudahKeluar,

        totalUnit: totalUnit,
        unitTerisi: unitTerisi,
        unitKosong: unitKosong,
        pctUnitTerisi: pctUnitTerisi,

        perRusun: perRusun,
        kategori: kategori,

        tanggalSaja: tanggalSaja,
        tanggalJam: tanggalJam
      },
      COLORS,
      RUSUN_COLORS
    );


    // ============================================================
    // PAGE 2
    // ============================================================

    var slide2 = presentation.appendSlide(
      SlidesApp.PredefinedLayout.BLANK
    );

    _pdfBuildPage2_(
      slide2,
      {
        totalTower: totalTower,
        totalUnit: totalUnit,
        unitTerisi: unitTerisi,
        unitKosong: unitKosong,
        pctUnitTerisi: pctUnitTerisi,
        rataPenghuniPerUnit: rataPenghuniPerUnit,

        perRusun: perRusun,
        trend: trend,

        tanggalSaja: tanggalSaja,
        tanggalJam: tanggalJam
      },
      COLORS,
      RUSUN_COLORS
    );


    // ============================================================
    // PAGE 3
    // ============================================================

    var slide3 = presentation.appendSlide(
      SlidesApp.PredefinedLayout.BLANK
    );

    _pdfBuildPage3_(
      slide3,
      {
        perRusun: perRusun,
        tanggalSaja: tanggalSaja,
        tanggalJam: tanggalJam
      },
      COLORS,
      RUSUN_COLORS
    );


    // ============================================================
    // PAGE 4 (RINCIAN UNIT TERISI) DIHAPUS ATAS PERMINTAAN — laporan
    // otomatis ini kini HANYA berisi 3 halaman rekap (KPI eksekutif,
    // dashboard keterhunian, tabel rekap per rusun), persis kelompok
    // data yang tampil di Dashboard Visual aplikasi. Tidak ada lagi
    // daftar unit per-unit yang berisiko kepanjangan/kepotong.
    // ============================================================


    // ============================================================
    // SIMPAN PRESENTATION
    // ============================================================

    presentation.saveAndClose();

    Utilities.sleep(1200);


    // ============================================================
    // EXPORT SLIDES -> PDF
    // ============================================================

    var presentationId =
      presentation.getId();

    var exportUrl =
      'https://docs.google.com/presentation/d/' +
      presentationId +
      '/export/pdf';


    var response = UrlFetchApp.fetch(
      exportUrl,
      {
        method: 'get',
        headers: {
          Authorization:
            'Bearer ' +
            ScriptApp.getOAuthToken()
        },
        muteHttpExceptions: true
      }
    );


    var responseCode =
      response.getResponseCode();


    if (responseCode !== 200) {

      throw new Error(
        'Export PDF gagal. HTTP ' +
        responseCode +
        ': ' +
        response.getContentText()
      );

    }


    var pdfBlob = response
      .getBlob()
      .setContentType('application/pdf')
      .setName(fileName + '.pdf');


    // ============================================================
    // HAPUS PRESENTATION TEMPORARY
    // ============================================================

    try {

      DriveApp
        .getFileById(presentationId)
        .setTrashed(true);

    } catch (cleanupError) {

      Logger.log(
        'Cleanup temporary Slides gagal: ' +
        cleanupError
      );

    }


    Logger.log(
      'PDF berhasil dibuat dalam ' +
      ((new Date() - started) / 1000) +
      ' detik.'
    );


    _pdfResetCanvasScale_();

    return pdfBlob;


  } catch (error) {

    _pdfResetCanvasScale_();

    Logger.log(
      'generateServerPDFReport ERROR: ' +
      (error.stack || error)
    );

    throw error;

  }

}


/* ================================================================
 * HELPER: CLEAR SLIDE
 * ================================================================ */

function _pdfClearSlide_(slide) {

  var elements = slide.getPageElements();

  elements.forEach(function(el) {

    try {
      el.remove();
    } catch (e) {}

  });

}


/* ================================================================
 * HELPER: PARSE NUMBER
 * ================================================================ */

function _pdfParseNumber_(value) {

  var s = String(value || '')
    .replace(/[^\d.-]/g, '');

  var n = Number(s);

  return isNaN(n) ? 0 : n;

}


/* ================================================================
 * HELPER: ADD SHAPE
 * ================================================================ */

/* ================================================================
 * PENSKALAAN KANVAS OTOMATIS
 * ================================================================ */
// Seluruh layout PDF (header/footer/KPI/chart/tabel) didesain untuk
// kanvas 960 x 540 pt. Percobaan sebelumnya meng-set ukuran ini lewat
// Slides.Presentations.create({pageSize:...}) TERNYATA tidak terbukti
// benar-benar berlaku — bukti nyata: kartu KPI ke-6/ke-7 ("HARIAN",
// "SUDAH KELUAR") terpotong tepat di sekitar x=720-810pt, persis di
// lebar halaman default klasik Google Slides (~720pt), BUKAN di batas
// 960pt yang diminta. Field pageSize kemungkinan read-only saat create
// dan diam-diam diabaikan API, alih-alih menghasilkan error.
//
// Daripada berasumsi ulang, solusi ini membaca UKURAN HALAMAN YANG
// SEBENARNYA setelah presentasi dibuat (presentation.getPageWidth()/
// getPageHeight() — API yang terdokumentasi jelas & reliable), lalu
// seluruh koordinat x/y/lebar/tinggi/ukuran-font yang dikirim ke Slides
// diskalakan mengikuti rasio kanvas asli (960x540) terhadap kanvas
// sebenarnya. Dengan begitu tampilan tetap proporsional & tidak
// terpotong APAPUN ukuran halaman sebenarnya yang diberikan Slides.
var _PDF_DESIGN_W_ = 960;
var _PDF_DESIGN_H_ = 540;
var _PDF_SCALE_X_ = 1;
var _PDF_SCALE_Y_ = 1;
var _PDF_SCALE_F_ = 1; // untuk ukuran font — dipakai skala seragam (nilai terkecil) agar teks tidak gepeng/melar

function _pdfSetCanvasScale_(actualWidth, actualHeight) {
  _PDF_SCALE_X_ = actualWidth / _PDF_DESIGN_W_;
  _PDF_SCALE_Y_ = actualHeight / _PDF_DESIGN_H_;
  _PDF_SCALE_F_ = Math.min(_PDF_SCALE_X_, _PDF_SCALE_Y_);
  Logger.log(
    'PDF REPORT: kanvas aktual ' + actualWidth + 'x' + actualHeight +
    'pt (desain 960x540pt) -> scaleX=' + _PDF_SCALE_X_.toFixed(4) +
    ' scaleY=' + _PDF_SCALE_Y_.toFixed(4)
  );
}

function _pdfResetCanvasScale_() {
  _PDF_SCALE_X_ = 1;
  _PDF_SCALE_Y_ = 1;
  _PDF_SCALE_F_ = 1;
}

function _pdfSX_(v) { return Number(v || 0) * _PDF_SCALE_X_; }
function _pdfSY_(v) { return Number(v || 0) * _PDF_SCALE_Y_; }
function _pdfSF_(v) { return Number(v || 0) * _PDF_SCALE_F_; }


function _pdfRect_(slide, x, y, w, h, fillColor, radius) {

  const shape = slide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    _pdfSX_(x),
    _pdfSY_(y),
    _pdfSX_(w),
    _pdfSY_(h)
  );

  if (fillColor) {
    shape.getFill().setSolidFill(fillColor);
  } else {
    shape.getFill().setTransparent();
  }

  shape.getBorder().setTransparent();

  return shape;
}


/* ================================================================
 * HELPER: TEXT
 * ================================================================ */

function _pdfText_(
  slide,
  text,
  x,
  y,
  w,
  h,
  size,
  color,
  bold,
  align
) {

  var shape = slide.insertShape(
    SlidesApp.ShapeType.TEXT_BOX,
    _pdfSX_(x),
    _pdfSY_(y),
    _pdfSX_(w),
    _pdfSY_(h)
  );

  var tr = shape.getText();

  tr.setText(String(text || ''));

  tr.getTextStyle()
    .setFontFamily('Arial')
    .setFontSize(_pdfSF_(size || 10))
    .setForegroundColor(color || '#0F172A')
    .setBold(!!bold);

  if (align) {

    tr.getParagraphStyle()
      .setParagraphAlignment(align);

  }

  return shape;

}


/* ================================================================
 * HEADER
 * ================================================================ */

function _pdfHeader_(
  slide,
  title,
  subtitle,
  colors,
  pageNo
) {

  // navy header
  slide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    _pdfSX_(0),
    _pdfSY_(0),
    _pdfSX_(960),
    _pdfSY_(54)
  )
    .getFill()
    .setSolidFill(colors.navy);


  // blue accent
  slide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    _pdfSX_(0),
    _pdfSY_(0),
    _pdfSX_(960),
    _pdfSY_(5)
  )
    .getFill()
    .setSolidFill(colors.blue);


  _pdfText_(
    slide,
    title,
    32,
    12,
    600,
    22,
    18,
    '#FFFFFF',
    true
  );


  _pdfText_(
    slide,
    subtitle,
    32,
    35,
    700,
    14,
    8,
    '#CBD5E1',
    false
  );


  _pdfText_(
    slide,
    'Sistem Rusun Terpadu IKN',
    700,
    15,
    220,
    18,
    9,
    '#FFFFFF',
    true,
    SlidesApp.ParagraphAlignment.END
  );


  if (pageNo) {

    // PERBAIKAN: baris ini sebelumnya menggambar "Halaman N" di
    // koordinat y=520 — yaitu di ZONA FOOTER (y=510-540), bukan
    // header (header hanya y=0-54). _pdfFooter_ SUDAH menggambar
    // "Halaman N" di posisi yang benar (x=820, y=514) pada setiap
    // pemanggilan page-build. Baris duplikat di sini menyebabkan
    // nomor halaman tumpang-tindih (overlap) dengan footer di
    // SETIAP halaman. Dihapus — cukup satu sumber nomor halaman
    // (_pdfFooter_).
  }

}


/* ================================================================
 * FOOTER
 * ================================================================ */

function _pdfFooter_(
  slide,
  tanggal,
  colors,
  pageNo
) {

  slide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    _pdfSX_(30),
    _pdfSY_(510),
    _pdfSX_(900),
    _pdfSY_(1)
  )
    .getFill()
    .setSolidFill(colors.border);


  _pdfText_(
    slide,
    'Dokumen Resmi - Laporan Eksekutif Rusun Terpadu IKN  •  ' + tanggal,
    32,
    514,
    700,
    12,
    7,
    '#64748B',
    false
  );


  _pdfText_(
    slide,
    'Halaman ' + pageNo,
    820,
    514,
    100,
    12,
    7,
    '#64748B',
    false,
    SlidesApp.ParagraphAlignment.END
  );

}


/* ================================================================
 * KPI CARD
 * ================================================================ */

function _pdfKpi_(slide, x, y, w, h, label, value, accentColor) {

  // ============================================
  // VALIDASI POSISI
  // ============================================
  x = Number(x);
  y = Number(y);
  w = Number(w);
  h = Number(h);

  if (
    !isFinite(x) ||
    !isFinite(y) ||
    !isFinite(w) ||
    !isFinite(h)
  ) {
    throw new Error(
      '_pdfKpi_: koordinat tidak valid. ' +
      'x=' + x +
      ', y=' + y +
      ', w=' + w +
      ', h=' + h
    );
  }

  // ============================================
  // CARD
  // ============================================
  _pdfRect_(
    slide,
    x,
    y,
    w,
    h,
    '#FFFFFF'
  );

  // ============================================
  // ACCENT BAR
  // ============================================
  const accent = slide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    _pdfSX_(x),
    _pdfSY_(y),
    _pdfSX_(4),
    _pdfSY_(h)
  );

  accent.getFill().setSolidFill(
    accentColor || '#3B82F6'
  );

  accent.getBorder().setTransparent();

  // ============================================
  // LABEL
  // ============================================
  const labelText = String(
    label == null ? '' : label
  ).toUpperCase();

  const labelBox = slide.insertTextBox(
    labelText || ' ',
    _pdfSX_(x + 12),
    _pdfSY_(y + 7),
    _pdfSX_(w - 20),
    _pdfSY_(18)
  );

  labelBox
    .getText()
    .getTextStyle()
    .setFontFamily('Arial')
    .setFontSize(_pdfSF_(8))
    .setBold(true)
    .setForegroundColor('#64748B');


  // ============================================
  // VALUE
  // ============================================
  const valueText = String(
    value == null ? 0 : value
  );

  const valueBox = slide.insertTextBox(
    valueText || '0',
    _pdfSX_(x + 12),
    _pdfSY_(y + 25),
    _pdfSX_(w - 20),
    _pdfSY_(h - 30)
  );

  valueBox
    .getText()
    .getTextStyle()
    .setFontFamily('Arial')
    .setFontSize(_pdfSF_(20))
    .setBold(true)
    .setForegroundColor('#0F172A');

  return true;
}

/* ================================================================
 * NUMBER FORMAT
 * ================================================================ */

function _pdfFormatNumber_(n) {

  return Number(n || 0)
    .toLocaleString('id-ID');

}


/* ================================================================
 * PERCENT
 * ================================================================ */

function _pdfPercent_(n) {

  return Number(n || 0)
    .toFixed(1)
    .replace('.', ',') + '%';

}


/* ================================================================
 * PROGRESS BAR
 * ================================================================ */

function _pdfProgress_(
  slide,
  x,
  y,
  w,
  pct,
  color,
  colors
) {

  var p = Math.max(
    0,
    Math.min(100, pct || 0)
  );


  _pdfRect_(
    slide,
    x,
    y,
    w,
    9,
    '#E2E8F0',
    '#E2E8F0'
  );


  if (p > 0) {

    _pdfRect_(
      slide,
      x,
      y,
      w * p / 100,
      9,
      color,
      color
    );

  }

}


/* ================================================================
 * PAGE 1
 * ================================================================ */

function _pdfBuildPage1_(
  slide,
  d,
  colors,
  rusunColors
) {

  _pdfHeader_(
    slide,
    'LAPORAN RUSUN TERPADU IBU KOTA NUSANTARA',
    'Dashboard Infografis Eksekutif untuk Pimpinan  •  Laporan PDF Premium',
    colors,
    1
  );


  // --------------------------------------------------------------
  // KPI
  // --------------------------------------------------------------

  var kpis = [

    ['TOTAL PENGHUNI', d.totalPenghuni, colors.navy],

    ['RESERVASI', d.reservasi, colors.amber],

    ['PENGHUNI AKTIF', d.penghuniAktif, colors.green],

    ['PERMANEN', d.permanen, colors.indigo],

    ['TEMPORARY', d.temporary, colors.purple],

    ['HARIAN', d.harian, colors.orange],

    ['SUDAH KELUAR', d.sudahKeluar, colors.red]

  ];


  var startX = 30;
  var gap = 8;
  var cardW =
    (900 - gap * 6) / 7;


  kpis.forEach(function(kpi, i) {

    const x = 30 + (i * 130);
    const y = 80;

    // BUG SEBELUMNYA: kpi adalah array ['LABEL', nilai, warna], bukan
    // objek — kpi.label/kpi.value selalu undefined sehingga _pdfKpi_
    // menampilkan 0 untuk semua KPI. Diperbaiki jadi index array, dan
    // warna aksen per-KPI (kpi[2]) yang sebelumnya tidak pernah dipakai
    // kini benar-benar diterapkan.
    _pdfKpi_(
      slide,
      x,
      y,
      120,
      55,
      kpi[0],
      kpi[1],
      kpi[2] || '#3B82F6'
    );

  });


  // --------------------------------------------------------------
  // UNIT OCCUPANCY
  // --------------------------------------------------------------

  _pdfRect_(
    slide,
    30,
    138,
    900,
    72,
    '#FFFFFF',
    colors.border
  );


  _pdfText_(
    slide,
    'KETERISIAN UNIT RUSUN ASN',
    48,
    150,
    260,
    15,
    11,
    colors.navy,
    true
  );


  _pdfText_(
    slide,
    'Ringkasan unit terisi & kosong — seluruh rusun',
    48,
    168,
    280,
    13,
    8,
    '#94A3B8',
    false
  );


  _pdfText_(
    slide,
    _pdfPercent_(d.pctUnitTerisi),
    360,
    151,
    100,
    30,
    22,
    colors.green,
    true,
    SlidesApp.ParagraphAlignment.CENTER
  );


  _pdfText_(
    slide,
    'OKUPANSI',
    360,
    181,
    100,
    12,
    7,
    '#94A3B8',
    true,
    SlidesApp.ParagraphAlignment.CENTER
  );


  var unitCards = [

    ['TOTAL UNIT', d.totalUnit, colors.navy],

    ['TERISI', d.unitTerisi, colors.red],

    ['KOSONG', d.unitKosong, colors.green]

  ];


  unitCards.forEach(function(c, i) {

    var x = 490 + i * 140;

    _pdfRect_(
      slide,
      x,
      150,
      125,
      48,
      '#F8FAFC',
      colors.border
    );


    _pdfText_(
      slide,
      c[0],
      x + 10,
      158,
      105,
      12,
      7,
      '#64748B',
      true
    );


    _pdfText_(
      slide,
      _pdfFormatNumber_(c[1]),
      x + 10,
      173,
      105,
      20,
      15,
      c[2],
      true
    );

  });


  // --------------------------------------------------------------
  // CHART: PENGHUNI PER RUSUN
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    30,
    225,
    430,
    205,
    'Sebaran Penghuni per Rusun (Penghuni Aktif)',
    colors
  );


  _pdfBarChart_(
    slide,
    d.perRusun,
    'penghuni',
    48,
    265,
    390,
    145,
    colors,
    rusunColors
  );


  // --------------------------------------------------------------
  // KATEGORI
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    480,
    225,
    450,
    205,
    'Sebaran Kategori Penghuni',
    colors
  );


  _pdfCategoryChart_(
    slide,
    d.kategori,
    500,
    265,
    410,
    145,
    colors
  );


  _pdfFooter_(
    slide,
    d.tanggalSaja,
    colors,
    1
  );

}


/* ================================================================
 * PANEL TITLE
 * ================================================================ */

function _pdfPanelTitle_(
  slide,
  x,
  y,
  w,
  h,
  title,
  colors
) {

  _pdfRect_(
    slide,
    x,
    y,
    w,
    h,
    '#FFFFFF',
    colors.border
  );


  _pdfText_(
    slide,
    title,
    x + 15,
    y + 12,
    w - 30,
    18,
    10,
    colors.navy,
    true
  );

}


/* ================================================================
 * BAR CHART
 * ================================================================ */

function _pdfBarChart_(
  slide,
  data,
  field,
  x,
  y,
  w,
  h,
  colors,
  rusunColors
) {

  var max = 1;

  data.forEach(function(r) {

    max = Math.max(
      max,
      Number(r[field] || 0)
    );

  });


  var rowH = h / Math.max(data.length, 1);


  data.forEach(function(r, i) {

    var yy = y + i * rowH;

    var value =
      Number(r[field] || 0);

    var barW =
      (w - 95) * value / max;


    // PERBAIKAN: lebar sebelumnya 55pt @ font 7pt terlalu sempit untuk
    // nama rusun 10 karakter ("PASPAMPRES") — teks wrap ke 2 baris dan
    // terlihat terpotong (baris ke-2 tumpang tindih baris berikutnya).
    // Dilebarkan ke 60pt + font 6.5pt (masih di dalam jarak 62pt sebelum
    // bar grafik mulai, tidak menabrak elemen lain).
    _pdfText_(
      slide,
      r.rusun,
      x,
      yy,
      60,
      14,
      6.5,
      '#475569',
      true
    );


    _pdfRect_(
      slide,
      x + 62,
      yy + 2,
      w - 95,
      9,
      '#E2E8F0',
      '#E2E8F0'
    );


    if (barW > 0) {

      _pdfRect_(
        slide,
        x + 62,
        yy + 2,
        barW,
        9,
        rusunColors[r.rusun] || colors.blue,
        rusunColors[r.rusun] || colors.blue
      );

    }


    _pdfText_(
      slide,
      _pdfFormatNumber_(value),
      x + w - 28,
      yy,
      28,
      14,
      7,
      '#334155',
      true,
      SlidesApp.ParagraphAlignment.END
    );

  });

}


/* ================================================================
 * CATEGORY CHART
 * ================================================================ */

function _pdfCategoryChart_(
  slide,
  data,
  x,
  y,
  w,
  h,
  colors
) {

  if (!data.length) {

    _pdfText_(
      slide,
      'Belum ada data penghuni aktif.',
      x,
      y + 50,
      w,
      20,
      9,
      '#94A3B8',
      false,
      SlidesApp.ParagraphAlignment.CENTER
    );

    return;

  }


  var total = data.reduce(
    function(s, x) {
      return s + x.value;
    },
    0
  );


  var chartColors = [
    colors.blue,
    colors.green,
    colors.amber,
    colors.purple,
    colors.orange,
    colors.red,
    colors.indigo,
    colors.teal
  ];


  var rowH =
    Math.min(
      22,
      h / data.length
    );


  data.slice(0, 8)
    .forEach(function(item, i) {

      var yy =
        y + i * rowH;


      var pct =
        total
          ? item.value / total * 100
          : 0;


      _pdfRect_(
        slide,
        x,
        yy + 3,
        10,
        10,
        chartColors[i % chartColors.length],
        chartColors[i % chartColors.length]
      );


      _pdfText_(
        slide,
        item.label,
        x + 18,
        yy,
        180,
        16,
        7.5,
        '#334155',
        true
      );


      _pdfProgress_(
        slide,
        x + 205,
        yy + 4,
        140,
        pct,
        chartColors[i % chartColors.length],
        colors
      );


      _pdfText_(
        slide,
        _pdfFormatNumber_(item.value) +
        ' (' +
        _pdfPercent_(pct) +
        ')',
        x + 350,
        yy,
        55,
        16,
        7,
        '#475569',
        true,
        SlidesApp.ParagraphAlignment.END
      );

    });

}


/* ================================================================
 * PAGE 2
 * ================================================================ */

function _pdfBuildPage2_(
  slide,
  d,
  colors,
  rusunColors
) {

  _pdfHeader_(
    slide,
    'DASHBOARD KETERHUNIAN RUSUN — SELURUH RUSUN',
    'Monitoring unit & penghuni  •  Posisi data: ' +
      d.tanggalSaja +
      '  •  ' +
      d.totalTower +
      ' tower  •  ' +
      d.totalUnit +
      ' unit',
    colors,
    2
  );


  // --------------------------------------------------------------
  // GAUGE / KPI
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    30,
    70,
    200,
    150,
    'Tingkat Keterhunian',
    colors
  );


  _pdfText_(
    slide,
    _pdfPercent_(d.pctUnitTerisi),
    50,
    105,
    160,
    45,
    30,
    colors.green,
    true,
    SlidesApp.ParagraphAlignment.CENTER
  );


  _pdfText_(
    slide,
    _pdfFormatNumber_(d.unitTerisi) +
    ' / ' +
    _pdfFormatNumber_(d.totalUnit) +
    ' unit',
    50,
    153,
    160,
    18,
    9,
    '#475569',
    true,
    SlidesApp.ParagraphAlignment.CENTER
  );


  _pdfProgress_(
    slide,
    50,
    182,
    160,
    d.pctUnitTerisi,
    colors.green,
    colors
  );


  _pdfText_(
    slide,
    'Rata-rata ' +
    d.rataPenghuniPerUnit.toFixed(2).replace('.', ',') +
    ' penghuni per unit terisi',
    45,
    198,
    170,
    18,
    7,
    '#94A3B8',
    false,
    SlidesApp.ParagraphAlignment.CENTER
  );


  // --------------------------------------------------------------
  // PER RUSUN
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    245,
    70,
    685,
    150,
    'Visualisasi Keterhunian per Rusun',
    colors
  );


  var maxPct = 1;

  d.perRusun.forEach(function(r) {

    maxPct = Math.max(
      maxPct,
      r.pct
    );

  });


  d.perRusun.forEach(function(r, i) {

    var yy = 103 + i * 13;

    var pct = Number(r.pct || 0);

    // Batasi 0 - 100
    pct = Math.max(0, Math.min(100, pct));

    // ------------------------------------------
    // NAMA RUSUN
    // PERBAIKAN: lebar sebelumnya 60pt @ font 7pt sama-sama terlalu
    // sempit untuk "PASPAMPRES" (10 karakter), sebabkan wrap 2 baris.
    // Dilebarkan ke 63pt + font 6.5pt (gap tersedia 65pt sebelum bar
    // mulai di x=325, jadi masih aman tanpa menabrak bar).
    // ------------------------------------------
    _pdfText_(
      slide,
      String(r.rusun || ''),
      260,
      yy,
      63,
      12,
      6.5,
      '#475569',
      true
    );

    // ------------------------------------------
    // BACKGROUND BAR
    // ------------------------------------------
    _pdfRect_(
      slide,
      325,
      yy + 1,
      450,
      7,
      '#E2E8F0'
    );

    // ------------------------------------------
    // PROGRESS BAR
    // Jangan membuat rectangle kalau pct = 0
    // ------------------------------------------
    var progressWidth = 450 * pct / 100;

    if (progressWidth > 0) {

      var barColor =
        rusunColors &&
        rusunColors[r.rusun]
          ? rusunColors[r.rusun]
          : '#3B82F6';

      _pdfRect_(
        slide,
        325,
        yy + 1,
        progressWidth,
        7,
        barColor
      );

    }

    // ------------------------------------------
    // NILAI %
    // ------------------------------------------
    _pdfText_(
      slide,
      _pdfPercent_(pct) +
      '  (' +
      Number(r.unitTerisi || 0) +
      '/' +
      Number(r.totalUnit || 0) +
      ')',
      790,
      yy,
      120,
      12,
      7,
      '#334155',
      true,
      SlidesApp.ParagraphAlignment.END
    );

  });


  // --------------------------------------------------------------
  // TREND
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    30,
    235,
    560,
    220,
    'Tren Keterhunian (30 Hari Terakhir)',
    colors
  );


  _pdfTrendChart_(
    slide,
    d.trend,
    55,
    285,
    510,
    140,
    colors
  );


  // --------------------------------------------------------------
  // RINGKASAN
  // --------------------------------------------------------------

  _pdfPanelTitle_(
    slide,
    610,
    235,
    320,
    220,
    'Ringkasan Keterhunian',
    colors
  );


  var summary = [

    ['Unit Terisi', d.unitTerisi, colors.red],

    ['Unit Kosong', d.unitKosong, colors.green],

    ['Total Unit', d.totalUnit, colors.navy],

    ['Tingkat Keterhunian',
      _pdfPercent_(d.pctUnitTerisi),
      colors.blue]

  ];


  summary.forEach(function(s, i) {

    var yy = 275 + i * 40;


    _pdfText_(
      slide,
      s[0],
      635,
      yy,
      160,
      14,
      8,
      '#64748B',
      true
    );


    _pdfText_(
      slide,
      String(s[1]),
      635,
      yy + 15,
      240,
      20,
      13,
      s[2],
      true
    );

  });


  _pdfFooter_(
    slide,
    d.tanggalSaja,
    colors,
    2
  );

}


/* ================================================================
 * TREND CHART
 * ================================================================ */

function _pdfTrendChart_(
  slide,
  trend,
  x,
  y,
  w,
  h,
  colors
) {

  if (!trend || !trend.length) return;


  var max = 1;

  trend.forEach(function(t) {

    max = Math.max(
      max,
      Number(t.value || 0)
    );

  });


  var barW =
    (w - 20) /
    trend.length;


  trend.forEach(function(t, i) {

    var value =
      Number(t.value || 0);


    var bh =
      (h - 30) *
      value /
      max;


    var xx =
      x +
      i * barW;


    var barHeight = Math.max(
      1,
      bh
    );

    slide.insertShape(
      SlidesApp.ShapeType.RECTANGLE,
      _pdfSX_(xx),
      _pdfSY_(y + h - barHeight),
      _pdfSX_(Math.max(2, barW - 2)),
      _pdfSY_(barHeight)
    )
      .getFill()
      .setSolidFill(
        colors.blue
      );

  });


  _pdfText_(
    slide,
    '30 hari',
    x,
    y + h + 3,
    100,
    12,
    7,
    '#94A3B8',
    false
  );


  _pdfText_(
    slide,
    _pdfFormatNumber_(max) +
    ' penghuni aktif maksimum',
    x + w - 180,
    y + h + 3,
    180,
    12,
    7,
    '#94A3B8',
    false,
    SlidesApp.ParagraphAlignment.END
  );

}


/* ================================================================
 * PAGE 3 — RUSUN
 * ================================================================ */

function _pdfBuildPage3_(
  slide,
  d,
  colors,
  rusunColors
) {

  _pdfHeader_(
    slide,
    'RINGKASAN KETERHUNIAN PER RUSUN',
    'Rekap unit, tower dan penghuni aktif',
    colors,
    3
  );


  var headers = [
    'RUSUN',
    'TOWER',
    'TOTAL UNIT',
    'TERISI',
    'KOSONG',
    'PENGHUNI',
    'KETERHUNIAN'
  ];


  var widths = [
    141,
    101,
    135,
    113,
    113,
    124,
    169
  ];
  // PERBAIKAN: lebar kolom sebelumnya (125+90+120+100+100+110+150 = 795)
  // hanya mengisi x=35 s/d x=830, menyisakan margin kanan ~130pt yang
  // kosong dan timpang — semua panel lain di laporan ini (header, KPI,
  // chart, footer) memakai lebar konten simetris 900pt (x=30 s/d x=930).
  // Lebar di atas diskalakan proporsional (faktor ~1.126x) agar tabel
  // mengisi lebar yang sama (x=35 s/d x=931), sejajar dengan panel lain.


  var x0 = 35;
  var y0 = 85;
  var rowH = 38;


  var xx = x0;


  headers.forEach(function(h, i) {

    _pdfRect_(
      slide,
      xx,
      y0,
      widths[i],
      32,
      colors.navy,
      colors.navy
    );


    _pdfText_(
      slide,
      h,
      xx + 5,
      y0 + 9,
      widths[i] - 10,
      15,
      7,
      '#FFFFFF',
      true,
      SlidesApp.ParagraphAlignment.CENTER
    );


    xx += widths[i];

  });


  d.perRusun.forEach(function(r, ri) {

    var yy =
      y0 +
      32 +
      ri * rowH;


    var values = [

      r.rusun,

      r.towers,

      _pdfFormatNumber_(r.totalUnit),

      _pdfFormatNumber_(r.unitTerisi),

      _pdfFormatNumber_(r.unitKosong),

      _pdfFormatNumber_(r.penghuni),

      _pdfPercent_(r.pct)

    ];


    var xx2 = x0;


    values.forEach(function(v, i) {

      var fill =
        ri % 2 === 0
          ? '#FFFFFF'
          : '#F8FAFC';


      _pdfRect_(
        slide,
        xx2,
        yy,
        widths[i],
        rowH,
        fill,
        colors.border
      );


      var txtColor =
        i === 0
          ? rusunColors[r.rusun]
          : '#334155';


      _pdfText_(
        slide,
        v,
        xx2 + 5,
        yy + 11,
        widths[i] - 10,
        15,
        i === 0 ? 8 : 8,
        txtColor,
        true,
        SlidesApp.ParagraphAlignment.CENTER
      );


      xx2 += widths[i];

    });

  });


  // TOTAL
  var totalY =
    y0 +
    32 +
    d.perRusun.length *
    rowH;


  var totalPct =
    d.perRusun.reduce(
      function(s, r) {
        return s + r.unitTerisi;
      },
      0
    );


  var totalPenghuni =
    d.perRusun.reduce(
      function(s, r) {
        return s + r.penghuni;
      },
      0
    );


  var totalValues = [

    // PERBAIKAN: baris di bawah ini SEBELUMNYA melewatkan SEMUA kolom
    // (termasuk label teks & persentase yang sudah diformat) ke
    // _pdfFormatNumber_() saat render, yang melakukan Number(v) — untuk
    // string seperti "TOTAL" atau "30,0%", Number(...) = NaN, sehingga
    // tercetak "NaN". Sekarang tiap kolom diformat SEKALI di sini sesuai
    // jenisnya (label apa adanya, angka lewat _pdfFormatNumber_,
    // persentase apa adanya dari _pdfPercent_), dan saat render TIDAK
    // diformat ulang. Label "TOTAL" juga diganti "Jumlah" sesuai
    // permintaan.
    'Jumlah',

    _pdfFormatNumber_(
      d.perRusun.reduce(
        function(s, r) {
          return s + r.towers;
        },
        0
      )
    ),

    _pdfFormatNumber_(
      d.perRusun.reduce(
        function(s, r) {
          return s + r.totalUnit;
        },
        0
      )
    ),

    _pdfFormatNumber_(totalPct),

    _pdfFormatNumber_(
      d.perRusun.reduce(
        function(s, r) {
          return s + r.unitKosong;
        },
        0
      )
    ),

    _pdfFormatNumber_(totalPenghuni),

    // Rata-rata keterhunian SELURUH rusun (unit terisi / total unit),
    // bukan rata-rata dari tujuh angka persentase per rusun.
    _pdfPercent_(
      d.perRusun.reduce(
        function(s, r) {
          return s + r.unitTerisi;
        },
        0
      ) /
      d.perRusun.reduce(
        function(s, r) {
          return s + r.totalUnit;
        },
        0
      ) *
      100
    )

  ];


  var xx3 = x0;


  totalValues.forEach(function(v, i) {

    _pdfRect_(
      slide,
      xx3,
      totalY,
      widths[i],
      rowH,
      '#E2E8F0',
      '#CBD5E1'
    );


    _pdfText_(
      slide,
      String(v),
      xx3 + 5,
      totalY + 11,
      widths[i] - 10,
      15,
      8,
      colors.navy,
      true,
      SlidesApp.ParagraphAlignment.CENTER
    );


    xx3 += widths[i];

  });


  _pdfFooter_(
    slide,
    d.tanggalSaja,
    colors,
    3
  );

}


// ═══════════════════════════════════════════════════════════════
// AUTOMATIC PREMIUM PDF REPORT + EMAIL CONFIGURATION
// ═══════════════════════════════════════════════════════════════
// Prinsip: TIDAK ADA renderer PDF kedua. Satu-satunya engine PDF untuk
// jalur otomatis tetap generateServerPDFReport() (di atas, TIDAK diubah
// oleh blok ini) — persis fungsi yang sama yang sudah dipakai proses
// terjadwal sebelumnya. Blok ini hanya menambah: (1) penyimpanan
// konfigurasi Recipient Email + toggle Automatic Report di
// PropertiesService (tidak ada database baru), (2) pemasangan/pelepasan
// trigger terjadwal (Jumat 17:00, mengikuti Project Time Zone Apps
// Script), dan (3) pencatatan status Last Sent/Last Status untuk
// ditampilkan di menu "PDF Report Configuration".
//
// PDF Manual (tombol "Laporan PDF Premium" di browser, jsPDF sisi
// klien) TIDAK disentuh sama sekali oleh kode di bawah ini.

var PDF_REPORT_PROP_RECIPIENTS = 'PDF_REPORT_RECIPIENT_EMAILS';
var PDF_REPORT_PROP_AUTO_ENABLED = 'PDF_REPORT_AUTO_ENABLED';
var PDF_REPORT_PROP_LAST_SENT_AT = 'PDF_REPORT_LAST_SENT_AT';
var PDF_REPORT_PROP_LAST_STATUS = 'PDF_REPORT_LAST_STATUS';
var PDF_REPORT_PROP_LAST_ERROR = 'PDF_REPORT_LAST_ERROR';
var PDF_REPORT_PROP_SCHEDULE_DAY = 'PDF_REPORT_SCHEDULE_DAY';
var PDF_REPORT_PROP_SCHEDULE_TIME = 'PDF_REPORT_SCHEDULE_TIME';
var PDF_REPORT_PROP_SCHEDULE_TIMEZONE = 'PDF_REPORT_SCHEDULE_TIMEZONE';
var PDF_REPORT_PROP_PREMIUM_SNAPSHOT_FILE_ID = 'PDF_REPORT_PREMIUM_SNAPSHOT_FILE_ID';
var PDF_REPORT_PROP_PREMIUM_SNAPSHOT_AT = 'PDF_REPORT_PREMIUM_SNAPSHOT_AT';
var PDF_REPORT_PROP_PREMIUM_SNAPSHOT_NAME = 'PDF_REPORT_PREMIUM_SNAPSHOT_NAME';
var PDF_REPORT_TRIGGER_HANDLER = 'sendScheduledPDFReport';

// Jadwal default mempertahankan perilaku lama: Jumat 17:00 WITA.
var PDF_REPORT_DEFAULT_DAY = 'FRIDAY';
var PDF_REPORT_DEFAULT_TIME = '17:00';
var PDF_REPORT_DEFAULT_TIMEZONE = 'WITA';
var PDF_REPORT_TIMEZONE_IDS = {
  WIB: 'Asia/Jakarta',
  WITA: 'Asia/Makassar',
  WIT: 'Asia/Jayapura'
};
var PDF_REPORT_DAY_LABELS = {
  MONDAY: 'Senin', TUESDAY: 'Selasa', WEDNESDAY: 'Rabu',
  THURSDAY: 'Kamis', FRIDAY: 'Jumat', SATURDAY: 'Sabtu', SUNDAY: 'Minggu'
};

// Satu-satunya tempat yang benar-benar generate + kirim email, dipakai
// baik oleh trigger terjadwal (sendScheduledPDFReport) maupun tombol
// "Test Send" (testSendPDFReportNow) — menghindari duplicate code.
// Melempar (throw) error apa adanya; pemanggil yang menentukan
// penanganannya (email error ke admin vs. respons ke UI).
// Menerima array email (1 atau lebih). MailApp mendukung banyak
// penerima sekaligus lewat "to" berformat comma-separated.
function _savePremiumPDFSnapshot_(pdfBlob, originalFileName) {
  if (!pdfBlob) throw new Error('Blob PDF Premium kosong.');

  var props = PropertiesService.getScriptProperties();
  var fileId = String(props.getProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_FILE_ID) || '').trim();
  var snapshotName = 'AUTO_SOURCE_Laporan_PDF_Premium_Rusun_IKN.pdf';
  var bytes = pdfBlob.getBytes();
  var existingFile = null;

  if (fileId) {
    try {
      existingFile = DriveApp.getFileById(fileId);
      existingFile.getName();
    } catch (eMissing) {
      existingFile = null;
      fileId = '';
      props.deleteProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_FILE_ID);
    }
  }

  if (existingFile) {
    var updateUrl = 'https://www.googleapis.com/upload/drive/v3/files/' +
      encodeURIComponent(fileId) + '?uploadType=media';
    var updateResponse = UrlFetchApp.fetch(updateUrl, {
      method: 'patch',
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      contentType: 'application/pdf',
      payload: bytes,
      muteHttpExceptions: true
    });
    var updateCode = updateResponse.getResponseCode();
    if (updateCode < 200 || updateCode >= 300) {
      throw new Error('Gagal memperbarui snapshot PDF Premium di Drive. HTTP ' + updateCode + ': ' + updateResponse.getContentText());
    }
    try { existingFile.setName(snapshotName); } catch (eName) {}
  } else {
    var created = DriveApp.createFile(Utilities.newBlob(bytes, 'application/pdf', snapshotName));
    fileId = created.getId();
    props.setProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_FILE_ID, fileId);
  }

  var generatedAt = new Date().toISOString();
  props.setProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_AT, generatedAt);
  props.setProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_NAME, String(originalFileName || snapshotName));

  return { fileId: fileId, generatedAt: generatedAt, originalFileName: String(originalFileName || snapshotName) };
}

function _getPremiumPDFSnapshot_() {
  var props = PropertiesService.getScriptProperties();
  var fileId = String(props.getProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_FILE_ID) || '').trim();
  if (!fileId) {
    throw new Error('Snapshot Laporan PDF Premium belum tersedia. Super Admin perlu menjalankan tombol Laporan PDF Premium satu kali agar sistem menyimpan sumber PDF identik untuk pengiriman terjadwal.');
  }

  try {
    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob().setContentType('application/pdf');
    if (!blob.getBytes().length) throw new Error('File snapshot kosong.');
    return {
      blob: blob,
      generatedAt: props.getProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_AT) || '',
      originalFileName: props.getProperty(PDF_REPORT_PROP_PREMIUM_SNAPSHOT_NAME) || file.getName()
    };
  } catch (error) {
    throw new Error('Snapshot Laporan PDF Premium tidak dapat dibaca: ' + (error.message || String(error)));
  }
}

function _deliverPDFReportOnce_(recipientEmails) {
  var recipients = Array.isArray(recipientEmails) ? recipientEmails : [recipientEmails];
  recipients = recipients.map(function (e) { return String(e || '').trim(); }).filter(Boolean);
  if (recipients.length === 0) throw new Error('Recipient Email kosong.');

  var now = new Date();
  var snapshot = _getPremiumPDFSnapshot_();
  var tanggal = Utilities.formatDate(now, RUSUN_TIMEZONE, 'dd MMMM yyyy');
  var fileName = Utilities.formatDate(now, 'Asia/Makassar', 'yyyyMMdd') +
    '_Laporan_Okupansi_Rusun ASN_IKN_Jam_' +
    Utilities.formatDate(now, 'Asia/Makassar', 'HH.mm') + '_WITA.pdf';
  var namedBlob = snapshot.blob.setName(fileName);

  MailApp.sendEmail({
    to: recipients.join(','),
    subject: Utilities.formatDate(now, RUSUN_TIMEZONE, 'yyyyMMdd') + '_Laporan Okupansi RUSUN ASN - IKN',
    htmlBody: '<div style="font-family:Arial,sans-serif;color:#334155;line-height:1.6">' +
      '<div style="background:#0F172A;color:white;padding:18px 22px;border-radius:8px 8px 0 0">' +
      '<div style="font-size:18px;font-weight:bold">LAPORAN PDF PREMIUM — RUSUN TERPADU IKN</div>' +
      '<div style="font-size:12px;color:#CBD5E1;margin-top:4px">Format dan isi PDF identik dengan hasil tombol Laporan PDF Premium</div></div>' +
      '<div style="border:1px solid #E2E8F0;border-top:none;padding:22px">' +
      '<p>Yth. Bapak/Ibu,</p>' +
      '<p>Terlampir <b>Laporan PDF Premium Rusun IKN</b> untuk pengiriman terjadwal tanggal <b>' + tanggal + '</b>.</p>' +
      '<p>Dokumen yang dilampirkan menggunakan berkas PDF Premium lengkap yang sama dengan hasil tombol download manual, bukan Ringkasan Eksekutif 3 halaman.</p>' +
      '<p style="font-size:12px;color:#64748B">Email ini dikirim otomatis oleh Sistem Rusun Terpadu IKN. Mohon tidak membalas email ini.</p>' +
      '</div></div>',
    attachments: [namedBlob],
    name: 'Sistem Rusun Terpadu IKN'
  });

  return { fileName: fileName, recipients: recipients, sourceGeneratedAt: snapshot.generatedAt };
}

// Mencatat hasil pengiriman (sukses/gagal) ke PropertiesService supaya
// bisa ditampilkan di menu "PDF Report Configuration". Last Sent hanya
// diperbarui saat sukses; Last Status diperbarui setiap kali dijalankan.
function _recordPDFReportResult_(success, errorMessage) {
  try {
    var props = PropertiesService.getScriptProperties();
    if (success) {
      props.setProperty(PDF_REPORT_PROP_LAST_SENT_AT, new Date().toISOString());
      props.setProperty(PDF_REPORT_PROP_LAST_STATUS, 'Success');
      props.deleteProperty(PDF_REPORT_PROP_LAST_ERROR);
    } else {
      props.setProperty(PDF_REPORT_PROP_LAST_STATUS, 'Failed');
      props.setProperty(PDF_REPORT_PROP_LAST_ERROR, String(errorMessage || 'Unknown error'));
    }
  } catch (e) {
    console.error('_recordPDFReportResult_ gagal menulis Script Properties: ' + e);
  }
}

// Membaca dan memvalidasi jadwal tersimpan. Nilai default mempertahankan
// perilaku sebelumnya (Jumat 17:00 WITA) agar konfigurasi lama tetap kompatibel.
function _getPDFReportSchedule_() {
  var props = PropertiesService.getScriptProperties();
  var validDays = Object.keys(PDF_REPORT_DAY_LABELS);
  var day = String(props.getProperty(PDF_REPORT_PROP_SCHEDULE_DAY) || PDF_REPORT_DEFAULT_DAY).toUpperCase();
  var time = String(props.getProperty(PDF_REPORT_PROP_SCHEDULE_TIME) || PDF_REPORT_DEFAULT_TIME);
  var timezone = String(props.getProperty(PDF_REPORT_PROP_SCHEDULE_TIMEZONE) || PDF_REPORT_DEFAULT_TIMEZONE).toUpperCase();

  if (validDays.indexOf(day) < 0) day = PDF_REPORT_DEFAULT_DAY;
  if (!/^([01]\d|2[0-3]):([0-5]\d)$/.test(time)) time = PDF_REPORT_DEFAULT_TIME;
  if (!PDF_REPORT_TIMEZONE_IDS[timezone]) timezone = PDF_REPORT_DEFAULT_TIMEZONE;

  var parts = time.split(':');
  return {
    day: day,
    dayLabel: PDF_REPORT_DAY_LABELS[day],
    time: time,
    hour: parseInt(parts[0], 10),
    minute: parseInt(parts[1], 10),
    timezone: timezone,
    timezoneId: PDF_REPORT_TIMEZONE_IDS[timezone],
    label: 'Setiap ' + PDF_REPORT_DAY_LABELS[day] + ', ' + time + ' ' + timezone
  };
}

function _pdfWeekDayEnum_(day) {
  var map = {
    MONDAY: ScriptApp.WeekDay.MONDAY,
    TUESDAY: ScriptApp.WeekDay.TUESDAY,
    WEDNESDAY: ScriptApp.WeekDay.WEDNESDAY,
    THURSDAY: ScriptApp.WeekDay.THURSDAY,
    FRIDAY: ScriptApp.WeekDay.FRIDAY,
    SATURDAY: ScriptApp.WeekDay.SATURDAY,
    SUNDAY: ScriptApp.WeekDay.SUNDAY
  };
  return map[day] || ScriptApp.WeekDay.FRIDAY;
}

// Memasang ulang trigger saat konfigurasi disimpan sehingga perubahan hari,
// jam, atau zona waktu langsung berlaku dan tidak menimbulkan trigger ganda.
function _ensurePDFReportTrigger_(enable) {
  var triggers = ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === PDF_REPORT_TRIGGER_HANDLER;
  });

  triggers.forEach(function (t) { ScriptApp.deleteTrigger(t); });
  if (!enable) {
    return triggers.length > 0
      ? 'Scheduler Laporan PDF Otomatis dinonaktifkan.'
      : 'Scheduler Laporan PDF Otomatis sudah tidak aktif.';
  }

  var schedule = _getPDFReportSchedule_();
  ScriptApp.newTrigger(PDF_REPORT_TRIGGER_HANDLER)
    .timeBased()
    .inTimezone(schedule.timezoneId)
    .onWeekDay(_pdfWeekDayEnum_(schedule.day))
    .atHour(schedule.hour)
    .nearMinute(schedule.minute)
    .create();

  return 'Scheduler berhasil dipasang: ' + schedule.label +
    ' (eksekusi mengikuti jendela waktu Google Apps Script, sekitar waktu tersebut).';
}

// Dipanggil manual (sekali) oleh admin dari editor Apps Script apabila
// pemasangan otomatis lewat savePDFReportConfig() gagal karena izin OAuth.
function installPDFReportTrigger() {
  return _ensurePDFReportTrigger_(true);
}

// Dibaca oleh menu "PDF Report Configuration" untuk mengisi form dan
// panel status (Recipient Email, Automatic Report ON/OFF, Last Sent,
// Last Status, status trigger server, Project Time Zone terdeteksi).
function getPDFReportConfig(token) {
  try {
    _requireSuperAdmin_(token);
    var props = PropertiesService.getScriptProperties();
    var triggerInstalled = ScriptApp.getProjectTriggers().some(function (t) {
      return t.getHandlerFunction() === PDF_REPORT_TRIGGER_HANDLER;
    });
    var schedule = _getPDFReportSchedule_();
    var storedRecipients = String(props.getProperty(PDF_REPORT_PROP_RECIPIENTS) || '')
      .split(',')
      .map(function (e) { return e.trim(); })
      .filter(Boolean);
    return {
      success: true,
      recipientEmails: storedRecipients,
      autoEnabled: String(props.getProperty(PDF_REPORT_PROP_AUTO_ENABLED) || '').toLowerCase() === 'true',
      scheduleDay: schedule.day,
      scheduleDayLabel: schedule.dayLabel,
      scheduleTime: schedule.time,
      scheduleTimezone: schedule.timezone,
      scheduleTimezoneId: schedule.timezoneId,
      scheduleLabel: schedule.label,
      lastSentAt: props.getProperty(PDF_REPORT_PROP_LAST_SENT_AT) || '',
      lastStatus: props.getProperty(PDF_REPORT_PROP_LAST_STATUS) || '',
      lastError: props.getProperty(PDF_REPORT_PROP_LAST_ERROR) || '',
      triggerInstalled: triggerInstalled,
      projectTimeZone: Session.getScriptTimeZone()
    };
  } catch (e) {
    return { success: false, message: 'Gagal membaca konfigurasi: ' + (e.message || e.toString()) };
  }
}
function savePDFReportConfig(payload, token) {
  try {
    _requireSuperAdmin_(token);
    payload = payload || {};
    var rawList = Array.isArray(payload.recipientEmails)
      ? payload.recipientEmails
      : String(payload.recipientEmail || payload.recipientEmails || '').split(',');
    var emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

    var seen = {};
    var emails = [];
    for (var i = 0; i < rawList.length; i++) {
      var email = String(rawList[i] || '').trim();
      if (!email) continue;
      if (!emailRegex.test(email)) {
        return { success: false, message: 'Format email tidak valid: ' + email };
      }
      var key = email.toLowerCase();
      if (seen[key]) continue;
      seen[key] = true;
      emails.push(email);
    }

    var autoEnabled = !!payload.autoEnabled;
    var scheduleDay = String(payload.scheduleDay || PDF_REPORT_DEFAULT_DAY).toUpperCase();
    var scheduleTime = String(payload.scheduleTime || PDF_REPORT_DEFAULT_TIME);
    var scheduleTimezone = String(payload.scheduleTimezone || PDF_REPORT_DEFAULT_TIMEZONE).toUpperCase();

    if (!PDF_REPORT_DAY_LABELS[scheduleDay]) {
      return { success: false, message: 'Hari pengiriman tidak valid.' };
    }
    if (!/^([01]\d|2[0-3]):([0-5]\d)$/.test(scheduleTime)) {
      return { success: false, message: 'Format jam tidak valid. Gunakan HH:mm.' };
    }
    if (!PDF_REPORT_TIMEZONE_IDS[scheduleTimezone]) {
      return { success: false, message: 'Zona waktu harus WIB, WITA, atau WIT.' };
    }
    if (autoEnabled && emails.length === 0) {
      return { success: false, message: 'Minimal 1 Recipient Email wajib diisi untuk mengaktifkan Automatic Report.' };
    }

    var props = PropertiesService.getScriptProperties();
    props.setProperty(PDF_REPORT_PROP_RECIPIENTS, emails.join(','));
    props.setProperty(PDF_REPORT_PROP_AUTO_ENABLED, autoEnabled ? 'true' : 'false');
    props.setProperty(PDF_REPORT_PROP_SCHEDULE_DAY, scheduleDay);
    props.setProperty(PDF_REPORT_PROP_SCHEDULE_TIME, scheduleTime);
    props.setProperty(PDF_REPORT_PROP_SCHEDULE_TIMEZONE, scheduleTimezone);

    var triggerMsg = _ensurePDFReportTrigger_(autoEnabled);
    return {
      success: true,
      message: 'Konfigurasi tersimpan (' + emails.length + ' penerima). ' + triggerMsg,
      config: getPDFReportConfig(token)
    };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan konfigurasi: ' + (e.message || e.toString()) };
  }
}
function testSendPDFReportNow(token) {
  try {
    _requireSuperAdmin_(token);
    var recipients = String(
      PropertiesService.getScriptProperties().getProperty(PDF_REPORT_PROP_RECIPIENTS) || ''
    ).split(',').map(function (e) { return e.trim(); }).filter(Boolean);

    if (recipients.length === 0) {
      return { success: false, message: 'Recipient Email belum dikonfigurasi. Simpan konfigurasi terlebih dahulu.' };
    }

    var result = _deliverPDFReportOnce_(recipients);
    _recordPDFReportResult_(true);
    return { success: true, message: 'Test Send berhasil. PDF (' + result.fileName + ') telah dikirim ke ' + recipients.join(', ') + '.' };
  } catch (error) {
    _recordPDFReportResult_(false, error.message || String(error));
    return { success: false, message: 'Test Send gagal: ' + (error.message || String(error)) };
  }
}
function sendManualPDFReportEmail(base64Pdf, downloadFileName) {
  try {
    if (!base64Pdf) {
      _recordPDFReportResult_(false, 'Data PDF dari browser kosong (sendManualPDFReportEmail).');
      return { success: false, configured: true, message: 'Data PDF kosong, email tidak dikirim.' };
    }

    var decodedBytes = Utilities.base64Decode(base64Pdf);
    var sourceFileName = String(downloadFileName || 'Laporan_PDF_Premium_Rusun_IKN.pdf');
    var sourceBlob = Utilities.newBlob(decodedBytes, 'application/pdf', sourceFileName);
    var snapshotWarning = '';

    // Simpan/replace satu snapshot privat di Google Drive. Byte PDF berasal langsung
    // dari doc jsPDF yang sama dengan file download manual, sehingga lampiran cron
    // berikutnya identik — tidak dirender ulang oleh generator server yang berbeda.
    try {
      _savePremiumPDFSnapshot_(sourceBlob, sourceFileName);
    } catch (snapshotError) {
      snapshotWarning = ' Snapshot otomatis gagal diperbarui: ' + (snapshotError.message || String(snapshotError));
      console.error(snapshotWarning);
    }

    var recipients = String(
      PropertiesService.getScriptProperties().getProperty(PDF_REPORT_PROP_RECIPIENTS) || ''
    ).split(',').map(function (e) { return e.trim(); }).filter(Boolean);

    if (recipients.length === 0) {
      return {
        success: false,
        configured: false,
        message: 'Email penerima belum dikonfigurasi. PDF tetap berhasil diunduh dan snapshot otomatis telah disiapkan.' + snapshotWarning
      };
    }

    var attachmentName =
      Utilities.formatDate(new Date(), RUSUN_TIMEZONE, 'yyyyMMdd') +
      '_Laporan Okupansi RUSUN ASN - IKN.pdf';
    var emailBlob = Utilities.newBlob(decodedBytes, 'application/pdf', attachmentName);
    var subjectTanggal = Utilities.formatDate(new Date(), RUSUN_TIMEZONE, 'yyyyMMdd');

    MailApp.sendEmail({
      to: recipients.join(','),
      subject: subjectTanggal + '_Laporan Okupansi RUSUN ASN - IKN',
      body: 'Laporan Okupansi RUSUN ASN telah dibuat dan dilampirkan secara otomatis dari aplikasi.',
      attachments: [emailBlob],
      name: 'Sistem Rusun Terpadu IKN'
    });

    _recordPDFReportResult_(true);
    return {
      success: true,
      configured: true,
      message: 'PDF juga telah dikirim ke: ' + recipients.join(', ') + snapshotWarning
    };
  } catch (error) {
    _recordPDFReportResult_(false, error.message || String(error));
    console.error('sendManualPDFReportEmail ERROR:', error);
    return { success: false, configured: true, message: 'Gagal mengirim email: ' + (error.message || String(error)) };
  }
}

// PERBAIKAN REAL-TIME: dipanggil oleh browser di latar belakang (tanpa
// men-download file, tanpa mengirim email) supaya snapshot PDF Premium di
// Drive yang dipakai trigger terjadwal (_getPremiumPDFSnapshot_) selalu
// diperbarui secara berkala dari data yang sedang aktif dilihat pengguna,
// bukan hanya saat seseorang mengklik tombol download manual. Tanpa fungsi
// ini, snapshot bisa basi berhari-hari sampai ada yang membuka menu Laporan
// PDF Premium lagi. Tidak menyentuh Recipient Email/pengiriman email sama
// sekali — murni menimpa satu file snapshot yang sama dengan
// _savePremiumPDFSnapshot_ (dipakai juga oleh sendManualPDFReportEmail).
function saveSilentPDFSnapshot(base64Pdf, downloadFileName) {
  try {
    if (!base64Pdf) {
      return { success: false, message: 'Data PDF dari browser kosong (saveSilentPDFSnapshot).' };
    }
    var decodedBytes = Utilities.base64Decode(base64Pdf);
    var sourceFileName = String(downloadFileName || 'Laporan_PDF_Premium_Rusun_IKN.pdf');
    var sourceBlob = Utilities.newBlob(decodedBytes, 'application/pdf', sourceFileName);
    var snapshot = _savePremiumPDFSnapshot_(sourceBlob, sourceFileName);
    return { success: true, generatedAt: snapshot.generatedAt };
  } catch (error) {
    console.error('saveSilentPDFSnapshot ERROR:', error);
    return { success: false, message: error.message || String(error) };
  }
}

// Dijalankan oleh trigger terjadwal (Jumat 17:00, lihat
// _ensurePDFReportTrigger_). Perilaku pada error tetap dipertahankan
// seperti sebelumnya: kirim notifikasi error ke admin lalu throw,
// supaya kegagalan tetap tercatat di log eksekusi Apps Script.
function sendScheduledPDFReport() {
  try {
    var props = PropertiesService.getScriptProperties();
    var autoEnabled = String(props.getProperty(PDF_REPORT_PROP_AUTO_ENABLED) || '').toLowerCase() === 'true';
    var recipients = String(props.getProperty(PDF_REPORT_PROP_RECIPIENTS) || '')
      .split(',').map(function (e) { return e.trim(); }).filter(Boolean);

    if (!autoEnabled) {
      console.log('sendScheduledPDFReport: Automatic Report berstatus OFF, pengiriman dilewati.');
      return;
    }
    if (recipients.length === 0) {
      _recordPDFReportResult_(false, 'Recipient Email belum dikonfigurasi.');
      console.warn('sendScheduledPDFReport: Recipient Email kosong, pengiriman dilewati.');
      return;
    }

    _deliverPDFReportOnce_(recipients);
    _recordPDFReportResult_(true);

    console.log('PDF berhasil dikirim ke: ' + recipients.join(', '));

  } catch (error) {

    _recordPDFReportResult_(false, error.message || String(error));
    console.error('Gagal mengirim PDF:', error);

    try {
      MailApp.sendEmail({
        to: 'ekocharko2019@gmail.com',
        subject: 'ERROR - Cron Laporan Rusun IKN',
        htmlBody: `
        <div style="font-family:Arial,sans-serif">

          <h3>
            Gagal membuat/mengirim laporan PDF
          </h3>

          <p>
            Terjadi error pada proses Cron.
          </p>

          <pre style="
            background:#f8fafc;
            border:1px solid #e2e8f0;
            padding:12px;
            border-radius:6px;
            white-space:pre-wrap;
          ">${error.stack || error.message}</pre>

        </div>
      `
      });
    } catch (eNotify) {
      console.error('Gagal mengirim notifikasi error ke admin:', eNotify);
    }

    throw error;

  }

}



// ═══════════════════════════════════════════════════════════════
// BULK IMPORT RESERVASI CALON PENGHUNI
// Menjaga satu sumber aturan bisnis dengan memanggil saveReservasiLengkap().
// ═══════════════════════════════════════════════════════════════
function _normalizeBulkDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, RUSUN_TIMEZONE, "yyyy-MM-dd");
  }
  var s = String(value == null ? "" : value).trim();
  if (!s) return "";
  var m;
  if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/))) {
    return m[1] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[3]).slice(-2);
  }
  if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/))) {
    return m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
  }
  return s;
}

function bulkImportReservasi(rows) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    if (!Array.isArray(rows) || rows.length === 0) {
      return { success: false, message: "Tidak ada data untuk diimpor.", imported: 0, failed: 0, results: [] };
    }
    if (rows.length > 200) {
      return { success: false, message: "Maksimal 200 reservasi per impor.", imported: 0, failed: rows.length, results: [] };
    }
    locked = lock.tryLock(30000);
    if (!locked) {
      return { success: false, message: "Sistem sedang memproses data lain. Coba impor kembali beberapa saat lagi.", imported: 0, failed: rows.length, results: [] };
    }

    var results = [];
    var imported = 0;
    var failed = 0;
    var seen = {};

    for (var i = 0; i < rows.length; i++) {
      var source = rows[i] || {};
      var data = {
        tglReservasi: _normalizeBulkDate_(source.tglReservasi),
        nama: String(source.nama || "").trim(),
        jk: String(source.jk || "").trim(),
        nip: String(source.nip || "").trim(),
        instansi: String(source.instansi || "").trim(),
        unitKerja: String(source.unitKerja || "").trim(),
        hp: String(source.hp || "").trim(),
        email: String(source.email || "").trim(),
        statusKepegawaian: String(source.statusKepegawaian || "").trim(),
        lainnya: String(source.lainnya || "").trim(),
        statusPerkawinan: String(source.statusPerkawinan || "").trim(),
        namaPasangan: String(source.namaPasangan || "").trim(),
        jmlAnak: String(source.jmlAnak == null || source.jmlAnak === "" ? "0" : source.jmlAnak).trim(),
        tipePenghuni: String(source.tipePenghuni || "").trim(),
        rusun: String(source.rusun || "").trim(),
        tower: String(source.tower || "").trim(),
        unit: String(source.unit || "").trim(),
        kamar: String(source.kamar || "").trim(),
        rencanaCheckIn: _normalizeBulkDate_(source.rencanaCheckIn),
        rencanaCheckOut: _normalizeBulkDate_(source.rencanaCheckOut),
        rencanaCheckOutJam: String(source.rencanaCheckOutJam || "12:00").trim(),
        kebutuhanKhusus: String(source.kebutuhanKhusus || "").trim(),
        keterangan: String(source.keterangan || "").trim(),
        relationshipStatus: String(source.relationshipStatus || "").trim(),
        editedBy: String(source.editedBy || "Bulk Import").trim()
      };

      var label = data.nama || ("Baris " + (i + 2));
      var errors = [];
      if (!data.nama) errors.push("Nama wajib diisi");
      if (!data.rusun) errors.push("Rusun wajib diisi");
      if (!data.unit) errors.push("Unit wajib diisi");
      if (!data.rencanaCheckIn) errors.push("Tanggal Check-In wajib diisi");
      if (!data.rencanaCheckOut) errors.push("Tanggal Check-Out wajib diisi");
      if (data.rencanaCheckIn && data.rencanaCheckOut && data.rencanaCheckOut < data.rencanaCheckIn) errors.push("Tanggal Check-Out tidak boleh sebelum Check-In");

      var duplicateKey = [data.nama.toLowerCase(), data.nip.toLowerCase(), data.rusun.toLowerCase(), data.tower.toLowerCase(), data.unit.toLowerCase(), data.kamar.toLowerCase(), data.rencanaCheckIn, data.rencanaCheckOut].join("|");
      if (seen[duplicateKey]) errors.push("Duplikat dengan baris " + seen[duplicateKey]);
      seen[duplicateKey] = i + 2;

      if (errors.length) {
        failed++;
        results.push({ row: i + 2, name: label, success: false, message: errors.join("; ") });
        continue;
      }

      try {
        var saved = saveReservasiLengkap(data, []);
        if (saved && saved.success) {
          imported++;
          results.push({ row: i + 2, name: label, success: true, id: saved.id || "", status: saved.status || "", message: saved.message || "Berhasil" });
        } else {
          failed++;
          results.push({ row: i + 2, name: label, success: false, message: (saved && saved.message) || "Gagal menyimpan reservasi" });
        }
      } catch (rowError) {
        failed++;
        results.push({ row: i + 2, name: label, success: false, message: rowError.toString() });
      }
    }

    _invalidatePenghuniCache();
    _invalidateAnggotaCache_();
    _invalidateHKBundleCache();
    _logActivity_("Bulk Import Reservasi", "", "", imported + " berhasil, " + failed + " gagal dari " + rows.length + " baris.", "Bulk Import");
    return {
      success: true,
      message: "Bulk import selesai: " + imported + " berhasil, " + failed + " gagal.",
      imported: imported,
      failed: failed,
      total: rows.length,
      results: results
    };
  } catch (e) {
    return { success: false, message: "Bulk import gagal: " + e.toString(), imported: 0, failed: (rows && rows.length) || 0, results: [] };
  } finally {
    if (locked) lock.releaseLock();
  }
}


// ═══════════════════════════════════════════════════════════════
// TOKEN + QR CHECK-IN — token mentah hanya dikirim lewat email;
// Spreadsheet menyimpan hash SHA-256 agar token tidak dapat dibaca ulang.
// ═══════════════════════════════════════════════════════════════
var CHECKIN_TOKEN_SHEET = "CheckIn_Tokens";
var CHECKIN_TOKEN_HEADERS = ["Token_Hash", "ID_Reservasi", "Issued_At", "Used_At", "Email", "Sent_At", "Status"];

function _getCheckInTokenSheet_() {
  var ss = _getSS();
  var sh = ss.getSheetByName(CHECKIN_TOKEN_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CHECKIN_TOKEN_SHEET);
    sh.getRange(1, 1, 1, CHECKIN_TOKEN_HEADERS.length).setValues([CHECKIN_TOKEN_HEADERS]).setFontWeight("bold").setBackground("#d9ead3");
    sh.setFrozenRows(1);
    try { sh.hideSheet(); } catch (e) {}
  } else {
    var existing = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
    var missing = CHECKIN_TOKEN_HEADERS.filter(function(h) { return existing.indexOf(h) === -1; });
    if (missing.length) sh.getRange(1, sh.getLastColumn() + 1, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function _sha256Hex_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8)
    .map(function(b) { var n = b < 0 ? b + 256 : b; return ("0" + n.toString(16)).slice(-2); }).join("");
}

function _escapeEmailHtml_(value) {
  return String(value == null ? "" : value).replace(/[&<>"']/g, function(c) {
    return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c];
  });
}

function _createCheckInTokenRecord_(idReservasi, email) {
  var sh = _getCheckInTokenSheet_();
  var last = sh.getLastRow();
  if (last > 1) {
    var old = sh.getRange(2, 1, last - 1, 7).getValues();
    for (var i = 0; i < old.length; i++) {
      if (String(old[i][1]) === String(idReservasi) && String(old[i][6]) === "ACTIVE") {
        sh.getRange(i + 2, 7).setValue("REPLACED");
      }
    }
  }
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
  var hash = _sha256Hex_(token);
  var now = new Date();
  sh.appendRow([hash, idReservasi, now, "", email, "", "ACTIVE"]);
  return { sheet: sh, row: sh.getLastRow(), token: token, qrPayload: "RUSUNIKN:CHECKIN:" + token };
}

function _sendCheckInQrEmail_(d) {
  var safeName = _escapeEmailHtml_(d.nama || "Calon Penghuni");
  var safeId = _escapeEmailHtml_(d.idReservasi);
  var qrUrl = "https://quickchart.io/qr?size=360&margin=2&ecLevel=M&text=" + encodeURIComponent(d.qrPayload);
  var location = [d.rusun, d.tower ? "Tower " + d.tower : "", d.unit ? "Unit " + d.unit : "", d.kamar].filter(String).join(" / ");
  var html = '<div style="font-family:Arial,sans-serif;color:#334155;line-height:1.6;max-width:640px;margin:auto">' +
    '<div style="background:#0f172a;color:white;padding:20px 24px;border-radius:12px 12px 0 0"><h2 style="margin:0;font-size:20px">QR Check-In Rusun ASN IKN</h2></div>' +
    '<div style="border:1px solid #e2e8f0;border-top:0;padding:24px;border-radius:0 0 12px 12px">' +
    '<p>Yth. <b>' + safeName + '</b>,</p><p>Pengajuan reservasi Anda telah disetujui.</p>' +
    '<table style="border-collapse:collapse;width:100%;font-size:14px"><tr><td style="padding:6px;color:#64748b">ID Reservasi</td><td style="padding:6px"><b>' + safeId + '</b></td></tr>' +
    '<tr><td style="padding:6px;color:#64748b">Lokasi</td><td style="padding:6px">' + _escapeEmailHtml_(location) + '</td></tr>' +
    '<tr><td style="padding:6px;color:#64748b">Rencana Menginap</td><td style="padding:6px">' + _escapeEmailHtml_((d.checkIn || "-") + " s/d " + (d.checkOut || "-")) + '</td></tr></table>' +
    '<div style="text-align:center;margin:22px 0"><img src="' + qrUrl + '" width="280" height="280" alt="QR Check-In" style="max-width:100%;border:1px solid #e2e8f0;border-radius:12px;padding:8px"><p style="font-size:12px;color:#64748b">Tunjukkan QR ini kepada petugas saat tiba.</p></div>' +
    '<div style="background:#f8fafc;border-radius:8px;padding:12px;font-size:12px"><b>Token cadangan:</b><br><span style="word-break:break-all;font-family:monospace">' + _escapeEmailHtml_(d.token) + '</span></div>' +
    '<p style="font-size:12px;color:#ef4444"><b>Jangan membagikan QR atau token ini.</b> QR hanya dapat diproses oleh petugas yang telah login.</p></div></div>';
  MailApp.sendEmail({
    to: d.email,
    subject: "[Rusun ASN IKN] Reservasi Disetujui — QR Check-In " + d.idReservasi,
    body: "Yth. " + d.nama + ",\n\nReservasi Anda telah disetujui.\nID: " + d.idReservasi + "\nLokasi: " + location + "\nRencana: " + (d.checkIn || "-") + " s/d " + (d.checkOut || "-") + "\n\nToken Check-In: " + d.token + "\n\nTunjukkan QR pada email HTML atau token ini kepada petugas saat tiba. Jangan membagikannya.",
    htmlBody: html,
    name: "Sistem Rusun ASN IKN"
  });
}

function _extractCheckInToken_(payload) {
  var raw = String(payload || "").trim();
  if (!raw) return "";
  var prefix = "RUSUNIKN:CHECKIN:";
  if (raw.indexOf(prefix) === 0) raw = raw.slice(prefix.length);
  var queryMatch = raw.match(/[?&]token=([^&#]+)/i);
  if (queryMatch) raw = decodeURIComponent(queryMatch[1]);
  raw = raw.trim();
  return /^[a-f0-9]{64}$/i.test(raw) ? raw : "";
}

function checkInByQrToken(qrPayload, authToken) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var session = _requireSession_(authToken);
    var token = _extractCheckInToken_(qrPayload);
    if (!token) return { success: false, message: "QR atau token tidak valid." };
    locked = lock.tryLock(20000);
    if (!locked) return { success: false, message: "Sistem sedang memproses check-in lain. Silakan scan kembali." };

    var tokenSheet = _getCheckInTokenSheet_();
    var hash = _sha256Hex_(token);
    var found = tokenSheet.getRange("A:A").createTextFinder(hash).matchEntireCell(true).findNext();
    if (!found) return { success: false, message: "Token tidak terdaftar atau sudah diganti." };
    var tokenRow = found.getRow();
    var tokenData = tokenSheet.getRange(tokenRow, 1, 1, 7).getValues()[0];
    var tokenStatus = String(tokenData[6] || "");
    if (tokenStatus === "USED") return { success: false, message: "QR ini sudah pernah digunakan." };
    if (tokenStatus !== "ACTIVE") return { success: false, message: "QR ini sudah tidak aktif (" + tokenStatus + ")." };

    var idReservasi = String(tokenData[1] || "");
    var penghuni = _getSheet("Penghuni");
    var reservationCell = penghuni.getRange("A:A").createTextFinder(idReservasi).matchEntireCell(true).findNext();
    if (!reservationCell) return { success: false, message: "Data reservasi tidak ditemukan." };
    var reservationRow = reservationCell.getRow();
    var currentStatus = String(penghuni.getRange(reservationRow, 29).getValue() || "");
    var nama = String(penghuni.getRange(reservationRow, 3).getValue() || "");
    if (currentStatus === "Pending" || currentStatus === "Menunggu Verifikasi") return { success: false, message: "Pengajuan belum disetujui." };
    if (currentStatus === "Ditolak" || currentStatus === "Checked Out") return { success: false, message: "Reservasi berstatus " + currentStatus + " dan tidak dapat Check-In." };

    var now = new Date();
    var jam = Utilities.formatDate(now, RUSUN_TIMEZONE, "HH:mm");
    var tanggal = Utilities.formatDate(now, RUSUN_TIMEZONE, "yyyy-MM-dd");
    var editor = (session && (session.nama || session.username)) || "Petugas QR";

    if (currentStatus !== "Checked In") {
      var result = updateLogKeluarMasuk(idReservasi, "CHECK_IN", jam, tanggal, editor);
      if (!result || !result.success) return result || { success: false, message: "Check-In gagal." };
    }

    tokenSheet.getRange(tokenRow, 4).setValue(now);
    tokenSheet.getRange(tokenRow, 7).setValue("USED");
    _logActivity_("Check-In QR", idReservasi, nama, "Check-In otomatis melalui pemindaian QR oleh " + editor + ".", "QR Scanner");
    return { success: true, message: "Check-In berhasil untuk " + nama + ".", id: idReservasi, nama: nama, status: "Checked In", waktu: jam, tanggal: tanggal };
  } catch (e) {
    return { success: false, message: "Check-In QR gagal: " + e.message };
  } finally {
    if (locked) lock.releaseLock();
    _invalidatePenghuniCache();
    _invalidateHKBundleCache();
  }
}
