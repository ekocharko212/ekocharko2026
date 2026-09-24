# ekocharko2026

Modul kontrol akses (role & Paket Pekerjaan) untuk aplikasi Google Apps Script
O&M Rusun OIKN.

## Yang dibangun

Pada saat pengerjaan ini dimulai, repo hanya berisi README kosong — tidak ada
source Apps Script yang bisa diperluas, dan sesi ini tidak memiliki akses API
ke proyek live di `script.google.com` (Drive API menolak project ID tersebut
sebagai "not found"; tidak ada koneksi Apps Script API di sesi ini). Karena
itu isi `src/` adalah modul baru yang mandiri (self-contained), dirancang
untuk **digabungkan** ke proyek live Anda — bukan patch atas kode yang sudah
ada di sana. [PERLU KONFIRMASI: nama sheet/kolom di bawah ini cocok dengan
struktur spreadsheet yang sudah dipakai proyek live, atau perlu disesuaikan.]

## Model otorisasi

Tiga role:

| Role | Cakupan akses |
|---|---|
| `Superadmin` | Seluruh Paket Pekerjaan |
| `Admin MKI` | Seluruh Paket Pekerjaan (setara Superadmin untuk keperluan visibilitas) |
| `User` | Hanya Paket Pekerjaan yang ditugaskan saat pembuatan akun |

Validasi akses dilakukan **di server** (`Code.gs` → `Auth.gs`), bukan hanya
menyembunyikan menu di UI — `doGet` memanggil `requirePaketAccess(paketId)`
sebelum data halaman `?page=paket&id=...` dirender, sehingga user yang
mengetik/menebak ID paket lain tetap ditolak.

## Skema spreadsheet

**Sheet `Users`** (baris 1 = header):

| Email | Nama | Role | PaketPekerjaan | Status |
|---|---|---|---|---|
| ali@oikn.go.id | Ali | User | PP-001, PP-002 | Aktif |
| cakra@oikn.go.id | Cakra Nagara | Admin MKI | | Aktif |

- `PaketPekerjaan`: daftar ID paket dipisah koma. Kosong untuk
  `Superadmin`/`Admin MKI`.
- `Status`: `Aktif` / `Nonaktif`. User nonaktif diperlakukan seperti tidak
  terdaftar.

**Sheet `PaketPekerjaan`** (master, dipakai untuk `Superadmin`/`Admin MKI`
melihat daftar lengkap):

| ID Paket | ... |
|---|---|

## File

- `appsscript.json` — manifest. `webapp.executeAs` diset `USER_ACCESSING`
  (wajib, agar `Session.getActiveUser()` mengembalikan akun yang mengakses,
  bukan akun pemilik script) dan `webapp.access` diset `DOMAIN` (wajib untuk
  domain OIKN — `getActiveUser().getEmail()` hanya terisi bila pengakses
  berada di domain Google Workspace yang sama). [PERLU KONFIRMASI: apakah
  proyek live sudah pakai konfigurasi ini; jika access-nya `ANYONE`,
  identifikasi email pengguna perlu diganti mekanisme lain, mis. login
  form terpisah.]
- `Constants.gs` — nama sheet & daftar role.
- `UserService.gs` — `getUserByEmail`, `createUser`, `updateUserPaket`,
  `listUsers` (tiga terakhir dibatasi untuk `Superadmin`/`Admin MKI`).
- `Auth.gs` — `getCurrentUser`, `isFullAccess`, `canAccessPaket`,
  `requirePaketAccess`, `getAccessiblePaketIds`.
- `Code.gs` — router `doGet`, memanggil guard di atas sebelum render.
- `Dashboard.html`, `PaketPekerjaan.html`, `AccessDenied.html` — halaman
  contoh; `PaketPekerjaan.html` punya placeholder untuk konten yang sudah
  ada di proyek live.

## Integrasi ke proyek live

1. Salin isi `src/*.gs` dan `src/*.html` ke proyek di
   `script.google.com/u/0/home/projects/1ix6m1_7J6yNrJefZbzAWvdUebZkA0-a8DG6TsLQbPT5n0hpjCw6dFmzG/edit`
   (atau gunakan `clasp push` jika proyek tersebut sudah dihubungkan dengan
   clasp).
2. Sesuaikan nama sheet/kolom di `Constants.gs` dan `UserService.gs` dengan
   struktur spreadsheet yang sudah dipakai, bila berbeda dari skema di atas.
3. Ganti isi placeholder di `PaketPekerjaan.html` dengan konten halaman
   Paket Pekerjaan yang sudah ada — akses ke `paketId` sudah tervalidasi
   sebelum template ini dievaluasi.
4. Jika `doGet` proyek live sudah punya routing sendiri, pindahkan pemanggilan
   `requirePaketAccess(paketId)` ke awal setiap handler halaman yang
   menampilkan data satu Paket Pekerjaan, alih-alih mengganti seluruh
   `Code.gs`.
5. Uji dengan akun role `User` (harus tertolak saat mengakses ID paket lain)
   dan akun `Superadmin`/`Admin MKI` (harus bisa mengakses seluruh paket).
