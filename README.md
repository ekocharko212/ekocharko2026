# Nusa AI — Chat & Voice Bot Pemandu IKN Nusantara

Chatbot pemandu kawasan IKN Nusantara (peta, chat, voice, avatar), siap deploy
di Vercel tanpa build step (frontend statis + Serverless Functions).

## Struktur project

| Path | Fungsi |
|---|---|
| `index.html` | Frontend (HTML+CSS+JS inline): peta, chat, voice, avatar |
| `ikn_database.json` | Knowledge base statis lokasi-lokasi penting IKN |
| `api/config.js` | Mengirim `MAPS_JS_API_KEY` ke frontend (untuk render peta) |
| `api/places.js` | Proxy aman ke Google Places API (Nearby Search) |
| `api/geocode.js` | Proxy aman ke Google Geocoding API |
| `api/weather.js` | Proxy ke API publik BMKG (prakiraan cuaca) |
| `api/log-chat.js` | Log percakapan (lihat catatan di bawah) |

Bot ini rule-based (deteksi keyword + FAQ pattern + knowledge base lokal),
bukan berbasis LLM — tidak butuh API key AI apa pun untuk berjalan.

## Deploy ke Vercel

1. Buka https://vercel.com/new dan import repo GitHub ini
   (`ekocharko212/ekocharko2026`, branch `claude/trusting-noether-h7l23p`
   atau `main` setelah di-merge).
2. Framework preset: biarkan **Other** (tidak perlu build command / output
   directory — project ini statis + serverless functions, tanpa build step).
3. Sebelum/selama deploy, isi **Environment Variables** (Project Settings →
   Environment Variables), lihat `.env.example`:
   - `MAPS_API_KEY` — key Places API + Geocoding API (server-side saja)
   - `MAPS_JS_API_KEY` — key Maps JavaScript API (dikirim ke browser)
4. Klik **Deploy**. Bot akan langsung bisa diakses di `https://<project>.vercel.app`.

**Bot tetap berjalan tanpa error meskipun kedua env var di atas belum diisi** —
fitur peta akan nonaktif dan pencarian tempat otomatis fallback ke data lokal
di `ikn_database.json`, tapi chat & FAQ tetap berfungsi penuh. Isi env var
kapan saja lalu redeploy untuk mengaktifkan peta interaktif + pencarian
tempat real-time (Places API).

### Setup Google Maps API Key (opsional, untuk peta & pencarian tempat real-time)

1. Buat/pakai project di https://console.cloud.google.com/, aktifkan billing.
2. Di **APIs & Services → Library**, enable: **Maps JavaScript API**,
   **Places API**, **Geocoding API**.
3. Buat 2 API key terpisah di **APIs & Services → Credentials**:
   - **Key A (frontend)** → isi ke env var `MAPS_JS_API_KEY`. Restrict:
     HTTP referrers = domain Vercel Anda (`https://<project>.vercel.app/*`);
     API restrictions = Maps JavaScript API.
   - **Key B (backend)** → isi ke env var `MAPS_API_KEY`. Application
     restrictions = None (dipanggil dari server, bukan browser); API
     restrictions = Places API, Geocoding API.
4. Redeploy project setelah mengisi env var (Vercel tidak auto-reload env
   var ke deployment yang sudah berjalan).

### Catatan tentang log chat (`api/log-chat.js`)

Vercel Serverless Functions bersifat stateless — `console.log` di
`api/log-chat.js` hanya muncul di **Vercel Dashboard → Deployments →
Functions → Logs**, tidak tersimpan permanen. Untuk penyimpanan permanen
(analisis pertanyaan yang paling sering ditanyakan), sambungkan endpoint ini
ke database (Vercel Postgres/KV, Google Sheets API, Airtable, dst.) sesuai
kebutuhan.

## Menjalankan lokal

```bash
npm install -g vercel   # sekali saja
vercel dev
```

`vercel dev` menjalankan frontend statis + serverless functions di
`http://localhost:3000` persis seperti environment produksi Vercel.

## Kustomisasi cepat

| Mau ubah... | Edit di... |
|---|---|
| Nama bot ("Nusa" → nama lain) | `const BOT_NAME = "Nusa";` di `index.html` |
| Warna tema | Variabel CSS `:root` di `<style>` (`--ikn-green-*`, `--ikn-sky-*`, `--ikn-gold-*`) |
| Keyword NLP tempat | `KEYWORD_MAP` di `index.html`, dan `TYPE_MAP` di `api/places.js` |
| Lokasi/data IKN | `ikn_database.json` — tambah objek baru di array `lokasi` |
| Kode wilayah BMKG | `kodeWilayah` di `api/weather.js` |

## Riwayat migrasi

Project ini awalnya didesain untuk Google Apps Script (`doGet`,
`google.script.run`, Google Sheet untuk log). Versi ini sudah diadaptasi
penuh ke Vercel: `code.gs` digantikan oleh serverless functions di folder
`api/`, dan templating `<?= mapsJsApiKey ?>` digantikan oleh fetch runtime
ke `/api/config`.
