# Personal Finance Tracker — Gmail, Google Sheets, Apps Script & Telegram Bot

[English](README.md) | **Bahasa Indonesia**

Sistem pencatat keuangan pribadi otomatis (gratis, tanpa server berbayar) yang menghubungkan **Gmail**, **Google Apps Script**, **Google Sheets**, dan **Telegram Bot**. Dirancang khusus untuk ekosistem bank dan e-wallet Indonesia (**BCA**, **SeaBank**, **DANA**, **GoPay**, **GoPay Merchant**, **ShopeePay**, dan **Tunai**).

## Fitur Utama

- **Baca Email Transaksi Otomatis (`checkBankEmails`):** Memantau email transaksi dari BCA (`Internet Transaction Journal`), SeaBank, DANA, GoPay, dan ShopeePay setiap 1 menit. Pelacakan dilakukan per **`Message ID`** sehingga beberapa email BCA dengan subjek yang sama dalam satu thread tetap terbaca semua.
- **Anti-Duplikat Pintar:** Mencegah pencatatan ganda antara input manual dan email masuk dalam jendela 120 menit, tanpa memblokir dua email bank berbeda yang kebetulan bernominal sama.
- **Pelacakan Multi-Dompet Real-Time:** Memantau saldo 7 dompet sekaligus di Telegram (`/dompet`) dan menyinkronkan kolom `Saldo Saat Ini` di tab `Dompet` Google Sheets secara otomatis.
- **Alur Khusus GoPay Merchant → BCA:**
  - Validasi batas minimal pencairan **Rp10.000** (manual maupun otomatis jam 22.00).
  - Menggunakan status **`Menunggu Pencairan`** (saldo GoPay Merchant langsung berkurang, saldo BCA baru bertambah setelah dikonfirmasi lewat tombol **`✅ Dana Masuk BCA`** atau dicocokkan otomatis jika email kredit BCA masuk).
- **Nabung Otomatis ke SeaBank:** Pengeluaran dari dompet lain yang dikategorikan sebagai **`Nabung`** otomatis memindahkan saldo ke **SeaBank**.
- **Menu Interaktif `/start` (Cukup Ketik Nominal):** Dilengkapi state machine (`CacheService`) dan menu tombol untuk catat keluar, masuk, transfer, pencairan GPM, Paylater, hingga rekap bulanan — cukup tap menu & dompet lalu ketik nominalnya saja (misal `25k` atau `25k kopi`).
- **Sub-Tombol Tujuan di `🔄 Transfer` (2x Tap):** Saat email/pengeluaran masuk ternyata transfer ke dompet sendiri, Tap 1 (`🔄 Transfer`) memunculkan pilihan dompet tujuan (selain dompet asal) dan Tap 2 langsung memindahkan saldo kedua dompet secara rapi beserta detail sisa saldo keduanya tanpa dihitung sebagai pengeluaran.
- **Tab `Paylater` & Pengingat Otomatis (H-3, H-1, H-0):** Mendukung 2 tipe tagihan — **`🔁 Rutin`** (langganan bulanan/auto-potong, otomatis reset ke `Belum` tiap tanggal 1) dan **`1️⃣ Sekali`** (tagihan bulan ini saja, otomatis dibersihkan saat ganti bulan setelah Lunas), termasuk opsi `SPayLater (Auto)` agar langganan yang masuk ke SPayLater tidak memotong saldo bank dua kali. Kelola langsung dari Telegram (`/paylater` — tambah, ubah/tambah nominal dengan `+50k`/`-20k`/`300k`, hapus, dan tandai lunas — atau input cepat `paylater Spotify 55k 19 spaylater rutin`).
- **Rekap Penutupan Bulan Otomatis (Tiap Tanggal 1):** Mengirim ringkasan bulan sebelumnya secara otomatis: total masuk vs keluar, selisih bersih, total ditabung ke SeaBank, Top 3 kategori pengeluaran terbesar, serta perbandingan hemat/boros (%) dibanding bulan sebelumnya.
- **Kategori Baru `📦 Lainnya`:** Menampung pengeluaran acak di luar kategori rutin.
- **Tab Bulanan & Dashboard Budget Dinamis:** Transaksi otomatis dicatat ke tab `Transaksi <Bulan> <Tahun>` (misalnya `Transaksi Des 2026`, `Transaksi Jan 2027`). Tab `Budget` memakai rumus `INDIRECT` + `CHOOSE` sehingga selalu membaca bulan aktif tanpa edit rumus tiap ganti bulan.
- **Rekap Budget Harian:** Bot mengirim ringkasan sisa anggaran per kategori setiap malam (23.00–00.00) dengan indikator status warna.

## Alur Kerja Sistem

```mermaid
flowchart LR
    A["Email Bank / E-Wallet"] -->|"Auto-Forward (opsional)"| B["Gmail Utama"]
    B -->|"Trigger 1 menit"| C["Google Apps Script"]
    D["Telegram Bot"] <-->|"Webhook (200 OK)"| C
    C <--> E["Google Sheets (Transaksi, Budget, Dompet, Paylater)"]
```

## Perintah Telegram

| Perintah / Format | Fungsi | Contoh |
| :--- | :--- | :--- |
| `/start` / `/menu` | Buka menu interaktif utama (cukup tap tombol & ketik nominal) | `/start` |
| `/keluar` | Alur tombol catat pengeluaran (pilih dompet → ketik nominal) | `/keluar` |
| `/masuk` | Alur tombol catat pemasukan (pilih dompet → ketik nominal) | `/masuk` |
| `/transfer` | Alur tombol transfer antar-dompet (asal → tujuan → nominal) | `/transfer` |
| `/cair` | Alur tombol cairkan GoPay Merchant → BCA | `/cair` |
| `/paylater` | Lihat, tambah, ubah/tambah nominal (`+50k`), hapus, dan tandai lunas tagihan Paylater | `/paylater` |
| `paylater <platform> <nominal> <tgl> [dompet/spaylater] [rutin\|sekali]` | Input cepat tagihan Paylater | `paylater Spotify 55k 19 spaylater rutin`, `paylater SPayLater 123k 25 bca sekali` |
| `/rekap` | Lihat rekap penutupan bulan sebelumnya kapan saja | `/rekap` |
| `/batal` | Batalkan sesi input yang sedang berjalan | `/batal` |
| `<judul> <nominal> [dompet]` | Catat pengeluaran `Pending` + tombol kategori | `makan 20k`, `kuota 50k gopay` |
| `masuk <nominal> [dompet]` | Catat pemasukan (urutan nominal & dompet bebas) | `masuk 100k bca`, `masuk gpm 50k` |
| `pindah <nominal> <dari> <ke> [catatan]` | Catat transfer antar-dompet (tidak masuk pengeluaran) | `pindah 500k bca seabank` |
| `cair <nominal>` / `cair semua` | Ajukan pencairan GoPay Merchant → BCA (`Menunggu Pencairan`) | `cair 50k`, `cair semua` |
| `/dompet` | Lihat saldo tiap dompet, dana menunggu pencairan, dan total | `/dompet` |
| `/set <dompet> <nominal>` | Kalibrasi `Saldo Awal` agar saldo bot sama dengan saldo asli | `/set bca 76k`, `/set gpm 50k` |
| `/saldo` | Ringkasan bulan berjalan, proyeksi uang harian, dan pengeluaran per dompet | `/saldo` |
| `/budget` | Lihat sisa budget tiap kategori bulan ini | `/budget` |
| *Reply pesan transaksi* | Ubah judul transaksi di Sheets dan Telegram sekaligus | Balas pesan bot dengan judul baru |

## Panduan Instalasi

### 1. Siapkan Bot Telegram
1. Buat bot baru lewat `@BotFather` di Telegram dan simpan **Bot Token**.
2. Dapatkan **Chat ID** akun Telegram kamu (misalnya melalui `@userinfobot`).

### 2. Pasang Google Sheets & Apps Script
1. Buat Google Spreadsheet baru (pastikan locale Indonesia di **File → Setelan → Lokal: Indonesia**).
2. Buka **Ekstensi → Apps Script**, lalu tempel kode `code.gs` dan simpan (**Ctrl+S**).
3. Buka **Setelan Project** (ikon gerigi di sidebar kiri) → **Properti skrip**, lalu tambahkan 4 properti berikut:

| Properti | Nilai |
| :--- | :--- |
| `BOT_TOKEN` | Token bot dari `@BotFather` |
| `CHAT_ID` | Chat ID Telegram kamu |
| `SECRET_TOKEN` | String acak rahasia (untuk endpoint opsional) |
| `WEB_APP_URL` | URL Web App hasil deployment (diisi setelah langkah 3) |

### 3. Deploy Web App & Hubungkan Webhook
1. Jalankan fungsi **`setupSheets`** satu kali dari editor Apps Script untuk membuat/memperbarui tab `Transaksi <Bulan> <Tahun>`, `Budget`, `Dompet`, dan `Paylater`.
2. Klik **Terapkan → Deployment baru → Aplikasi web**:
   - **Jalankan sebagai:** Saya (*Me*)
   - **Yang memiliki akses:** Siapa saja (*Anyone*)
3. Salin **URL Aplikasi web**, simpan ke Properti Skrip **`WEB_APP_URL`**.
4. Jalankan fungsi **`setWebhook`** satu kali dari editor (otomatis mendaftarkan webhook dan daftar command menu Telegram via `setBotCommands`).

> **Catatan saat upgrade dari versi sebelumnya:** Jalankan **`setupPaylaterSheet`**, **`updateBudgetCategories`**, **`setupBudgetDashboard`**, dan **`setBotCommands`** (atau cukup jalankan `setupSheets` + `setBotCommands`) lalu perbarui deployment lewat **Terapkan → Kelola deployment → Edit (ikon pensil) → Versi baru → Terapkan** agar URL webhook tidak berubah.

### 4. Pasang 5 Pemicu Otomatis (Triggers)
Buka menu **Pemicu** (ikon jam di sidebar kiri) → **+ Tambahkan pemicu** untuk kelima fungsi berikut:

| Fungsi | Sumber Acara | Jadwal | Kegunaan |
| :--- | :--- | :--- | :--- |
| `checkBankEmails` | Dipicu oleh waktu | Timer menit → **Setiap menit** | Membaca email bank/e-wallet baru |
| `checkPaylaterReminders` | Dipicu oleh waktu | Timer harian → **08.00–09.00** | Mengirim pengingat tagihan Paylater (H-3, H-1, H-0) & reset otomatis tiap tgl 1 |
| `autoSettleGoPayMerchant` | Dipicu oleh waktu | Timer harian → **22.00–23.00** | Mengajukan pencairan sisa saldo GPM ≥ Rp10.000 |
| `sendDailyBudgetSummary` | Dipicu oleh waktu | Timer harian → **23.00–00.00** | Mengirim rekap sisa budget harian ke Telegram |
| `sendMonthlyClosingRecap` | Dipicu oleh waktu | Timer bulanan → **Tanggal 1, 08.00–09.00** | Mengirim rekap penutupan bulan sebelumnya |

### 5. (Opsional) Auto-Forward Gmail jika Email Bank di Akun Berbeda
Jika email transaksi bank masuk ke akun Gmail lain (bukan akun tempat Apps Script berjalan):
1. Di Gmail penerima email bank, buka **Settings → Forwarding and POP/IMAP → Add a forwarding address** dan verifikasi alamat Gmail Apps Script kamu (biarkan opsi utama tetap di *Disable forwarding*).
2. Buka tab **Filters and Blocked Addresses → Create a new filter**, isi kolom **`From`** dengan:
   ```text
   bca.co.id OR seabank.co.id OR dana.id OR gopay.co.id OR shopee.co.id
   ```
3. Klik **Create filter** → centang **Forward it to** alamat Gmail Apps Script → **Create filter**.

## Kustomisasi

Seluruh konfigurasi berada di bagian atas `code.gs`:
- **`CONFIG`:** Ubah `DAILY_ALLOWANCE`, `DUPLICATE_WINDOW_MINUTES`, `GOPAY_MERCHANT_MIN_SETTLE`, atau `TIMEZONE`.
- **`CATEGORIES`:** Tambah/ubah kategori dan contoh nominal budget bulanan default (setelah diubah, jalankan ulang `updateBudgetCategories` dan `setupBudgetDashboard`).
- **`WALLETS`:** Tambah/ubah daftar dompet (setelah diubah, jalankan ulang `setupWalletSheet`; saldo awal dompet lama tetap dipertahankan).

## Catatan Teknis & Keamanan

- **Pemisah rumus locale Indonesia:** Fungsi `setupBudgetDashboard()` menggunakan titik koma (`;`) agar kompatibel dengan spreadsheet ber-locale Indonesia (`id_ID`). Jika spreadsheet kamu menggunakan locale Inggris (`en_US`), ubah `const sep = ';'` menjadi `const sep = ','`.
- **Respons Webhook `200 OK`:** Handler Telegram mengembalikan `HtmlService.createHtmlOutput('OK')` (bukan `ContentService`) untuk menghindari redirect `302` yang dapat memicu pengiriman ulang dari server Telegram, dilengkapi deduplikasi `update_id` melalui `CacheService`.
- **Privasi:** Tidak ada kredensial, email pribadi, atau ID spreadsheet yang ditulis langsung di dalam kode. Pastikan tidak menyertakan screenshot berisi informasi rekening atau saldo asli saat memublikasikan repositori.
