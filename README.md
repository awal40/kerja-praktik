# Sistem Informasi Kepegawaian dan Pengelolaan Cuti

Source code ini berisi aplikasi web internal untuk pengelolaan data pegawai dan pengajuan cuti berbasis Google Apps Script.

Teknologi utama:

- Google Apps Script
- HTMLService
- Google Sheets
- Google Drive
- Google Docs template
- MailApp
- Bootstrap, DataTables, SweetAlert2, dan SheetJS

## Struktur File

| File | Keterangan |
|---|---|
| `Main.gs` | Entry point web app dan helper include template HTML. |
| `00_Config.gs` | Konfigurasi umum dan schema header sheet. |
| `01_Setup.gs` | Setup spreadsheet, sheet, schema, trigger, dan akun admin awal. |
| `02_Auth.gs` | Login, logout, session, dan hash password. |
| `03_Users.gs` | Manajemen user, profil, ubah password, dan reset password. |
| `04_Pegawai.gs` | Manajemen data pegawai dan import data pegawai. |
| `05_Cuti.gs` | Pengajuan cuti, validasi durasi/saldo, approval, dan status cuti. |
| `06_Pdf.gs` | Pembuatan PDF formulir cuti dan QR verification. |
| `07_DashboardNotif.gs` | Dashboard dan notifikasi aplikasi. |
| `08_EmailQueue.gs` | Antrean dan pengiriman email notifikasi. |
| `99_Utils.gs` | Helper umum untuk spreadsheet, cache, tanggal, dan format data. |
| `index.html` | Shell utama frontend. |
| `partial-*.html` | Komponen halaman, modal, login, dan navigasi. |
| `scripts-app.html` | Logika frontend. |
| `styles.html` | Styling frontend. |
| `appsscript.json` | Manifest Apps Script. |

## Konfigurasi Script Properties

Jangan menulis ID spreadsheet, ID folder Drive, ID template dokumen, secret, atau password default langsung di source code. Isi melalui **Project Settings > Script Properties** di Apps Script.

Property yang didukung:

| Property | Keterangan |
|---|---|
| `SPREADSHEET_ID` | ID Google Sheets utama. Jika kosong, setup dapat membuat spreadsheet baru. |
| `TEMPLATE_CUTI_ID` | ID Google Docs template formulir cuti. Opsional, sistem punya fallback HTML PDF. |
| `FOLDER_PDF_ID` | ID folder Google Drive untuk menyimpan PDF cuti. |
| `VERIFY_BASE_URL` | URL web app `/exec` untuk QR verification. |
| `QR_SIGNING_SECRET` | Secret tanda tangan QR. Jika kosong, sistem membuat secret baru otomatis. |
| `PASSWORD_HASH_SALT` | Salt hash password. Wajib diganti untuk deployment produksi. |
| `DEFAULT_ADMIN_USERNAME` | Username admin awal. Default: `ADMIN`. |
| `DEFAULT_ADMIN_NAME` | Nama admin awal. Default: `Administrator`. |
| `DEFAULT_ADMIN_EMAIL` | Email admin awal. Opsional. |
| `DEFAULT_ADMIN_PASSWORD` | Password admin awal. Jika kosong, setup membuat password sementara dan menampilkannya di log. |
| `DEFAULT_USER_PASSWORD` | Password default untuk user baru dan reset password. |

## Setup Singkat

1. Buat project Google Apps Script.
2. Upload file `.gs`, `.html`, dan `appsscript.json`.
3. Isi Script Properties yang dibutuhkan.
4. Jalankan fungsi `setupSpreadsheet()` dari editor Apps Script.
5. Deploy sebagai Web app.
6. Isi `VERIFY_BASE_URL` dengan URL deployment `/exec` jika fitur QR verification digunakan.

## Catatan Keamanan

- File `.clasp.json` tidak disertakan karena berisi `scriptId` project Apps Script.
- Repository ini tidak menyertakan data pegawai asli, dokumen laporan, file PDF, atau dokumen internal.
- Data demo pada frontend memakai identitas fiktif.
- Untuk penggunaan produksi, set `PASSWORD_HASH_SALT`, `DEFAULT_ADMIN_PASSWORD`, dan `DEFAULT_USER_PASSWORD` melalui Script Properties.
- Deployment web app dapat diakses anonymous agar halaman login internal dapat dibuka. Karena itu, seluruh fungsi backend tetap wajib memvalidasi session dan role.

## Lisensi

Sesuaikan lisensi sebelum repository dipublikasikan.
