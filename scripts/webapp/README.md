# Panduan Properti Script (SS_ID) untuk Apps Script

Agar kode tidak menyimpan ID Spreadsheet di repo, aplikasi kini mengambil ID dari Script Properties dengan kunci `SS_ID`.

## Cara Menyetel SS_ID

1. Buka Google Apps Script project Anda (yang memuat file `Code.gs` dan `Index.html`).
2. Klik ikon roda gigi (Project Settings) di sidebar kiri.
3. Di bagian "Script properties", klik "Add script property".
4. Isi:
   - Name: `SS_ID`
   - Value: ID Spreadsheet Anda (teks panjang di URL sheet, di antara `/d/` dan `/edit`).
     - Contoh URL: `https://docs.google.com/spreadsheets/d/1AbCDeFGhIJKLmnoPQRsTuvWxyz1234567890/edit#gid=0`
     - Maka SS_ID = `1AbCDeFGhIJKLmnoPQRsTuvWxyz1234567890`
5. Simpan.

Jika `SS_ID` belum disetel, fungsi server (mis. `loadAppData`, `saveAppData`) akan melempar error: "Script property 'SS_ID' belum disetel...".

## Konfigurasi Lain yang Digunakan Aplikasi

- Sheet `Config`:
  - Sel A2: `LogFolderId`
  - Sel B2: isi dengan ID Folder Google Drive untuk menyimpan foto (fitur upload). Anda bisa ambil dari URL folder Drive setelah `/folders/`.

## Deploy Web App

1. Apps Script → Deploy → New deployment.
2. Type: Web app.
3. Execute as: Me.
4. Who has access: Anyone with the link (atau sesuai kebijakan sekolah).
5. Deploy dan salin URL.

## Catatan

- Kode `Code.gs` menggunakan helper `getSpreadsheet()` untuk membaca `SS_ID` dari Script Properties. Pastikan kunci `SS_ID` sudah ada.
- Daftar sheet yang digunakan: `Kelas`, `Riwayat Poin`, `Eksekusi Poin`, `Guru`, `Config`.
- `Index.html` memakai jsPDF, AutoTable, XLSX, dan html2canvas dari CDN.
