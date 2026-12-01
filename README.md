# Cuti Pegawai — SMP Negeri 5 Tangerang

Aplikasi pengajuan, pencatatan, dan rekap cuti pegawai untuk beberapa divisi, dengan Google Sheet sebagai database bersama.

- `index.html` — aplikasi (dibuka lewat GitHub Pages)
- `Code.gs` — server Google Apps Script yang ditempel di Google Sheet

## Pemasangan singkat
1. Buat Google Sheet baru → Ekstensi → Apps Script → tempel isi `Code.gs` → jalankan `setup()`.
2. Terapkan → Deployment baru → Aplikasi web (Jalankan sebagai: Saya; Akses: Siapa saja) → salin URL `/exec`.
3. Tempel URL itu pada baris `const API_BAWAAN='';` di `index.html`.
4. Masuk dengan kode `ADMIN` PIN `123456`, lalu segera ganti PIN dan tambahkan divisi.

Dasar aturan: PP 11/2017 jo. PP 17/2020, Peraturan BKN 24/2017, PP 49/2018, SKB 3 Menteri libur nasional & cuti bersama 2026–2027, Keppres 42/2025.
