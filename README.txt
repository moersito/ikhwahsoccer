MINI SOCCER - PWA (versi Liga)

Isi folder: index.html, config.js, manifest.webmanifest, sw.js, icons/

DEPLOY (Netlify): seret ISI folder ini (bukan zip) ke Netlify > Deploys.
Buka link HTTPS di HP lalu Install / Tambah ke Layar Utama.

SINKRONISASI SUPABASE (opsional):
  1. Jalankan supabase_setup_v2.sql di Supabase > SQL Editor (file TERPISAH, jangan di-upload).
     Kode grup & PIN dari setup lama dipakai lagi otomatis.
  2. Isi url + kunci publik (anon/publishable) di config.js, upload ulang folder.
  3. App > Lainnya > Pengaturan > Sinkronisasi: isi Kode grup (semua orang) dan
     PIN panitia (hanya panitia) lalu "Hubungkan".

Tanpa config.js terisi, app berjalan dalam mode lokal (data per HP).
Setelah mengubah file, naikkan versi CACHE di sw.js.
