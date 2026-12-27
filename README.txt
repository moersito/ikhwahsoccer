IKHWAHSOCCER - PWA dan APK Android, database Google Sheet

1. DATABASE (sekali saja)
   a. Buat Google Sheet baru > Extensions > Apps Script. Tempel isi apps-script/Kode.gs.
   b. Pilih fungsi setup > Run > beri izin. Kode undangan muncul di log.
   c. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
   d. Tempel URL yang berakhiran /exec ke "api" di config.js.
   e. Daftar lewat aplikasi, lalu ubah kolom role Anda di tab Users menjadi: admin
   Jangan bagikan Sheet ini ke anggota. Jangan hapus PEPPER di Script Properties.
   Setelah mengubah Kode.gs: Deploy > Manage deployments > Edit > New version.

2. APK
   Setiap push ke GitHub membuat APK otomatis: tab Actions > Build APK > Artifacts.
   Isi dulu Settings > Secrets and variables > Actions:
     KEYSTORE_BASE64 dan KEYSTORE_PASSWORD
   Tanpa keduanya, APK tetap jadi tetapi tidak bisa ditimpa versi berikutnya.

3. MEMINDAHKAN DATA LAMA
   App lama > Lainnya > Pengaturan > Ekspor. Di app baru, masuk sebagai admin >
   Pengaturan > Impor > Unggah liga lokal ke server.

4. WEB (opsional)
   Upload index.html, config.js, manifest.webmanifest, sw.js, icons/ ke Netlify.
   Setelah mengubah file, naikkan versi CACHE di sw.js.
