/**
 * Backend IkhwahSoccer: Google Sheet + Apps Script.
 * Pasang lewat Google Sheet > Extensions > Apps Script, lalu jalankan setup() sekali.
 *
 * Semua permintaan memakai POST berisi JSON: { aksi, token, ...data }
 *
 * Tab Liga menyimpan data lengkap (JSON) dan dipakai aplikasi, jangan diedit manual.
 * Tab "Rekap ..." dibuat ulang otomatis setiap ada perubahan.
 */

const JML_POTONG = 8;       // satu sel Sheet maksimal 50.000 karakter, jadi JSON dipotong
const PANJANG_POTONG = 45000;
const TAB = {
  Users: ['username', 'nama', 'role', 'salt', 'hash', 'dibuat'],
  Sesi: ['token_hash', 'username', 'kedaluwarsa'],
  Liga: ['id', 'nama', 'tanggal', 'mulai', 'selesai', 'tempat', 'jml_match', 'jml_tim', 'durasi', 'versi']
    .concat(Array.from({ length: JML_POTONG }, (_, i) => 'data' + (i + 1))),
  Pemain: ['id', 'nama', 'nomor', 'posisi', 'diubah'],
  'Rekap Klasemen': ['liga', 'tanggal', 'posisi', 'tim', 'main', 'menang', 'seri', 'kalah', 'gol', 'kebobolan', 'selisih', 'poin'],
  'Rekap Hasil': ['liga', 'tanggal', 'match', 'tim_a', 'skor_a', 'skor_b', 'tim_b', 'status'],
  'Rekap Gol': ['liga', 'tanggal', 'match', 'menit', 'tim', 'pencetak', 'assist', 'bunuh_diri'],
  'Rekap Pemain': ['nama', 'nomor', 'posisi', 'liga', 'main', 'gol', 'assist', 'kartu_kuning', 'kartu_merah'],
};
const ITERASI = 20000;      // jangan diubah setelah ada pengguna
const SESI_HARI = 90;
const MAKS_GAGAL = 5;       // login salah sebelum dikunci 15 menit

// ---------- Pemasangan ----------

/** Jalankan sekali dari editor. Aman dijalankan ulang: data dan kunci lama tidak ditimpa. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TAB).forEach(nama => {
    if (!ss.getSheetByName(nama)) buatTab_(ss, nama);
  });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PEPPER')) p.setProperty('PEPPER', acak_() + acak_());
  if (!p.getProperty('KODE_UNDANGAN')) p.setProperty('KODE_UNDANGAN', acak_().slice(0, 8));
  console.log('Selesai. Kode undangan: ' + p.getProperty('KODE_UNDANGAN'));
}

function buatTab_(ss, nama) {
  const s = ss.insertSheet(nama);
  // Format teks supaya id, jam, dan hash tidak diubah jadi angka/tanggal
  if (nama.indexOf('Rekap') !== 0) s.getRange(1, 1, s.getMaxRows(), TAB[nama].length).setNumberFormat('@');
  s.getRange(1, 1, 1, TAB[nama].length).setValues([TAB[nama]]).setFontWeight('bold');
  s.setFrozenRows(1);
  if (nama === 'Pemain') isiPemainAwal_();
  return s;
}

/** Versi sebelumnya menitipkan daftar pemain di dalam data liga; pindahkan ke tab Pemain. */
function isiPemainAwal_() {
  if (!SpreadsheetApp.getActive().getSheetByName('Liga')) return;
  const ada = {};
  baca_('Liga').forEach(r => (dataLiga_(r)._masterPlayers || []).forEach(p => {
    const k = String(p && p.name || '').trim().toLowerCase();
    if (!k || ada[k]) return;
    ada[k] = true;
    tambah_('Pemain', barisPemain_(p));
  }));
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Liga')
    .addItem('Reset password pengguna', 'menuResetPassword')
    .addItem('Buat ulang rekap', 'menuRekap')
    .addToUi();
}

function menuRekap() { kunci_(tulisRekap_); }

function menuResetPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Reset password', 'Username:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const username = r.getResponseText().trim().toLowerCase();
  const baru = acak_().slice(0, 10);
  const ok = kunci_(() => {
    const u = cariUser_(username);
    if (!u) return false;
    simpanPassword_(u, baru);
    return true;
  });
  ui.alert(ok ? 'Password sementara: ' + baru : 'Username tidak ditemukan.');
}

// ---------- Pintu masuk API ----------

const AKSI = {
  daftar: { publik: true, fn: daftar_ },
  masuk: { publik: true, fn: masuk_ },
  keluar: { fn: keluar_ },
  gantiPassword: { fn: gantiPassword_ },
  ambilLiga: { fn: ambilLiga_ },
  simpanLiga: { admin: true, fn: simpanLiga_ },
  simpanPemain: { admin: true, fn: simpanPemain_ },
  hapusPemain: { admin: true, fn: hapusPemain_ },
  hapusLiga: { admin: true, fn: hapusLiga_ },
};

function doGet() { return json_({ ok: true, pesan: 'API IkhwahSoccer aktif' }); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const a = Object.prototype.hasOwnProperty.call(AKSI, d.aksi) ? AKSI[d.aksi] : null;
    if (!a) gagal_('Aksi tidak dikenal');
    let user = null;
    if (!a.publik) {
      user = userDariToken_(d.token);
      if (!user) return json_({ ok: false, kode: 'LOGIN', pesan: 'Silakan masuk lagi' });
      if (a.admin && user.role !== 'admin') return json_({ ok: false, kode: 'AKSES', pesan: 'Khusus panitia' });
    }
    return json_({ ok: true, hasil: a.fn(d, user) });
  } catch (err) {
    if (err.publik) return json_({ ok: false, pesan: err.message });
    console.error(err.stack || err);
    return json_({ ok: false, pesan: 'Terjadi kesalahan di server' });
  }
}

// ---------- Akun ----------

function daftar_(d) {
  const kode = PropertiesService.getScriptProperties().getProperty('KODE_UNDANGAN');
  if (!kode || String(d.kode || '').trim() !== kode) gagal_('Kode undangan salah');
  const username = String(d.username || '').trim().toLowerCase();
  if (!/^[a-z0-9_]{3,20}$/.test(username)) gagal_('Username 3-20 karakter: huruf, angka, atau _');
  const nama = teks_(d.nama, 'Nama', 40);
  const password = cekPassword_(d.password);
  const salt = acak_();
  const hash = hash_(password, salt);
  kunci_(() => {
    if (cariUser_(username)) gagal_('Username sudah dipakai');
    // Role selalu penonton; admin hanya diangkat manual lewat Sheet
    tambah_('Users', { username, nama, role: 'penonton', salt, hash, dibuat: new Date().toISOString() });
  });
  return buatSesi_({ username, nama, role: 'penonton' });
}

function masuk_(d) {
  const username = String(d.username || '').trim().toLowerCase().slice(0, 20);
  const password = String(d.password || '').slice(0, 100);
  const cache = CacheService.getScriptCache();
  const k = 'gagal_' + username;
  const n = Number(cache.get(k) || 0);
  if (n >= MAKS_GAGAL) gagal_('Terlalu banyak percobaan. Coba lagi 15 menit lagi');
  const u = cariUser_(username);
  // Tetap menghitung hash bila user tidak ada, agar waktu responsnya serupa
  const h = hash_(password, u ? u.salt : 'kosong');
  if (!u || !sama_(h, u.hash)) {
    cache.put(k, String(n + 1), 900);
    gagal_('Username atau password salah');
  }
  cache.remove(k);
  return buatSesi_(u);
}

function keluar_(d) {
  const th = hashToken_(d.token);
  kunci_(() => hapusBaris_('Sesi', s => s.token_hash === th));
  return true;
}

function gantiPassword_(d, user) {
  if (!sama_(hash_(String(d.lama || '').slice(0, 100), user.salt), user.hash)) gagal_('Password lama salah');
  const baru = cekPassword_(d.baru);
  kunci_(() => simpanPassword_(cariUser_(user.username), baru));
  return buatSesi_(user);
}

/** Menyimpan password baru dan mengeluarkan pengguna dari semua perangkat. */
function simpanPassword_(u, password) {
  const salt = acak_();
  ubah_('Users', u._baris, Object.assign({}, u, { salt, hash: hash_(password, salt) }));
  hapusBaris_('Sesi', s => s.username === u.username);
}

function buatSesi_(u) {
  const token = acak_() + acak_();
  const kini = Date.now();
  kunci_(() => {
    hapusBaris_('Sesi', s => Date.parse(s.kedaluwarsa) < kini);
    tambah_('Sesi', {
      token_hash: hashToken_(token),
      username: u.username,
      kedaluwarsa: new Date(kini + SESI_HARI * 864e5).toISOString(),
    });
  });
  return { token, username: u.username, nama: u.nama, role: u.role };
}

function userDariToken_(token) {
  if (!token) return null;
  const th = hashToken_(token);
  const s = baca_('Sesi').find(x => x.token_hash === th);
  if (!s || Date.parse(s.kedaluwarsa) < Date.now()) return null;
  return cariUser_(s.username);
}

function cariUser_(username) {
  return username ? baca_('Users').find(u => u.username === username) || null : null;
}

// ---------- Data liga ----------

/** Mengirim semua liga; isi data hanya disertakan bila versinya beda dari milik aplikasi. */
function ambilLiga_(d, user) {
  // Tab baru dibuat di dalam kunci supaya tidak terbentuk dua kali
  if (!SpreadsheetApp.getActive().getSheetByName('Pemain')) kunci_(tulisRekap_);
  const punya = d.punya || {};
  const liga = baca_('Liga').map(r => {
    const o = {
      id: r.id, name: r.nama, date: r.tanggal, start: r.mulai, end: r.selesai, venue: r.tempat,
      nMatches: Number(r.jml_match), nTeams: Number(r.jml_tim), dur: Number(r.durasi), upd: r.versi,
    };
    if (String(punya[r.id] || '') !== r.versi) o.data = dataLiga_(r);
    return o;
  });
  const pemain = baca_('Pemain').map(r => ({
    id: r.id, name: r.nama, num: r.nomor, positions: r.posisi.split(',').map(x => x.trim()).filter(String),
  }));
  return { role: user.role, nama: user.nama, liga, pemain };
}

function simpanLiga_(d) {
  const x = d.liga || {};
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(String(x.id || ''))) gagal_('ID liga tidak valid');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(x.date))) gagal_('Tanggal tidak valid');
  if (!x.data || !Array.isArray(x.data.teams) || !Array.isArray(x.data.matches)) gagal_('Data liga tidak valid');
  const json = JSON.stringify(x.data);
  if (json.length > JML_POTONG * PANJANG_POTONG) gagal_('Data liga terlalu besar');
  const pendek = v => String(v === undefined || v === null ? '' : v).trim().slice(0, 100);
  return kunci_(() => {
    const lama = baca_('Liga').find(r => r.id === x.id);
    const versi = String(Math.max(Date.now(), lama ? Number(lama.versi) + 1 : 0));
    const r = {
      id: x.id, nama: pendek(x.name), tanggal: x.date, mulai: pendek(x.start), selesai: pendek(x.end),
      tempat: pendek(x.venue), jml_match: Number(x.nMatches) || 0, jml_tim: Number(x.nTeams) || 0,
      durasi: Number(x.dur) || 10, versi,
    };
    // Awalan ~ mencegah potongan JSON terbaca sebagai rumus
    for (let i = 0; i < JML_POTONG; i++) {
      const p = json.slice(i * PANJANG_POTONG, (i + 1) * PANJANG_POTONG);
      r['data' + (i + 1)] = p ? '~' + p : '';
    }
    if (lama) ubah_('Liga', lama._baris, r); else tambah_('Liga', r);
    tulisRekap_();
    return { upd: versi };
  });
}

function hapusLiga_(d) {
  kunci_(() => { if (hapusBaris_('Liga', r => r.id === String(d.id))) tulisRekap_(); });
  return true;
}

function barisPemain_(p) {
  const id = String(p.id || ''), nama = String(p.name || '').trim();
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(id)) gagal_('ID pemain tidak valid');
  if (!nama || nama.length > 60) gagal_('Nama pemain wajib diisi, maksimal 60 karakter');
  const posisi = (Array.isArray(p.positions) ? p.positions : []).filter(x => /^[A-Z]{2,3}$/.test(x)).join(',');
  return { id, nama, nomor: String(p.num === undefined || p.num === null ? '' : p.num).slice(0, 5), posisi, diubah: new Date().toISOString() };
}

/** Menerima beberapa pemain sekaligus. Nama yang sudah dipakai pemain lain dilewati. */
function simpanPemain_(d) {
  if (!Array.isArray(d.pemain) || d.pemain.length > 50) gagal_('Data pemain tidak valid');
  const baru = d.pemain.map(barisPemain_);
  return kunci_(() => {
    const ada = baca_('Pemain'), lewat = [];
    baru.forEach(p => {
      if (ada.some(x => x.id !== p.id && x.nama.toLowerCase() === p.nama.toLowerCase())) { lewat.push(p.nama); return; }
      const lama = ada.find(x => x.id === p.id);
      if (lama) { ubah_('Pemain', lama._baris, p); Object.assign(lama, p); } else { tambah_('Pemain', p); ada.push(p); }
    });
    tulisRekapPemain_();
    return { lewat };
  });
}

function hapusPemain_(d) {
  const id = String(d.id || '');
  kunci_(() => { if (hapusBaris_('Pemain', r => r.id === id)) tulisRekapPemain_(); });
  return true;
}

/** Statistik dihitung dari nama, sama seperti halaman Statistik di aplikasi. */
function tulisRekapPemain_() {
  const s = {};
  const ambil = nama => {
    const n = String(nama || '').trim(), k = n.toLowerCase();
    if (!s[k]) s[k] = { nama: n, nomor: '', posisi: '', liga: 0, main: 0, gol: 0, assist: 0, kartu_kuning: 0, kartu_merah: 0 };
    return s[k];
  };
  baca_('Pemain').forEach(p => { const x = ambil(p.nama); x.nomor = p.nomor; x.posisi = p.posisi; });
  baca_('Liga').forEach(r => {
    const data = dataLiga_(r), tim = {}, ikut = {};
    data.teams.forEach(t => { tim[t.id] = t.players || []; });
    data.matches.forEach(m => {
      if (!(m.st || m.done)) return;
      [m.a, m.b].forEach(t => (tim[t] || []).forEach(p => {
        const x = ambil(p.n);
        x.main++;
        ikut[x.nama.toLowerCase()] = x;
      }));
      (m.goals || []).forEach(g => {
        if (g.p && !g.og) ambil(g.p).gol++;
        if (g.a) ambil(g.a).assist++;
      });
      (m.cards || []).forEach(c => { if (c.p) ambil(c.p)[c.c === 'y' ? 'kartu_kuning' : 'kartu_merah']++; });
    });
    Object.keys(ikut).forEach(k => { ikut[k].liga++; });
  });
  tulisTab_('Rekap Pemain', Object.keys(s).map(k => s[k])
    .sort((a, b) => b.gol - a.gol || b.assist - a.assist || b.main - a.main || a.nama.localeCompare(b.nama)));
}

function dataLiga_(r) {
  let s = '';
  for (let i = 1; i <= JML_POTONG; i++) s += r['data' + i].slice(1);
  return JSON.parse(s);
}

/** Aturan klasemen sama dengan aplikasi: poin, selisih gol, jumlah gol, nama. */
function klasemen_(data) {
  const k = {};
  data.teams.forEach(t => { k[t.id] = { tim: t.name, main: 0, menang: 0, seri: 0, kalah: 0, gol: 0, kebobolan: 0 }; });
  const catat = (x, g, b) => {
    x.main++; x.gol += g; x.kebobolan += b;
    if (g > b) x.menang++; else if (g < b) x.kalah++; else x.seri++;
  };
  data.matches.forEach(m => {
    if (!(m.done || m.st) || !k[m.a] || !k[m.b]) return;
    catat(k[m.a], m.sa, m.sb);
    catat(k[m.b], m.sb, m.sa);
  });
  return Object.keys(k).map(id => Object.assign(k[id], {
    poin: k[id].menang * 3 + k[id].seri, selisih: k[id].gol - k[id].kebobolan,
  })).sort((a, b) => b.poin - a.poin || b.selisih - a.selisih || b.gol - a.gol || a.tim.localeCompare(b.tim));
}

function tulisRekap_() {
  const kl = [], hasil = [], gol = [];
  baca_('Liga').sort((a, b) => b.tanggal.localeCompare(a.tanggal)).forEach(r => {
    const data = dataLiga_(r), tanggal = r.tanggal, liga = r.nama || 'Liga ' + r.tanggal;
    const nama = {};
    data.teams.forEach(t => { nama[t.id] = t.name; });
    klasemen_(data).forEach((x, i) => kl.push(Object.assign({ liga, tanggal, posisi: i + 1 }, x)));
    data.matches.forEach((m, i) => {
      const main = m.done || m.st;
      hasil.push({
        liga, tanggal, match: i + 1, tim_a: nama[m.a] || '?', tim_b: nama[m.b] || '?',
        skor_a: main ? m.sa : '', skor_b: main ? m.sb : '',
        status: m.done ? 'Selesai' : m.st ? 'Berlangsung' : 'Belum main',
      });
      (m.goals || []).forEach(g => gol.push({
        liga, tanggal, match: i + 1, menit: Math.floor((g.at || 0) / 60) + 1, tim: nama[g.t] || '?',
        pencetak: g.p || '', assist: g.a || '', bunuh_diri: g.og ? 'Ya' : '',
      }));
    });
  });
  tulisTab_('Rekap Klasemen', kl);
  tulisTab_('Rekap Hasil', hasil);
  tulisTab_('Rekap Gol', gol);
  tulisRekapPemain_();
}

function tulisTab_(nama, isi) {
  const s = tab_(nama), n = TAB[nama].length;
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, n).clearContent();
  if (!isi.length) return;
  if (isi.length + 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), isi.length + 1 - s.getMaxRows());
  s.getRange(2, 1, isi.length, n).setValues(isi.map(o => TAB[nama].map(h => aman_(o[h]))));
}

// ---------- Akses Sheet ----------

function tab_(nama) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(nama) || buatTab_(ss, nama);
}

function baca_(nama) {
  const v = tab_(nama).getDataRange().getDisplayValues();
  return v.slice(1).map((r, i) => {
    const o = { _baris: i + 2 };
    TAB[nama].forEach((h, j) => { o[h] = r[j] === undefined ? '' : r[j]; });
    return o;
  }).filter(o => o[TAB[nama][0]] !== '');
}

function ubah_(nama, baris, o) {
  tab_(nama).getRange(baris, 1, 1, TAB[nama].length).setNumberFormat('@')
    .setValues([TAB[nama].map(h => aman_(String(o[h])))]);
}

function tambah_(nama, o) {
  const s = tab_(nama);
  const baris = s.getLastRow() + 1;
  if (baris > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
  ubah_(nama, baris, o);
}

/** Mencegah teks yang diawali = + - @ dijalankan sebagai rumus. */
function aman_(v) { return typeof v === 'string' && /^[=+\-@']/.test(v) ? "'" + v : v; }

function hapusBaris_(nama, cocok) {
  const s = tab_(nama);
  const kena = baca_(nama).filter(cocok).reverse();
  kena.forEach(o => {
    // Sheet menolak penghapusan baris data terakhir, jadi cukup dikosongkan
    s.getRange(o._baris, 1, 1, TAB[nama].length).clearContent();
    if (s.getMaxRows() > 2) s.deleteRow(o._baris);
  });
  return kena.length;
}

function kunci_(fn) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(15000)) gagal_('Server sedang sibuk, coba lagi');
  try {
    const r = fn();
    SpreadsheetApp.flush();
    return r;
  } finally {
    l.releaseLock();
  }
}

// ---------- Keamanan dan validasi ----------

/** PBKDF2-HMAC-SHA256 dengan salt per pengguna dan pepper yang disimpan di luar Sheet. */
function hash_(password, salt) {
  const pepper = PropertiesService.getScriptProperties().getProperty('PEPPER');
  if (!pepper) throw new Error('PEPPER kosong. Jalankan setup()');
  const byte = s => Utilities.newBlob(s).getBytes();
  const kunci = Utilities.computeHmacSha256Signature(byte(password), byte(pepper)).map(x => x & 255);
  return 'h' + pbkdf2_(kunci, byte(salt).map(x => x & 255));
}

/**
 * Ditulis langsung dalam JavaScript karena memanggil Utilities ribuan kali terlalu lambat.
 * kunci: 32 byte, salt: maksimal 51 byte. Hasil: 32 byte dalam hex.
 */
function pbkdf2_(kunci, salt) {
  const K = SHA_K_(), W = new Int32Array(64);
  const kompres = (h, m) => {
    for (let i = 0; i < 16; i++) W[i] = m[i];
    for (let i = 16; i < 64; i++) {
      const x = W[i - 15], y = W[i - 2];
      W[i] = (W[i - 16] + W[i - 7] + ((x >>> 7 | x << 25) ^ (x >>> 18 | x << 14) ^ x >>> 3) +
        ((y >>> 17 | y << 15) ^ (y >>> 19 | y << 13) ^ y >>> 10)) | 0;
    }
    let a = h[0], b = h[1], c = h[2], d = h[3], e = h[4], f = h[5], g = h[6], q = h[7];
    for (let i = 0; i < 64; i++) {
      const t = (q + ((e >>> 6 | e << 26) ^ (e >>> 11 | e << 21) ^ (e >>> 25 | e << 7)) + (e & f ^ ~e & g) + K[i] + W[i]) | 0;
      const v = (((a >>> 2 | a << 30) ^ (a >>> 13 | a << 19) ^ (a >>> 22 | a << 10)) + (a & b ^ a & c ^ b & c)) | 0;
      q = g; g = f; f = e; e = d + t | 0; d = c; c = b; b = a; a = t + v | 0;
    }
    return [h[0] + a | 0, h[1] + b | 0, h[2] + c | 0, h[3] + d | 0, h[4] + e | 0, h[5] + f | 0, h[6] + g | 0, h[7] + q | 0];
  };
  const kata = b => {
    const w = [];
    for (let i = 0; i < 16; i++) w.push(b[i * 4] << 24 | b[i * 4 + 1] << 16 | b[i * 4 + 2] << 8 | b[i * 4 + 3]);
    return w;
  };
  const IV = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  const blok = x => { const b = new Array(64).fill(x); kunci.forEach((v, i) => { b[i] ^= v; }); return kata(b); };
  const dalam = kompres(IV, blok(0x36)), luar = kompres(IV, blok(0x5c));
  const ekor = [0x80000000 | 0, 0, 0, 0, 0, 0, 0, 768];
  const pertama = salt.concat([0, 0, 0, 1, 128]);
  while (pertama.length < 64) pertama.push(0);
  const awal = kata(pertama);
  awal[15] = (64 + salt.length + 4) * 8;
  let u = kompres(luar, kompres(dalam, awal).concat(ekor));
  const hasil = u.slice();
  for (let i = 1; i < ITERASI; i++) {
    u = kompres(luar, kompres(dalam, u.concat(ekor)).concat(ekor));
    for (let j = 0; j < 8; j++) hasil[j] ^= u[j];
  }
  return hasil.map(x => ('0000000' + (x >>> 0).toString(16)).slice(-8)).join('');
}

/** Konstanta SHA-256: 32 bit pecahan akar pangkat tiga dari 64 bilangan prima pertama. */
function SHA_K_() {
  const k = [];
  for (let n = 2; k.length < 64; n++) {
    let prima = true;
    for (let i = 2; i * i <= n; i++) if (n % i === 0) { prima = false; break; }
    if (prima) { const c = Math.cbrt(n); k.push((c - Math.floor(c)) * 4294967296 | 0); }
  }
  return k;
}

function hashToken_(t) {
  return 't' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t)));
}

function hex_(b) { return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join(''); }
function acak_() { return Utilities.getUuid().replace(/-/g, ''); }

function sama_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let beda = 0;
  for (let i = 0; i < a.length; i++) beda |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return beda === 0;
}

function cekPassword_(p) {
  p = String(p || '');
  if (p.length < 8 || p.length > 100) gagal_('Password harus 8-100 karakter');
  return p;
}

function teks_(v, label, maks) {
  v = String(v === undefined || v === null ? '' : v).trim();
  if (!v) gagal_(label + ' wajib diisi');
  if (v.length > maks) gagal_(label + ' maksimal ' + maks + ' karakter');
  // Mencegah isian dijalankan sebagai rumus oleh Sheet
  if (/^[=+\-@']/.test(v)) gagal_(label + ' tidak boleh diawali = + - @ atau tanda petik');
  return v;
}

function gagal_(pesan) {
  const e = new Error(pesan);
  e.publik = true;
  throw e;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
