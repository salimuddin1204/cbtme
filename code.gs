// CAT Universitas Jabal Ghafur. Database: Google Spreadsheet di bawah ini.
// Jalankan setup() satu kali sebelum deploy.
const SPREADSHEET_ID = '1jEiDCyIQbg8H1d1Z3muDYxJPVcdhUseu372cGz9WOS8';

const SEED = {
  Users: [
    ["username", "password", "nama", "nidn/npm", "role", "status"],
    ["peserta", "peserta123", "Salim Pratama", "", "peserta", "AKTIF"]
  ],
  Soal: [
    ["id", "subtes", "soal", "A", "B", "C", "D", "E", "skor_A", "skor_B", "skor_C", "skor_D", "skor_E", "akun"]
  ],
  "Set Semester": [["Semester", "Tahun Akademik", "Aktif"]],
  Mahasiswa: [["nama", "npm", "kelas", "matakuliah", "sks", "status", "Semester", "Tahun Akademik", "akun", "Prodi"]],
  HakAkses: [
    ["role", "dashboard", "pengaturan", "bank_soal", "hasil", "info_ujian", "ujian", "lihat_nilai"],
    ["dosen", "TIDAK", "TIDAK", "TIDAK", "TIDAK", "YA", "YA", "YA"],
    ["mahasiswa", "TIDAK", "TIDAK", "TIDAK", "TIDAK", "TIDAK", "YA", "TIDAK"]
  ],
  Kategori: [
    ["subtes", "nama", "ambang_skor", "skor_acuan"]
  ],
  Hasil: [
    ["username", "nama", "mulai", "selesai", "durasi", "total", "status"]
  ],
  Pengaturan: [
    ["kunci", "nilai"],
    ["nama_ujian", "Ujian Online"],
    ["deskripsi", "Evaluasi kemampuan dasar dan bidang berbasis sistem Ujian Online."],
    ["menit", "25"],
    ["kode", "UJG2026"],
    ["status", "AKTIF"],
    ["daftar", "BUKA"],
    ["admin", "admin123"]
  ]
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('Ujian Online')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Dipanggil oleh halaman di Vercel. Hanya fungsi dalam daftar ini yang boleh dijalankan.
function doPost(e) {
  const API = {login, pulihkan, keluar, daftar, profil, simpanFoto, beranda, mulai, simpan, selesai, dataAdmin,
    simpanMahasiswa, hapusMahasiswa, simpanMatakuliah, hapusMatakuliah, simpanDataSaya, aturSemester, simpanAkun, hapusAkun, simpanPengaturan, kodeBaru, dataLive,
    ubahStatus, simpanSoal, imporSoal, hapusSoal, hapusBanyakSoal, aturUjianSoal, dataHasil, detailHasil, resetHasil, cekStatus};
  let hasil;
  try {
    const p = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(API, p.fn)) throw new Error('Perintah tidak dikenal.');
    hasil = {ok: true, data: API[p.fn].apply(null, p.args || [])};
  } catch (err) {
    hasil = {ok: false, error: String(err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}

// Aman dijalankan berulang: hanya menambah tab, kolom, dan pengaturan yang belum ada.
function setup() {
  const ss = ss_();
  Object.keys(SEED).forEach(nama => {
    const rows = SEED[nama];
    let s = ss.getSheetByName(nama);
    if (!s) {
      s = ss.insertSheet(nama);
      s.getRange(1, 1, s.getMaxRows(), rows[0].length).setNumberFormat('@');
      s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
      s.setFrozenRows(1);
      return;
    }
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
      return;
    }
    // Soal format lama (kolom "kunci") tetap dipakai apa adanya
    const lama = nama === 'Soal' && kolom_(tabel_(nama).head, 'kunci') >= 0;
    pastikanKolom_(nama, lama ? ['id'] : rows[0]);
    if ((nama === 'Kategori' || nama === 'Soal' || nama === 'HakAkses') && tabel_(nama).rows.length === 0)
      rows.slice(1).forEach(r => tambah_(nama, Object.fromEntries(rows[0].map((h, i) => [h, r[i]]))));
  });
  const ada = cfg_();
  SEED.Pengaturan.slice(1).forEach(r => { if (!(r[0] in ada)) tambah_('Pengaturan', {kunci: r[0], nilai: r[1]}); });
  // beri id pada soal yang belum punya
  let n = nomorSoal_();
  tabel_('Soal').rows.forEach(r => { if (!r.get('id')) isi_('Soal', r.baris, {id: 's' + (++n)}); });
  SpreadsheetApp.flush();
  cekKoneksi();
}

// Jalankan dari editor untuk memeriksa sambungan. Hasilnya ada di Log eksekusi.
function cekKoneksi() {
  const ss = ss_();
  Logger.log('Tersambung ke: ' + ss.getName());
  ss.getSheets().forEach(s => Logger.log(s.getName() + ' | kolom: ' + tabel_(s.getName()).head.join(', ') + ' | baris data: ' + Math.max(0, s.getLastRow() - 1)));
  const soal = soal_();
  Logger.log('Soal terbaca: ' + soal.length + ', tanpa skor/kunci: ' + soal.filter(q => !q.options.some(o => o.score > 0)).length);
}

/* ---------- alat bantu (nama berakhiran _ tidak bisa dipanggil dari browser) ---------- */
const ss_ = () => SpreadsheetApp.openById(SPREADSHEET_ID);
function sheet_(n) {
  const s = ss_().getSheetByName(n);
  if (!s) throw new Error('Tab "' + n + '" tidak ditemukan. Jalankan fungsi setup.');
  return s;
}
const props_ = () => PropertiesService.getScriptProperties();
const cache_ = () => CacheService.getScriptCache();
// cegah isian pengguna dibaca sebagai rumus
const aman_ = v => /^[=+\-@]/.test(String(v)) ? "'" + v : String(v);
// judul kolom di Spreadsheet yang berbeda dari nama di kode
const ALIAS = {subtes: 'matakuliah', kunci: 'kunci jawaban'};
const kolom_ = (head, nama) => {
  const cari = n => head.findIndex(h => h.trim().toLowerCase() === n.toLowerCase());
  const j = cari(nama);
  return j >= 0 || !ALIAS[nama.toLowerCase()] ? j : cari(ALIAS[nama.toLowerCase()]);
};

// Kolom dicari berdasarkan judulnya, jadi urutan kolom di Spreadsheet bebas
function tabel_(n) {
  const d = sheet_(n).getDataRange().getDisplayValues(), head = d[0] || [];
  const rows = d.slice(1).map((r, i) => ({baris: i + 2, sel: r, get: k => {
    const j = kolom_(head, k);
    return j < 0 ? '' : String(r[j]).trim();
  }})).filter(r => r.sel.some(v => v !== ''));
  return {head, rows};
}

function pastikanKolom_(n, nama) {
  const s = sheet_(n), head = tabel_(n).head.slice();
  while (head.length && head[head.length - 1] === '') head.pop();
  nama.forEach(k => {
    if (kolom_(head, k) >= 0) return;
    head.push(k);
    if (head.length > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), 1);
    s.getRange(1, head.length).setValue(k);
  });
}

// mengisi kolom tertentu pada satu baris; kolom lain tidak diubah
function isi_(n, baris, obj) {
  const s = sheet_(n), head = tabel_(n).head;
  Object.keys(obj).forEach(k => {
    const j = kolom_(head, k);
    if (j >= 0) s.getRange(baris, j + 1).setNumberFormat('@').setValue(aman_(obj[k]));
  });
}

// menambah banyak baris sekaligus
function tambahBanyak_(n, daftarObj) {
  if (!daftarObj.length) return;
  const s = sheet_(n), head = tabel_(n).head, mulai = s.getLastRow() + 1;
  const kurang = mulai + daftarObj.length - 1 - s.getMaxRows();
  if (kurang > 0) s.insertRowsAfter(s.getMaxRows(), kurang);
  const nilai = daftarObj.map(o => {
    const peta = Object.fromEntries(Object.keys(o).map(k => [k.toLowerCase(), o[k]]));
    Object.keys(ALIAS).forEach(k => { if (k in peta && !(ALIAS[k] in peta)) peta[ALIAS[k]] = peta[k]; });
    return head.map(h => { const v = peta[h.trim().toLowerCase()]; return v === undefined ? '' : aman_(v); });
  });
  s.getRange(mulai, 1, nilai.length, head.length).setNumberFormat('@').setValues(nilai);
}
const tambah_ = (n, obj) => tambahBanyak_(n, [obj]);

function cfg_() {
  return Object.fromEntries(tabel_('Pengaturan').rows.map(r => [r.get('kunci'), r.get('nilai')]));
}

function kunci_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const hasil = fn();
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- role dan hak akses ----------
 * admin     : semua halaman pengelolaan, termasuk administrasi akun (tidak bisa diubah)
 * dosen     : seperti admin, tanpa administrasi akun dan Set Semester
 * mahasiswa : diatur di tab HakAkses. Role kosong atau "peserta" dianggap mahasiswa.
 */
const HALAMAN_KELOLA = ['dashboard', 'pengaturan', 'bank_soal', 'hasil'];

function peranDari_(username, role) {
  const r = String(role).trim().toLowerCase();
  if (r === 'admin' || username.toLowerCase() === 'admin') return 'admin';
  return r === 'dosen' ? 'dosen' : 'mahasiswa';
}

function izin_(peran) {
  if (peran === 'admin') return {dashboard: true, pengaturan: true, bank_soal: true, hasil: true, akun: true, semester: true, mahasiswa: true, matakuliah: true,
    info_ujian: false, ujian: false, lihat_nilai: false, kelola: true};
  // dosen = admin, tanpa Administrasi Akun dan Set Semester
  if (peran === 'dosen') return {dashboard: true, pengaturan: true, bank_soal: true, hasil: true, akun: false, mahasiswa: true, matakuliah: true,
    info_ujian: false, ujian: false, lihat_nilai: false, kelola: true};
  const tab = ss_().getSheetByName('HakAkses');
  const baris = tab && tabel_('HakAkses').rows.find(r => r.get('role').toLowerCase() === peran);
  const bawaan = SEED.HakAkses.find(r => r[0] === peran);
  const izin = {akun: false, mahasiswa: false};
  SEED.HakAkses[0].slice(1).forEach((k, i) => {
    izin[k] = (baris ? baris.get(k) : bawaan[i + 1]).toUpperCase() === 'YA';
  });
  // yang bisa mengelola soal atau hasil tidak boleh ikut ujian
  izin.kelola = HALAMAN_KELOLA.some(k => izin[k]);
  if (izin.kelola) izin.info_ujian = izin.ujian = izin.lihat_nilai = false;
  return izin;
}

const nonaktif_ = x => /^(NONAKTIF|BLOKIR|TIDAK AKTIF)$/i.test(x.get('status'));

// Role dibaca ulang setiap permintaan, jadi perubahan akun langsung berlaku
function sesi_(sid, butuh) {
  const s = JSON.parse(cache_().get('s_' + sid) || 'null');
  if (!s) throw new Error('Sesi berakhir. Muat ulang halaman lalu masuk lagi.');
  const x = akun_(s.u);
  if (x ? nonaktif_(x) : s.u !== 'admin') throw new Error('Akun tidak aktif lagi. Hubungi Administrator.');
  const peran = peranDari_(s.u, x ? x.get('role') : 'admin'), izin = izin_(peran);
  if (butuh && !izin[butuh]) throw new Error('Role Anda tidak memiliki akses ke halaman ini.');
  cache_().put('s_' + sid, JSON.stringify(s), 21600);
  return {u: s.u, nama: (x && x.get('nama')) || s.nama, npm: x ? x.get('nidn/npm') : '', peran, izin};
}

const HURUF = ['A', 'B', 'C', 'D', 'E'];
function soal_() {
  const t = tabel_('Soal');
  return t.rows.filter(r => r.get('soal')).map(r => {
    const kunci = r.get('kunci').toUpperCase(), bobot = kunci.split(/[,;]/).map(Number);
    return {id: r.get('id') || 'baris' + r.baris, ujian: r.get('nama_ujian'), semester: r.get('Semester'), tahun: r.get('Tahun Akademik'), baris: r.baris, akun: r.get('akun'), category: namaKat_(r.get('subtes')), text: r.get('soal'),
      options: HURUF.map((label, i) => {
        let score = Number(r.get('skor_' + label)) || 0;
        if (r.get('skor_' + label) === '' && kunci) score = bobot.length === 5 ? bobot[i] || 0 : (kunci === label ? 5 : 0);
        return {label, text: r.get(label), score};
      })};
  });
}

function nomorSoal_() {
  return tabel_('Soal').rows.reduce((m, r) => {
    const x = /^s(\d+)$/.exec(r.get('id'));
    return x ? Math.max(m, Number(x[1])) : m;
  }, 100);
}

// singkatan (maks. 3 huruf) ditulis huruf besar
const namaKat_ = t => t.length <= 3 ? t.toUpperCase() : t;
// daftar matakuliah hanya berasal dari soal yang sudah diunggah
function kategori_(soal) {
  const atur = tabel_('Kategori').rows;
  const dipakai = (soal || soal_()).map(q => q.category).filter(Boolean);
  return [...new Set(dipakai)].map(kode => {
    const r = atur.find(x => x.get('subtes').toLowerCase() === kode.toLowerCase());
    // tanpa baris di tab Kategori: lulus jika skor minimal 60% dari maksimum
    return {kode, nama: (r && r.get('nama')) || kode,
      ambang: r ? Number(r.get('ambang_skor')) || 0 : 60, acuan: r ? Number(r.get('skor_acuan')) || 1 : 100};
  });
}

/* ---------- pemisahan data per dosen ---------- */
// Dosen hanya melihat soal yang ia unggah sendiri; Admin melihat semua
// Soal lama tanpa semester tetap dianggap berlaku
const periodeCocok_ = (q, a) => !q.semester || !!a && q.semester === a.semester && q.tahun === a.tahun;
const soalMilik_ = (soal, s) => {
  if (s.peran === 'admin') return soal;
  const a = aktif_();
  return soal.filter(q => rapi_(q.akun) === rapi_(s.u) && periodeCocok_(q, a));
};

// Soal ujian seorang mahasiswa: matakuliahnya di Data Mahasiswa, diunggah dosen pengampunya.
// Soal tanpa pemilik atau milik Admin berlaku untuk semua dosen.
function soalPeserta_(npm, mk) {
  if (!npm) return [];
  const data = mhsAktif_().filter(m => m.npm === npm && m.status.toUpperCase() !== 'NONAKTIF' && (!mk || rapi_(m.matakuliah) === rapi_(mk)));
  const admin = tabel_('Users').rows.filter(r => peranDari_(r.get('username'), r.get('role')) === 'admin')
    .map(r => rapi_(r.get('username'))).concat('', 'admin');
  const a = aktif_(), ujian = cfg_().nama_ujian;
  return soal_().filter(q => periodeCocok_(q, a) && (!q.ujian || q.ujian === ujian) && data.some(m => rapi_(m.matakuliah) === rapi_(q.category) &&
    (admin.indexOf(rapi_(q.akun)) >= 0 || rapi_(q.akun) === rapi_(m.akun))));
}
/* ---------- jumlah soal yang diujikan dan acak soal ---------- */
// {nama matakuliah: {n: jumlah diujikan, seed: paket acak, acak: true/false}}
function paket_(c) {
  try { return JSON.parse((c || cfg_()).paket_soal || '{}'); } catch (err) { return {}; }
}
// angka acak yang tetap untuk teks yang sama (rumus yang sama dipakai untuk contoh di halaman pengaturan)
function acakNomor_(t) {
  let h = 2166136261;
  for (let i = 0; i < t.length; i++) h = Math.imul(h ^ t.charCodeAt(i), 16777619);
  h = Math.imul(h ^ (h >>> 16), 2246822507);
  h = Math.imul(h ^ (h >>> 13), 3266489909);
  return (h ^ (h >>> 16)) >>> 0;
}
function pilihSoal_(soal, npm, mk, paket) {
  const p = paket[rapi_(mk)];
  if (!p) return soal;
  const urut = !p.acak ? soal : soal.map(q => ({q, k: acakNomor_(p.seed + '|' + npm + '|' + q.id)}))
    .sort((a, b) => a.k - b.k).map(x => x.q);
  return urut.slice(0, p.n);
}
// membatasi jumlah soal per matakuliah untuk ringkasan di beranda
function batasi_(soal, paket) {
  const hitung = {};
  return soal.filter(q => {
    const k = rapi_(q.category), p = paket[k];
    hitung[k] = (hitung[k] || 0) + 1;
    return !p || hitung[k] <= p.n;
  });
}

const bulat_ = n => Math.round(n * 100) / 100;

// Nilai maksimum tiap matakuliah = 100: skor per soal = 100 / jumlah soal diujikan.
// Bobot opsi di Bank Soal dipakai sebagai perbandingan (bobot tertinggi = skor penuh).
function bobot100_(soal) {
  const jumlah = {};
  soal.forEach(q => jumlah[q.category] = (jumlah[q.category] || 0) + 1);
  return soal.map(q => {
    const maks = Math.max.apply(null, q.options.map(o => o.score));
    const per = 100 / jumlah[q.category];
    return Object.assign({}, q, {options: q.options.map(o =>
      Object.assign({}, o, {score: maks > 0 ? o.score / maks * per : 0}))});
  });
}

// soal yang sudah dikunci saat ujian dimulai, dengan urutan milik peserta tersebut
const soalUjian_ = (st, npm) => {
  if (!st || !st.ids) return bobot100_(batasi_(soalPeserta_(npm), paket_()));
  const peta = new Map(soal_().map(q => [q.id, q]));
  return bobot100_(st.ids.map(id => peta.get(id)).filter(Boolean));
};

// matakuliah (huruf kecil) yang diampu dosen ini untuk satu mahasiswa
const mkDiampu_ = (s, npm, mhs) => mhs.filter(m => m.npm === npm && milik_(m, s)).map(m => rapi_(m.matakuliah));

// hasil semester aktif; dosen hanya menerima mahasiswa dan nilai matakuliah yang ia ampu
function hasilUntuk_(s, semua_ = s.peran === 'admin') {
  const mhs = mhsAktif_(), users = tabel_('Users').rows, kat = kategori_();
  const semua = (semua_ ? hasil_() : hasilAktif_()).map(r => {
    const x = users.find(a => a.get('username') === r.username);
    r.npm = (x && x.get('nidn/npm')) || r.npm;
    r.kelas = r.kelas || kelasDari_(r.npm, mhs);
    return r;
  });
  if (s.peran === 'admin') return semua;
  return semua.reduce((daftar, r) => {
    const mk = mkDiampu_(s, r.npm, mhs);
    const kode = Object.keys(r.categoryScores).filter(k => mk.indexOf(rapi_(k)) >= 0);
    if (!kode.length) return daftar;
    const pilih = o => Object.fromEntries(kode.filter(k => k in o).map(k => [k, o[k]]));
    const lulus = kode.every(k => {
      const a = kat.find(x => x.kode === k);
      return !a || r.categoryScores[k] >= Math.ceil((r.maksimum[k] || 0) * a.ambang / a.acuan);
    });
    const hitung = kode.map(k => r.hitung[k]).filter(Boolean);
    return daftar.concat(Object.assign(r, {
      categoryScores: pilih(r.categoryScores), maksimum: pilih(r.maksimum), matakuliah: kode.join(', '),
      kelas: kelasDari_(r.npm, mhs.filter(m => milik_(m, s))),
      totalScore: bulat_(kode.reduce((t, k) => t + r.categoryScores[k], 0)), passed: lulus,
      dijawab: hitung.length ? hitung.reduce((t, h) => t + h.dijawab, 0) : r.dijawab,
      jumlah: hitung.reduce((t, h) => t + h.jumlah, 0)
    }));
  }, []);
}

// semester aktif, atau null
const aktif_ = () => semester_().find(d => d.aktif) || null;
const periode_ = () => { const a = aktif_(); return a ? a.semester + ', ' + a.tahun : ''; };
function periodeAktif() { return {periode: periode_()}; }
function hasilAktif_() {
  const a = aktif_();
  return a ? hasil_().filter(r => r.semester === a.semester && r.tahun === a.tahun) : [];
}

// pemilik baris Hasil: username; baris lama tanpa username dikenali dari NPM, lalu nama (jika tidak kembar)
function pemilik_(r, users) {
  if (r.get('username')) return r.get('username');
  const npm = r.get('npm'), nama = rapi_(r.get('nama'));
  const cocok = users.filter(a => npm ? a.get('nidn/npm') === npm : nama && rapi_(a.get('nama')) === nama);
  return cocok.length === 1 ? cocok[0].get('username') : '';
}

function hasil_() {
  const kode = kategori_().map(k => k.kode), users = tabel_('Users').rows;
  const bobot = {}, bank = {};
  soal_().forEach(q => {
    bobot[q.id] = Math.max.apply(null, q.options.map(o => o.score));
    bank[q.category] = (bank[q.category] || 0) + bobot[q.id];
  });
  return tabel_('Hasil').rows.map(r => {
    const categoryScores = {}, maksimum = {}, hitung = {};
    kode.forEach(k => { if (r.get(k) !== '') categoryScores[k] = Number(r.get(k)) || 0; });
    if (r.get('jawaban')) JSON.parse(r.get('jawaban')).forEach(d => {
      if (!d[4]) return;
      hitung[d[4]] = hitung[d[4]] || {jumlah: 0, dijawab: 0};
      hitung[d[4]].jumlah++;
      if (d[1]) hitung[d[4]].dijawab++;
      categoryScores[d[4]] = (categoryScores[d[4]] || 0) + d[3];
      maksimum[d[4]] = (maksimum[d[4]] || 0) + (d[5] || bobot[d[0]] || Math.max(d[3], 5));
    });
    Object.keys(categoryScores).forEach(k => { categoryScores[k] = bulat_(categoryScores[k]); maksimum[k] = bulat_(maksimum[k] || bank[k] || 0); });
    return {maksimum, hitung, ujian: r.get('nama_ujian'), kode: r.get('kode_ujian'), kosong: r.get('kosong'), dijawab: r.get('dijawab'), kelas: r.get('kelas'), matakuliah: r.get('matakuliah'),
      semester: r.get('Semester'), tahun: r.get('Tahun Akademik'), username: pemilik_(r, users), name: r.get('nama'),
      npm: r.get('npm'), startTime: r.get('mulai'), endTime: r.get('selesai') || r.get('waktu'), duration: r.get('durasi'),
      totalScore: Number(r.get('total')) || 0,
      passed: ['LULUS', 'MEMENUHI'].indexOf((r.get('status') || r.get('SKD')).toUpperCase()) >= 0, categoryScores};
  });
}

// baris tab Hasil milik satu peserta pada semester aktif
function barisHasil_(username, periode) {
  const a = periode || aktif_(), users = tabel_('Users').rows;
  return a ? tabel_('Hasil').rows.filter(r => pemilik_(r, users) === username &&
    r.get('Semester') === a.semester && r.get('Tahun Akademik') === a.tahun) : [];
}

const akun_ = u => tabel_('Users').rows.find(r => r.get('username').toLowerCase() === u.toLowerCase());

/* ---------- masuk dan daftar ---------- */
function login(u, p) {
  u = String(u).trim();
  p = String(p);
  const gagal = 'g_' + u.toLowerCase(), n = Number(cache_().get(gagal) || 0);
  if (n >= 8) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
  let user;
  const x = akun_(u);
  if (x) {
    if (p && x.get('password') === p) {
      if (nonaktif_(x)) throw new Error('Akun ini dinonaktifkan. Hubungi Administrator.');
      user = {u: x.get('username'), nama: x.get('nama') || x.get('username'), peran: peranDari_(x.get('username'), x.get('role'))};
    }
  } else if (u.toLowerCase() === 'admin' && p && p === cfg_().admin) {
    user = {peran: 'admin', u: 'admin', nama: 'Administrator'};
  }
  if (!user) {
    cache_().put(gagal, String(n + 1), 600);
    throw new Error('Username atau password salah.');
  }
  cache_().remove(gagal);
  const sid = Utilities.getUuid();
  cache_().put('s_' + sid, JSON.stringify(user), 21600);
  return {sid, peran: user.peran, nama: user.nama, username: user.u, izin: izin_(user.peran)};
}

// memulihkan sesi setelah halaman di-refresh
function pulihkan(sid) {
  const s = sesi_(sid);
  return {sid, peran: s.peran, nama: s.nama, username: s.u, izin: s.izin};
}

function keluar(sid) {
  cache_().remove('s_' + sid);
}

// Jalankan SATU KALI dari editor untuk membuang soal demo TWK, TIU, TKP, SKB yang sudah ada di Spreadsheet.
// Hanya baris bawaan (id q01-q19) yang dihapus; soal buatan Anda tidak tersentuh.
function hapusDemo() {
  const demo = ['TWK', 'TIU', 'TKP', 'SKB'];
  const buang = (tab, cocok) => kunci_(() => tabel_(tab).rows.filter(cocok).reverse()
    .forEach(r => sheet_(tab).deleteRow(r.baris)));
  buang('Soal', r => /^q(0[1-9]|1[0-9])$/.test(r.get('id')) && demo.indexOf(r.get('subtes').toUpperCase()) >= 0);
  buang('Kategori', r => demo.indexOf(r.get('subtes').toUpperCase()) >= 0);
}

function daftar(nama, u, p, npm) {
  npm = String(npm || '').trim();
  if (!/^\d{11}$/.test(npm)) throw new Error('NPM harus tepat 11 angka.');
  nama = String(nama).trim().slice(0, 80);
  u = String(u).trim();
  p = String(p);
  if (cfg_().daftar !== 'BUKA') throw new Error('Pendaftaran sedang ditutup.');
  if (!nama || !/^[A-Za-z0-9._@-]{3,50}$/.test(u) || !/^[A-Za-z0-9]/.test(u)) throw new Error('Username 3-50 karakter: huruf, angka, titik, garis, atau @.');
  if (p.length < 4 || p.length > 50 || /^[=+\-@']/.test(p)) throw new Error('Password 4-50 karakter dan tidak diawali = + - @ atau tanda petik.');
  kunci_(() => {
    if (u.toLowerCase() === 'admin' || akun_(u)) throw new Error('Username sudah digunakan.');
    if (tabel_('Users').rows.some(r => r.get('nidn/npm') === npm)) throw new Error('NPM sudah terdaftar pada akun lain.');
    pastikanKolom_('Users', SEED.Users[0]);
    tambah_('Users', {username: u, password: p, nama, 'nidn/npm': npm, role: 'mahasiswa', status: 'AKTIF'});
  });
}

/* ---------- profil ---------- */
// foto disimpan kecil (JPEG) di kolom "foto" tab Users
function profil(sid) {
  const s = sesi_(sid), x = akun_(s.u);
  return {nama: s.nama, username: s.u, npm: s.npm, peran: s.peran, kelas: kelasDari_(s.npm, mhsAktif_()),
    foto: x ? x.get('foto') : cfg_().foto_admin || ''};
}

function simpanFoto(sid, foto) {
  const s = sesi_(sid);
  foto = String(foto || '');
  if (foto && (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(foto) || foto.length > 45000))
    throw new Error('Foto tidak valid atau terlalu besar.');
  kunci_(() => {
    pastikanKolom_('Users', ['foto']);
    const x = akun_(s.u);
    if (x) isi_('Users', x.baris, {foto});
    else atur_('foto_admin', foto);
  });
  return profil(sid);
}

/* ---------- matakuliah (tab Matakuliah; kolom "Dibuka" = dibuka untuk ujian) ---------- */
const prodi_ = t => String(t || '').trim().replace(/^D3 Teknik/i, 'D3 - Teknik');
function mk_() {
  if (!ss_().getSheetByName('Matakuliah')) return [];
  return tabel_('Matakuliah').rows.filter(r => r.get('Matakuliah')).map(r => ({baris: r.baris, nama: r.get('Matakuliah'),
    sks: r.get('SKS'), prodi: prodi_(r.get('Prodi')), dibuka: r.get('Dibuka').toUpperCase() === 'YA', dosen: r.get('Dosen'), akun: r.get('akun')}));
}
// Matakuliah buatan Dosen hanya untuk Dosen itu. Yang kolom "akun"-nya kosong (buatan Admin) dipakai bersama.
const mkSendiri_ = (m, s) => rapi_(m.akun) === rapi_(s.u);
const lihatMk_ = (m, s) => s.peran === 'admin' || !m.akun || mkSendiri_(m, s);
// membuka/menutup ujian: milik sendiri, atau matakuliah bersama yang tidak sedang dibuka orang lain
const bolehBuka_ = (m, s) => s.peran === 'admin' || mkSendiri_(m, s) || (!m.akun && (!m.dibuka || rapi_(m.dosen) === rapi_(s.u)));
const samaMk_ = (a, b) => rapi_(a.nama) === rapi_(b.nama) && rapi_(a.prodi) === rapi_(b.prodi);
function siapkanMk_() {
  if (!ss_().getSheetByName('Matakuliah')) ss_().insertSheet('Matakuliah');
  pastikanKolom_('Matakuliah', ['Matakuliah', 'SKS', 'Prodi', 'Dibuka', 'Dosen', 'akun']);
}
// matakuliah mahasiswa ini yang sedang dibuka
function mkPeserta_(npm) {
  const buka = mk_().filter(m => m.dibuka);
  return mhsAktif_().filter(m => m.npm === npm && m.status.toUpperCase() !== 'NONAKTIF' &&
    buka.some(o => rapi_(o.nama) === rapi_(m.matakuliah) && (!o.prodi || !m.prodi || rapi_(o.prodi) === rapi_(m.prodi))));
}
const sudahUjian_ = (r, mk) => String(r.matakuliah).split(',').some(x => rapi_(x) === rapi_(mk));

// lama = {nama, prodi} saat mengubah, null saat menambah
function simpanMatakuliah(sid, f, lama) {
  const s = sesi_(sid, 'matakuliah');
  const d = {nama: String(f.nama || '').trim().slice(0, 80), sks: String(f.sks || ''),
    prodi: prodi_(f.prodi).replace(/[,\s]+/g, ' ').trim().slice(0, 80)};
  if (!d.nama || /,/.test(d.nama) || !d.prodi) throw new Error('Matakuliah (tanpa koma) dan Prodi wajib diisi.');
  if (!/^[234]$/.test(d.sks)) throw new Error('SKS harus 2, 3, atau 4.');
  kunci_(() => {
    siapkanMk_();
    const semua = mk_(), x = lama && semua.find(m => samaMk_(m, lama));
    if (lama && !x) throw new Error('Data tidak ditemukan. Muat ulang halaman.');
    if (x && s.peran !== 'admin' && !mkSendiri_(x, s)) throw new Error('Matakuliah ini bukan milik Anda.');
    if (semua.some(m => samaMk_(m, d) && (!x || m.baris !== x.baris))) throw new Error('Matakuliah ini sudah ada pada prodi tersebut. Hubungi Administrator.');
    const isi = {Matakuliah: d.nama, SKS: d.sks, Prodi: d.prodi};
    if (x) isi_('Matakuliah', x.baris, isi);
    else tambah_('Matakuliah', Object.assign(isi, {akun: s.peran === 'dosen' ? s.u : ''}));
  });
  return dataAdmin(sid);
}
function hapusMatakuliah(sid, kunci) {
  const s = sesi_(sid, 'matakuliah');
  kunci_(() => {
    const x = mk_().find(m => samaMk_(m, kunci));
    if (!x) throw new Error('Data tidak ditemukan. Muat ulang halaman.');
    if (s.peran !== 'admin' && !mkSendiri_(x, s)) throw new Error('Matakuliah ini bukan milik Anda.');
    sheet_('Matakuliah').deleteRow(x.baris);
  });
  return dataAdmin(sid);
}
// mahasiswa mengisi datanya sendiri ke tab Mahasiswa
function simpanDataSaya(sid, f) {
  const s = sesi_(sid, 'ujian');
  if (s.peran !== 'mahasiswa') throw new Error('Khusus akun mahasiswa.');
  const mk = mk_().find(m => m.dibuka && samaMk_(m, f));
  if (!mk) throw new Error('Matakuliah tidak sedang dibuka.');
  const dosen = pengampu_(mk, tabel_('Users').rows, soal_());
  if (!dosen) throw new Error('Dosen pengampu belum ditemukan. Hubungi Admin.');
  tulisMahasiswa_({peran: 'admin', u: s.u, bebas: true}, {npm: s.npm, kelas: f.kelas, akun: dosen.get('username'),
    matakuliah: mk.nama, prodi: mk.prodi, sks: mk.sks, status: 'AKTIF'}, null);
  return beranda(sid);
}

/* ---------- peserta ---------- */
function beranda(sid) {
  kirimKedaluwarsa_();
  const s = sesi_(sid), c = cfg_(), izin = s.izin;
  if (!izin.ujian && !izin.info_ujian) throw new Error('Role Anda tidak memiliki akses ke halaman ujian.');
  const hasil = hasilAktif_().filter(r => r.username === s.u).pop() || null;
  const st = JSON.parse(props_().getProperty('u_' + s.u) || 'null');
  const soal = soalUjian_(st, s.npm);
  const saya = hasilAktif_().filter(r => r.username === s.u), mhs = s.peran === 'mahasiswa';
  const daftarMk = mhs && s.npm ? mkPeserta_(s.npm).map(m => ({nama: m.matakuliah, sks: m.sks, prodi: m.prodi,
    soal: batasi_(soalPeserta_(s.npm, m.matakuliah), paket_(c)).length, selesai: saya.some(r => sudahUjian_(r, m.matakuliah))})) : [];
  return {
    izin, daftarMk, mkBerjalan: st && st.mk || '',
    // matakuliah yang sudah diikuti dengan Kode Ujian pada semester aktif (termasuk yang sedang dikerjakan)
    mkIkut: [...new Set(saya.reduce((a, r) => a.concat(String(r.matakuliah).split(',')), [])
      .concat(st && st.mk || '').map(x => x.trim()).filter(Boolean))],
    mkBuka: !mhs ? [] : (() => {
      const users = tabel_('Users').rows, semuaSoal = soal_();
      return mk_().filter(m => m.dibuka).map(m => {
        const x = pengampu_(m, users, semuaSoal);
        return Object.assign(m, {namaDosen: x ? x.get('nama') : ''});
      });
    })(),
    dijawab: st ? Object.keys(st.jawab).length : hasil ? hasil.dijawab : '',
    sisa: st ? Math.max(0, st.akhir - Date.now()) : 0,
    dataSaya: s.peran === 'mahasiswa' && s.npm ? mhsAktif_().filter(m => m.npm === s.npm) : [],
    periode: periode_(),
    akun: {nama: s.nama, npm: s.npm, peran: s.peran, kelas: kelasDari_(s.npm, mhsAktif_())},
    nama: c.nama_ujian, deskripsi: izin.info_ujian ? c.deskripsi : '', menit: Number(c.menit), aktif: c.status === 'AKTIF',
    total: soal.length,
    kategori: !izin.info_ujian ? [] : kategori_(soal).map(k => {
      const jumlah = soal.filter(q => q.category === k.kode).length;
      return {kode: k.kode, nama: k.nama, jumlah, minimal: jumlah ? Math.ceil(100 * k.ambang / k.acuan) : 0};
    }),
    selesai: daftarMk.length ? daftarMk.every(m => m.selesai) : false,
    // ringkasan pengerjaan, tanpa skor, sehingga selalu boleh dilihat peserta
    kerja: hasil ? {matakuliah: hasil.matakuliah, total: Object.values(hasil.hitung).reduce((t, h) => t + h.jumlah, 0), dijawab: hasil.dijawab, kosong: hasil.kosong, mulai: hasil.startTime, selesai: hasil.endTime, durasi: hasil.duration} : null,
    hasil, // mahasiswa selalu melihat skornya sendiri
    berjalan: !!props_().getProperty('u_' + s.u)
  };
}

function mulai(sid, kode, mk) {
  kirimKedaluwarsa_();
  const s = sesi_(sid, 'ujian'), c = cfg_();
  return kunci_(() => {
    let st = JSON.parse(props_().getProperty('u_' + s.u) || 'null');
    if (!st) {
      const a = aktif_();
      if (!a) throw new Error('Belum ada semester aktif. Hubungi Admin.');
      if (!mkPeserta_(s.npm).some(m => rapi_(m.matakuliah) === rapi_(mk))) throw new Error('Matakuliah belum dibuka atau Anda belum terdaftar.');
      if (hasilAktif_().some(r => r.username === s.u && sudahUjian_(r, mk))) throw new Error('Anda sudah mengikuti ujian matakuliah ini.');
      if (c.status !== 'AKTIF') throw new Error('Ujian sedang ditutup.');
      if (String(kode).trim().toUpperCase() !== c.kode.toUpperCase()) throw new Error('Kode ujian salah.');
      const ids = pilihSoal_(soalPeserta_(s.npm, mk), s.npm, mk, paket_(c)).map(q => q.id);
      if (!ids.length) throw new Error('Belum ada soal untuk Anda. Pastikan Anda sudah terdaftar di Data Mahasiswa dan dosen pengampu sudah mengunggah soal.');
      st = {mulai: Date.now(), akhir: Date.now() + Number(c.menit) * 60000, jawab: {}, ids, mk, kode: c.kode, semester: a.semester, tahun: a.tahun};
      props_().setProperty('u_' + s.u, JSON.stringify(st));
    }
    // skor opsi (kunci jawaban) tidak dikirim ke browser
    return {nama: c.nama_ujian, sisa: st.akhir - Date.now(), jawab: st.jawab,
      soal: soalUjian_(st, s.npm).map(q => ({id: q.id, category: q.category, text: q.text,
        options: q.options.map(o => ({label: o.label, text: o.text}))}))};
  });
}

function simpanState_(u, jawab) {
  const st = JSON.parse(props_().getProperty('u_' + u) || 'null');
  if (!st || Date.now() > st.akhir + 15000) return;
  st.jawab = jawab;
  props_().setProperty('u_' + u, JSON.stringify(st));
}

function simpan(sid, jawab) {
  const s = sesi_(sid, 'ujian');
  kunci_(() => simpanState_(s.u, jawab));
}

function selesai(sid, jawab) {
  const s = sesi_(sid, 'ujian');
  return kunci_(() => {
    simpanState_(s.u, jawab);
    const st = JSON.parse(props_().getProperty('u_' + s.u) || 'null');
    if (!st) {
      if (barisHasil_(s.u).length) return;   // sudah dikirim otomatis saat waktu habis
      throw new Error('Ujian tidak ditemukan atau sudah dikirim.');
    }
    kirimHasil_(s.u, st);
  });
}

// mencatat satu ujian ke tab Hasil, baik dikirim peserta maupun otomatis
function kirimHasil_(u, st) {
    const x = akun_(u), nama = (x && x.get('nama')) || u, npm = x ? x.get('nidn/npm') : '';
    const soal = soalUjian_(st, npm), skor = {}, maks = {};
    const kat = kategori_(soal);
    kat.forEach(k => { skor[k.kode] = 0; maks[k.kode] = 0; });
    soal.forEach(q => {
      const t = q.category;
      skor[t] = skor[t] || 0;
      maks[t] = (maks[t] || 0) + Math.max.apply(null, q.options.map(o => o.score));
      const o = q.options.find(x => x.label === st.jawab[q.id]);
      if (o) skor[t] += o.score;
    });
    Object.keys(skor).forEach(k => { skor[k] = bulat_(skor[k]); maks[k] = bulat_(maks[k] || 0); });
    const lulus = kat.every(k => skor[k.kode] >= Math.ceil((maks[k.kode] || 0) * k.ambang / k.acuan));
    const total = bulat_(Object.keys(skor).reduce((a, k) => a + skor[k], 0));
    const kini = Math.min(Date.now(), st.akhir), detik = Math.max(1, Math.round((kini - st.mulai) / 1000));
    const jam = t => Utilities.formatDate(new Date(t), 'Asia/Jakarta', 'dd-MM-yyyy HH:mm');
    const durasi = [Math.floor(detik / 3600), Math.floor(detik % 3600 / 60), detik % 60]
      .map(v => ('0' + v).slice(-2)).join(':');
    pastikanKolom_('Hasil', ['nama', 'NPM', 'kelas', 'matakuliah', 'mulai', 'selesai', 'durasi', 'total', 'status', 'Semester', 'Tahun Akademik', 'username', 'dijawab', 'kosong', 'jawaban', 'nama_ujian', 'kode_ujian']);
    const status = lulus ? 'LULUS' : 'TIDAK LULUS';
    // rekam jawaban: [id soal, jawaban, kunci, skor] sesuai kunci saat ujian dikirim
    const jawaban = JSON.stringify(soal.map(q => {
      const maks = Math.max.apply(null, q.options.map(o => o.score));
      const o = q.options.find(x => x.label === st.jawab[q.id]);
      return [q.id, o ? o.label : '', q.options.filter(x => x.score === maks).map(x => x.label).join(','), o ? o.score : 0, q.category, maks];
    }));
    const p = st.semester ? st : aktif_() || {};
    tambah_('Hasil', Object.assign({Semester: p.semester || '', 'Tahun Akademik': p.tahun || '', username: u, nama, kelas: kelasDari_(npm, mhsAktif_()), dijawab: soal.filter(q => st.jawab[q.id]).length, kosong: soal.map((q, i) => st.jawab[q.id] ? '' : i + 1).filter(Boolean).join(',') || '-', mulai: jam(st.mulai), selesai: jam(kini), waktu: jam(kini),
      durasi, total, status, SKD: status, jawaban, nama_ujian: cfg_().nama_ujian, kode_ujian: st.kode || cfg_().kode, npm: npm, matakuliah: [...new Set(soal.map(q => q.category).filter(Boolean))].join(', ') || st.mk || ''}));
    props_().deleteProperty('u_' + u);
}

// Ujian yang waktunya habis (halaman ditutup, HP mati, internet putus) tetap dianggap diikuti.
// Dinilai dari jawaban yang sempat tersimpan; tanpa jawaban nilainya 0.
function kirimKedaluwarsa_() {
  const lewat = () => {
    const semua = props_().getProperties(), batas = Date.now() - 15000;
    return Object.keys(semua).filter(k => k.indexOf('u_') === 0 && JSON.parse(semua[k]).akhir < batas);
  };
  if (!lewat().length) return;
  kunci_(() => lewat().forEach(k => {   // dibaca ulang di dalam kunci agar tidak tercatat dua kali
    try { kirimHasil_(k.slice(2), JSON.parse(props_().getProperty(k))); }
    catch (err) { console.error(k + ': ' + err); }
  }));
}
function tutupOtomatis() { kirimKedaluwarsa_(); }

// Jalankan SATU KALI dari editor: memeriksa ujian yang habis waktu setiap 5 menit
function pasangPemicu() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'tutupOtomatis')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tutupOtomatis').timeBased().everyMinutes(5).create();
}

/* ---------- admin ---------- */
function dataAdmin(sid) {
  kirimKedaluwarsa_();
  const s = sesi_(sid, 'kelola'), izin = s.izin, c = cfg_(), admin = s.peran === 'admin';
  const soal = soalMilik_(soal_(), s), hasil = hasilUntuk_(s);
  const akun = tabel_('Users').rows.map(r => ({username: r.get('username'), nama: r.get('nama'), npm: r.get('nidn/npm'),
    role: peranDari_(r.get('username'), r.get('role')), aktif: !nonaktif_(r)}));
  const mhs = mhsAktif_(), mhsSaya = mhs.filter(m => milik_(m, s));
  const akunMhs = akun.filter(a => a.role === 'mahasiswa');
  const prodiNpm = {};
  [...new Set(mhsSaya.map(m => m.npm))].forEach(npm =>
    prodiNpm[npm] = [...new Set(mhsSaya.filter(m => m.npm === npm && m.prodi).map(m => m.prodi))].join(', '));
  // Dosen hanya menerima data miliknya; Admin menerima semuanya
  return {
    matakuliah: izin.matakuliah ? mk_().filter(m => lihatMk_(m, s)).map(m => Object.assign(m,
      {milikSaya: admin || mkSendiri_(m, s), terkunci: !bolehBuka_(m, s)})) : [],
    mahasiswa: izin.mahasiswa ? mhsSaya : [],
    mahasiswaSemua: admin ? mahasiswa_() : [],
    daftarDosen: admin ? akun.filter(a => a.role === 'dosen').map(a => ({username: a.username, nama: a.nama})) : [],
    akunMahasiswa: admin ? akunMhs : [],   // akun hasil pendaftaran, khusus Admin
    prodiNpm,
    daftarNpm: izin.mahasiswa ? akunMhs.filter(a => a.npm).map(a => ({npm: a.npm, nama: a.nama})) : [],
    peran: s.peran, saya: s.u, izin, periode: periode_(), akun: {nama: s.nama, npm: s.npm, peran: s.peran},
    settings: {name: c.nama_ujian, description: c.deskripsi, duration: Number(c.menit), code: izin.pengaturan ? c.kode : '',
      isActive: c.status === 'AKTIF' && (admin || mk_().some(m => m.dibuka && (mkSendiri_(m, s) || rapi_(m.dosen) === rapi_(s.u)))), register: c.daftar === 'BUKA', categories: kategori_(soal), paket: izin.pengaturan ? paket_(c) : {}},
    participants: admin ? akunMhs.length : new Set(mhsSaya.map(m => m.npm)).size,
    totalQuestions: soal.length,
    avgScore: hasil.length ? Math.round(hasil.reduce((t, r) => t + r.totalScore, 0) / hasil.length) : 0,
    questions: izin.bank_soal ? soal : [],
    results: izin.hasil ? hasil : [],
    semesters: izin.semester ? semester_() : [],
    accounts: izin.akun ? akun : [],   // password tidak pernah dikirim ke browser
    url: admin ? ss_().getUrl() : ''
  };
}

/* ---------- data mahasiswa (admin dan dosen) ---------- */
// satu baris = satu mahasiswa pada satu matakuliah
function mahasiswa_() {
  if (!ss_().getSheetByName('Mahasiswa')) return [];
  return tabel_('Mahasiswa').rows.map(r => ({baris: r.baris, nama: r.get('nama'), npm: r.get('npm'), kelas: r.get('kelas'),
    matakuliah: r.get('matakuliah'), prodi: r.get('Prodi').replace(/^D3 Teknik/i, 'D3 - Teknik'), sks: r.get('sks'), status: r.get('status') || 'AKTIF',
    semester: r.get('Semester'), tahun: r.get('Tahun Akademik'), akun: r.get('akun') || r.get('dosen')}));
}
// hanya data tab Mahasiswa pada semester dan tahun akademik aktif
function mhsAktif_() {
  const a = aktif_(), sama = (x, y) => x.toLowerCase() === y.toLowerCase();
  return a ? mahasiswa_().filter(m => sama(m.semester, a.semester) && m.tahun === a.tahun) : [];
}

// Jalankan SATU KALI dari editor: baris tab Mahasiswa yang belum punya semester diisi dengan semester aktif
function isiSemesterMahasiswa() {
  const a = aktif_();
  if (!a) throw new Error('Belum ada semester aktif.');
  kunci_(() => {
    siapkanKolomAkun_();
    mahasiswa_().filter(m => !m.semester && !m.tahun)
      .forEach(m => isi_('Mahasiswa', m.baris, {'Semester': a.semester, 'Tahun Akademik': a.tahun}));
  });
}
const kelasDari_ = (npm, daftar) => npm ? [...new Set(daftar.filter(m => m.npm === npm && m.kelas).map(m => m.kelas))].join(', ') : '';
const rapi_ = t => String(t || '').replace(/\s+/g, ' ').trim().toLowerCase();
const sama_ = (m, k) => m.npm === String(k.npm).trim() && rapi_(m.matakuliah) === rapi_(k.matakuliah);

// pemilik data = username di kolom I "akun"
const milik_ = (m, s) => s.peran === 'admin' || rapi_(m.akun) === rapi_(s.u);

// memastikan kolom "akun" ada di kolom I; kolom lain hanya bergeser, isinya tetap
function siapkanKolomAkun_() {
  if (!ss_().getSheetByName('Mahasiswa')) ss_().insertSheet('Mahasiswa');
  const s = sheet_('Mahasiswa');
  if (s.getMaxColumns() < 10) s.insertColumnsAfter(s.getMaxColumns(), 10 - s.getMaxColumns());
  const head = tabel_('Mahasiswa').head.map(h => h.trim().toLowerCase());
  let j = head.indexOf('akun') + 1;
  if (!j) {   // kolom "dosen" dari versi sebelumnya dipakai ulang
    j = head.indexOf('dosen') + 1;
    if (j) s.getRange(1, j).setValue('akun');
  }
  if (!j) {
    if (head[8]) s.insertColumnBefore(9);
    s.getRange(1, 9).setValue('akun');
  } else if (j !== 9) s.moveColumns(s.getRange(1, j), j < 9 ? 10 : 9);
  pastikanKolom_('Mahasiswa', SEED.Mahasiswa[0]);
}

// Jalankan SATU KALI dari editor. Membuat kolom I "akun", lalu mengisi data lama yang belum punya pemilik.
function isiAkunMahasiswa() {
  const USERNAME = '';   // username dosen pemilik data lama; kosongkan jika hanya ingin membuat kolom
  const x = USERNAME && akun_(USERNAME);
  if (USERNAME && (!x || peranDari_(x.get('username'), x.get('role')) !== 'dosen')) throw new Error('USERNAME harus akun dosen.');
  kunci_(() => {
    siapkanKolomAkun_();
    if (x) mahasiswa_().filter(m => !m.akun).forEach(m => isi_('Mahasiswa', m.baris, {akun: x.get('username')}));
  });
}

// lama = {npm, matakuliah} saat mengubah data, null saat menambah
function simpanMahasiswa(sid, f, lama) {
  const s = sesi_(sid, 'mahasiswa');
  const simpanan = tulisMahasiswa_(s, f, lama);
  return Object.assign(dataAdmin(sid), {simpanan});
}

function tulisMahasiswa_(s, f, lama) {
  const d = {};
  ['nama', 'npm', 'kelas', 'matakuliah', 'prodi', 'sks', 'status'].forEach(k => d[k] = String(f[k] || '').trim().slice(0, 80));
  if (!/^\d{5,11}$/.test(d.npm)) throw new Error('NPM harus 5-11 angka.');
  // nama selalu diambil dari sheet Users
  const akun = tabel_('Users').rows.find(r => r.get('nidn/npm') === d.npm && peranDari_(r.get('username'), r.get('role')) === 'mahasiswa');
  if (!akun) throw new Error('NPM tidak ditemukan di sheet Users.');
  d.nama = akun.get('nama');
  if (!d.nama || !d.kelas || !d.matakuliah) throw new Error('Nama, kelas, dan matakuliah wajib diisi.');
  d.prodi = d.prodi.replace(/[,\s]+/g, ' ').trim();   // koma dipakai sebagai pemisah daftar prodi
  if (!d.prodi) throw new Error('Prodi wajib diisi.');
  if (!/^[234]$/.test(d.sks)) throw new Error('SKS harus 2, 3, atau 4.');
  if (!/^0[123]$/.test(d.kelas)) throw new Error('Kelas harus 01, 02, atau 03.');
  d.status = d.status === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';
  // dosen selalu menjadi pemilik datanya sendiri; Admin memilih dosennya
  if (s.peran === 'admin') {
    const dosen = akun_(String(f.akun || '').trim());
    if (!dosen || (!s.bebas && peranDari_(dosen.get('username'), dosen.get('role')) !== 'dosen')) throw new Error('Pilih dosen pengampu.');
    d.akun = dosen.get('username');
  } else d.akun = s.u;
  const a = aktif_();
  if (!a) throw new Error('Belum ada semester aktif.');
  return kunci_(() => {
    siapkanKolomAkun_();
    const daftar = mhsAktif_(), x = daftar.find(m => milik_(m, s) && sama_(m, lama || d));
    if (lama && !x) throw new Error('Data tidak ditemukan. Muat ulang halaman.');
    if (daftar.some(m => sama_(m, d) && (!x || m.baris !== x.baris))) throw new Error('Data anda sudah ada');
    // satu NPM hanya boleh tersimpan pada satu Prodi
    const bedaProdi = daftar.filter(m => m.npm === d.npm && m.prodi && rapi_(m.prodi) !== rapi_(prodi_(d.prodi)) && (!x || m.baris !== x.baris));
    // Admin yang mengubah Prodi memperbaiki semua baris mahasiswa tersebut sekaligus
    if (bedaProdi.length && x && s.peran === 'admin') bedaProdi.forEach(m => isi_('Mahasiswa', m.baris, {prodi: d.prodi}));
    else if (bedaProdi.length) throw new Error('Data anda sudah ada' + (s.bebas ? '' : ' pada Prodi ' + bedaProdi[0].prodi));
    if (!x) { tambah_('Mahasiswa', Object.assign({'Semester': a.semester, 'Tahun Akademik': a.tahun}, d)); return 'baru'; }
    if (Object.keys(d).every(k => x[k] === d[k])) return 'sama';
    isi_('Mahasiswa', x.baris, d);
    return 'update';
  });
}

function hapusMahasiswa(sid, kunci) {
  const s = sesi_(sid, 'mahasiswa');
  kunci_(() => {
    const x = mhsAktif_().find(m => milik_(m, s) && sama_(m, kunci));
    if (!x) throw new Error('Data tidak ditemukan. Muat ulang halaman.');
    sheet_('Mahasiswa').deleteRow(x.baris);
  });
  return dataAdmin(sid);
}

/* ---------- set semester (khusus admin) ---------- */
const TAB_SEMESTER = 'Set Semester';
function semester_() {
  if (!ss_().getSheetByName(TAB_SEMESTER)) return [];
  return tabel_(TAB_SEMESTER).rows.map(r => ({baris: r.baris, semester: r.get('Semester'),
    tahun: r.get('Tahun Akademik'), aktif: r.get('Aktif').toUpperCase() === 'YA'}));
}

// aksi: 'tambah', 'aktifkan', 'nonaktifkan', atau 'hapus'. Hanya satu semester yang aktif.
function aturSemester(sid, aksi, semester, tahun) {
  sesi_(sid, 'semester');
  const th = String(tahun).trim().match(/^(\d{4})\/(\d{4})$/);
  if (aksi === 'tambah') {
    if (['Ganjil', 'Genap'].indexOf(semester) < 0) throw new Error('Semester harus Ganjil atau Genap.');
    if (!th || Number(th[2]) !== Number(th[1]) + 1) throw new Error('Tahun akademik ditulis seperti 2026/2027.');
  }
  kunci_(() => {
    if (!ss_().getSheetByName(TAB_SEMESTER)) ss_().insertSheet(TAB_SEMESTER);
    pastikanKolom_(TAB_SEMESTER, SEED[TAB_SEMESTER][0]);
    const daftar = semester_();
    const x = daftar.find(d => d.semester === semester && d.tahun === String(tahun).trim());
    if (aksi === 'tambah') {
      if (x) throw new Error('Semester tersebut sudah ada.');
      tambah_(TAB_SEMESTER, {'Semester': semester, 'Tahun Akademik': String(tahun).trim(), 'Aktif': daftar.length ? 'TIDAK' : 'YA'});
    } else {
      if (!x) throw new Error('Semester tidak ditemukan.');
      if (aksi === 'hapus') sheet_(TAB_SEMESTER).deleteRow(x.baris);
      else if (aksi === 'nonaktifkan') isi_(TAB_SEMESTER, x.baris, {'Aktif': 'TIDAK'});
      else if (aksi === 'aktifkan') daftar.forEach(d => isi_(TAB_SEMESTER, d.baris, {'Aktif': d.baris === x.baris ? 'YA' : 'TIDAK'}));
    }
  });
  return dataAdmin(sid);
}

/* ---------- administrasi akun (khusus admin) ---------- */
function simpanAkun(sid, f) {
  const s = sesi_(sid, 'akun');
  const u = String(f.username).trim(), nama = String(f.nama).trim().slice(0, 80), p = String(f.password || '');
  const npm = String(f.npm || '').trim();
  if (npm && !/^\d{5,20}$/.test(npm)) throw new Error('NPM/NIDN harus 5-20 angka.');
  if (!nama) throw new Error('Nama wajib diisi.');
  if (['admin', 'dosen', 'mahasiswa'].indexOf(f.role) < 0) throw new Error('Role tidak dikenal.');
  if (p && (p.length < 4 || p.length > 50 || /^[=+\-@']/.test(p))) throw new Error('Password 4-50 karakter dan tidak diawali = + - @ atau tanda petik.');
  kunci_(() => {
    pastikanKolom_('Users', SEED.Users[0]);
    const x = akun_(u), status = f.aktif ? 'AKTIF' : 'NONAKTIF';
    if (f.baru) {
      if (!/^[A-Za-z0-9][A-Za-z0-9._@-]{2,49}$/.test(u)) throw new Error('Username 3-50 karakter: huruf, angka, titik, garis, atau @.');
      if (x || u.toLowerCase() === 'admin') throw new Error('Username sudah digunakan.');
      if (!p) throw new Error('Password wajib diisi untuk akun baru.');
      tambah_('Users', {username: u, password: p, nama, 'nidn/npm': npm, role: f.role, status});
    } else {
      if (!x) throw new Error('Akun tidak ditemukan.');
      if (u.toLowerCase() === s.u.toLowerCase() && (f.role !== 'admin' || !f.aktif))
        throw new Error('Anda tidak bisa menurunkan role atau menonaktifkan akun sendiri.');
      const ubah = {nama, 'nidn/npm': npm, role: f.role, status};
      if (p) ubah.password = p;
      isi_('Users', x.baris, ubah);
    }
  });
  return dataAdmin(sid);
}

function hapusAkun(sid, username) {
  const s = sesi_(sid, 'akun');
  if (String(username).toLowerCase() === s.u.toLowerCase()) throw new Error('Anda tidak bisa menghapus akun sendiri.');
  kunci_(() => {
    const x = akun_(String(username));
    if (!x) return;
    sheet_('Users').deleteRow(x.baris);
    props_().deleteProperty('u_' + x.get('username'));
  });
  return dataAdmin(sid);
}

function atur_(kunci, nilai, akun) {
  if (akun) pastikanKolom_('Pengaturan', ['akun']);
  const isi = akun ? {nilai, akun} : {nilai};
  const r = tabel_('Pengaturan').rows.find(x => x.get('kunci') === kunci);
  if (r) isi_('Pengaturan', r.baris, isi);
  else tambah_('Pengaturan', Object.assign({kunci}, isi));
}

// menandai matakuliah yang dibuka beserta dosen pembukanya, lalu mencatatnya di sheet Pengaturan
function bukaMk_(s, pilih) {
  siapkanMk_();
  // Dosen hanya mengubah matakuliah yang boleh ia atur; pilihan Dosen lain tidak ikut tertutup
  mk_().filter(m => bolehBuka_(m, s)).forEach(m => {
    const dipilih = pilih.some(p => samaMk_(m, p));
    const dosen = !dipilih ? '' : m.dibuka && m.dosen ? m.dosen : s.peran === 'dosen' ? s.u : '';
    isi_('Matakuliah', m.baris, {Dibuka: dipilih ? 'YA' : '', Dosen: dosen});
  });
  const buka = mk_().filter(m => m.dibuka);
  ['matakuliah', 'sks', 'prodi'].forEach(k =>
    atur_(k, buka.map(m => k === 'matakuliah' ? m.nama : m[k]).join(', '), s.u));
}

// dosen pengampu: pembuka ujian; jika dibuka Admin, pemilik soal matakuliah tersebut
function pengampu_(m, users, soal) {
  const cari = u => u && users.find(r => rapi_(r.get('username')) === rapi_(u));
  const dosen = u => { const x = cari(u); return x && peranDari_(x.get('username'), x.get('role')) === 'dosen' ? x : null; };
  let x = dosen(m.dosen) || dosen(m.akun);
  soal.forEach(q => { if (!x && rapi_(q.category) === rapi_(m.nama)) x = dosen(q.akun); });
  return x || users.find(r => peranDari_(r.get('username'), r.get('role')) === 'admin') || null;
}

function simpanPengaturan(sid, f) {
  const s = sesi_(sid, 'pengaturan');
  if (!String(f.name).trim() || !String(f.code).trim()) throw new Error('Nama dan kode ujian wajib diisi.');
  if (!(Number(f.duration) >= 1 && Number(f.duration) <= 300)) throw new Error('Durasi harus 1-300 menit.');
  // ditolak juga di server jika soal belum ada
  const bank = soalMilik_(soal_(), s);
  if (!bank.length || (f.matakuliah || []).some(m => !bank.some(q => rapi_(q.category) === rapi_(m.nama))))
    throw new Error('Belum ada soal. Upload soal dulu di menu Bank Soal.');
  kunci_(() => {
    atur_('nama_ujian', String(f.name).trim(), s.u);
    atur_('deskripsi', String(f.description).trim(), s.u);
    atur_('menit', Math.round(Number(f.duration)), s.u);
    atur_('kode', String(f.code).trim(), s.u);
    atur_('daftar', f.register ? 'BUKA' : 'TUTUP', s.u);
    if (Array.isArray(f.matakuliah)) bukaMk_(s, f.matakuliah);
    if (f.paket) {
      const paket = paket_();   // matakuliah lain tidak diubah
      Object.keys(f.paket).forEach(mk => {
        const p = f.paket[mk], n = Math.floor(Number(p.n));
        if (n >= 1) paket[rapi_(mk)] = {n, seed: String(p.seed || ''), acak: !!p.acak};
      });
      atur_('paket_soal', JSON.stringify(paket), s.u);
    }
  });
  return dataAdmin(sid);
}

function kodeBaru(sid) {
  const s = sesi_(sid, 'pengaturan');
  const huruf = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // tanpa 0/O dan 1/I agar tidak tertukar
  let kode = '';
  for (let i = 0; i < 6; i++) kode += huruf.charAt(Math.floor(Math.random() * huruf.length));
  kunci_(() => atur_('kode', kode, s.u));
  return dataAdmin(sid);
}

// semua state ujian yang sedang berjalan pada semester aktif: {username: state}
function berjalan_() {
  const a = aktif_(), semua = props_().getProperties(), hasil = {};
  Object.keys(semua).filter(k => k.indexOf('u_') === 0).forEach(k => {
    const st = JSON.parse(semua[k]);
    if (a && st.semester === a.semester && st.tahun === a.tahun) hasil[k.slice(2)] = st;
  });
  return hasil;
}

// data halaman Live Sesi Ujian
function dataLive(sid) {
  kirimKedaluwarsa_();
  const s = sesi_(sid, 'hasil'), admin = s.peran === 'admin', c = cfg_();
  // matakuliah yang sedang dibuka; Dosen hanya miliknya
  const dibuka = mk_().filter(m => m.dibuka && (admin || mkSendiri_(m, s) || rapi_(m.dosen) === rapi_(s.u)));
  const buka = dibuka.map(m => rapi_(m.nama));
  if (c.status !== 'AKTIF' || (!admin && !buka.length)) return {tutup: true, daftar: []};
  const jalan = berjalan_(), mhs = mhsAktif_(), users = tabel_('Users').rows;
  const dosen = (npm, mk) => {
    const m = mhs.find(x => x.npm === npm && rapi_(x.matakuliah) === rapi_(mk) && milik_(x, s));
    const u = m && users.find(r => rapi_(r.get('username')) === rapi_(m.akun));
    return u ? u.get('nama') : (m && m.akun) || '';
  };
  const kelasMk = (npm, mk) => {
    const m = mhs.find(x => x.npm === npm && rapi_(x.matakuliah) === rapi_(mk) && milik_(x, s));
    return m ? m.kelas : kelasDari_(npm, mhs);
  };
  const daftar = [], sedang = {};
  Object.keys(jalan).forEach(u => {
    const st = jalan[u], x = users.find(r => r.get('username') === u), npm = x ? x.get('nidn/npm') : '';
    const diampu = mkDiampu_(s, npm, mhs);
    const soal = soalUjian_(st, npm).filter(q => admin || diampu.indexOf(rapi_(q.category)) >= 0);
    const sisa = Math.max(0, st.akhir - Date.now());
    [...new Set(soal.map(q => q.category))].forEach(mk => {
      const bagian = soal.filter(q => q.category === mk);
      let dijawab = 0, skor = 0;
      bagian.forEach(q => {
        const o = q.options.find(o => o.label === st.jawab[q.id]);
        if (o) { dijawab++; skor += o.score; }
      });
      sedang[npm + '|' + rapi_(mk)] = true;
      daftar.push({matakuliah: mk, dosen: dosen(npm, mk), nama: (x && x.get('nama')) || u, npm, kelas: kelasMk(npm, mk),
        total: bagian.length, dijawab, skor: bulat_(skor), sisa, status: sisa ? 'Mengerjakan' : 'Waktu habis'});
    });
  });
  // mahasiswa yang sudah mengisi formulir pada matakuliah yang dibuka
  const hasil = hasilUntuk_(s, false), paket = paket_(c);
  mhs.filter(m => milik_(m, s) && dibuka.some(k => rapi_(k.nama) === rapi_(m.matakuliah)
    && (!admin || !k.dosen || rapi_(k.dosen) === rapi_(m.akun))) && m.status.toUpperCase() !== 'NONAKTIF').forEach(m => {
    const kunci = m.npm + '|' + rapi_(m.matakuliah);
    if (sedang[kunci]) return;
    sedang[kunci] = true;   // satu baris per mahasiswa per matakuliah
    const lama = hasil.filter(r => r.npm === m.npm && sudahUjian_(r, m.matakuliah)).pop();
    // sudah ujian dengan kode lain (sesi sebelumnya): tidak ditampilkan
    if (lama && String(lama.kode).toUpperCase() !== c.kode.toUpperCase()) return;
    const mk = lama ? Object.keys(lama.categoryScores).find(k => rapi_(k) === rapi_(m.matakuliah)) : null;
    const h = (mk && lama.hitung[mk]) || {jumlah: (paket[rapi_(m.matakuliah)] || {}).n || 0, dijawab: 0};
    daftar.push({matakuliah: m.matakuliah, dosen: dosen(m.npm, m.matakuliah), nama: m.nama, npm: m.npm, kelas: m.kelas,
      total: h.jumlah, dijawab: h.dijawab, skor: mk ? lama.categoryScores[mk] : null, sisa: 0, status: lama ? 'Selesai' : 'Belum mulai'});
  });
  const nilai = p => p.skor == null ? -1 : p.skor;
  // matakuliah yang sedang dibuka beserta kelas dari mahasiswa yang terdaftar
  const info = dibuka.map(k => ({nama: k.nama, prodi: k.prodi,
    kelas: [...new Set(mhs.filter(m => milik_(m, s) && rapi_(m.matakuliah) === rapi_(k.nama) && (!admin || !k.dosen || rapi_(k.dosen) === rapi_(m.akun)))
      .map(m => m.kelas).filter(Boolean))].sort().join(', ')}));
  return {versi: 2, dibuka: info, kode: c.kode, daftar: daftar.sort((a, b) => a.matakuliah.localeCompare(b.matakuliah) || a.dosen.localeCompare(b.dosen) || String(a.kelas).localeCompare(String(b.kelas), 'id', {numeric: true})
    || nilai(b) - nilai(a) || b.dijawab - a.dijawab || String(a.npm).localeCompare(String(b.npm)))};
}

function ubahStatus(sid, aktif, pilih) {
  const s = sesi_(sid, 'pengaturan');
  kunci_(() => {
    if (aktif) {
      if (!mk_().some(m => bolehBuka_(m, s) && (pilih || []).some(p => samaMk_(m, p)))) throw new Error('Pilih minimal satu matakuliah.');
      bukaMk_(s, pilih);
    } else if (s.peran === 'dosen') {
      bukaMk_(s, []);   // Dosen hanya menutup matakuliahnya sendiri
      if (mk_().some(m => m.dibuka)) return;
    }
    atur_('status', aktif ? 'AKTIF' : 'TUTUP', s.u);
  });
  return dataAdmin(sid);
}

function baris_(q, id) {
  const o = {id, subtes: q.category, soal: q.text};
  HURUF.forEach((h, i) => { o[h] = q.options[i].text; o['skor_' + h] = Number(q.options[i].score) || 0; });
  // untuk Spreadsheet yang masih memakai kolom "kunci"
  const skor = q.options.map(x => Number(x.score) || 0), positif = skor.filter(v => v > 0).length;
  const maks = Math.max.apply(null, skor);
  // tab tanpa kolom skor_A menyimpan seluruh bobot di kolom kunci
  o.kunci = kolom_(tabel_('Soal').head, 'skor_A') >= 0 ? HURUF.filter((h, i) => skor[i] === maks).join(',')
    : positif === 1 && maks === 5 ? HURUF[skor.indexOf(5)] : skor.join(',');
  o['jumlah skor'] = skor.reduce((a, b) => a + b, 0);
  o.akun = q.akun || '';
  o.nama_ujian = q.ujian || '';
  o.Semester = q.semester || '';
  o['Tahun Akademik'] = q.tahun || '';
  return o;
}

// Jalankan SATU KALI dari editor untuk mengisi kolom "kunci jawaban" dan "jumlah skor" pada soal lama
function isiKunciSoal() {
  kunci_(() => soal_().forEach(q => {
    const o = baris_(q, q.id);
    isi_('Soal', q.baris, {kunci: o.kunci, 'jumlah skor': o['jumlah skor']});
  }));
}

function cekSoal_(q) {
  return q && String(q.text).trim() && q.category && q.options && q.options.length === 5 &&
    q.options.every(o => String(o.text).trim()) && q.options.some(o => Number(o.score) > 0);
}

const siapkanKolomSoal_ = () => {
  const lama = kolom_(tabel_('Soal').head, 'kunci') >= 0 && kolom_(tabel_('Soal').head, 'skor_A') < 0;
  pastikanKolom_('Soal', ['id', 'subtes', 'soal'].concat(HURUF, lama ? [] : HURUF.map(h => 'skor_' + h), ['akun', 'nama_ujian', 'Semester', 'Tahun Akademik']));
};

function simpanSoal(sid, q) {
  const s = sesi_(sid, 'bank_soal');
  if (!cekSoal_(q)) throw new Error('Soal belum lengkap atau belum ada jawaban bernilai.');
  kunci_(() => {
    siapkanKolomSoal_();
    const lama = q.id && soalMilik_(soal_(), s).find(x => x.id === q.id);
    if (q.id && !lama) throw new Error('Soal tidak ditemukan di Bank Soal Anda.');
    // pemilik tidak berubah saat diedit; soal baru milik pengunggahnya
    q.akun = lama ? lama.akun : s.u;
    const a = aktif_() || {};
    q.ujian = q.ujian != null ? q.ujian : (lama ? lama.ujian : '');
    q.semester = lama ? lama.semester : a.semester;
    q.tahun = lama ? lama.tahun : a.tahun;
    const id = lama && !/^baris/.test(lama.id) ? lama.id : 's' + (nomorSoal_() + 1);
    if (lama) isi_('Soal', lama.baris, baris_(q, id));
    else tambah_('Soal', baris_(q, id));
  });
  return dataAdmin(sid);
}

// Upload bank soal: daftar = [{category, text, options: [{text, score}]}]
function imporSoal(sid, daftar) {
  const s = sesi_(sid, 'bank_soal');
  if (!daftar || !daftar.length) throw new Error('Tidak ada soal untuk diimpor.');
  if (daftar.length > 500) throw new Error('Maksimal 500 soal sekali unggah.');
  const kunciTeks = q => ([q.ujian, q.semester, q.tahun, q.text].join('|') + '|' + q.options.map(o => o.text).join('|')).toLowerCase().replace(/\s+/g, ' ').trim();
  let masuk = 0, dobel = 0, tidakLengkap = 0;
  kunci_(() => {
    siapkanKolomSoal_();
    const sudah = new Set(soal_().filter(q => rapi_(q.akun) === rapi_(s.u)).map(kunciTeks)), kode = kategori_().map(k => k.kode), baru = [];
    let n = nomorSoal_();
    daftar.forEach(q => {
      if (!cekSoal_(q)) { tidakLengkap++; return; }
      const mk = String(q.category).trim().slice(0, 80);
      q.category = kode.find(c => c.toLowerCase() === mk.toLowerCase()) || namaKat_(mk);
      const a = aktif_() || {};
      q.semester = a.semester || '';
      q.tahun = a.tahun || '';
      q.ujian = q.ujian || '';
      const k = kunciTeks(q);
      if (sudah.has(k)) { dobel++; return; }
      sudah.add(k);
      q.akun = s.u;
      baru.push(baris_(q, 's' + (++n)));
    });
    tambahBanyak_('Soal', baru);
    masuk = baru.length;
  });
  return Object.assign(dataAdmin(sid), {impor: {masuk, dobel, tidakLengkap}});
}

function hapusSoal(sid, id) {
  const s = sesi_(sid, 'bank_soal');
  kunci_(() => {
    const q = soalMilik_(soal_(), s).find(x => x.id === id);
    if (!q) throw new Error('Soal tidak ditemukan di Bank Soal Anda.');
    sheet_('Soal').deleteRow(q.baris);
  });
  return dataAdmin(sid);
}

// hapus banyak soal sekaligus; hanya soal milik sendiri (Admin: semua)
// mengganti Nama Ujian pada banyak soal sekaligus
function aturUjianSoal(sid, ids, ujian) {
  const s = sesi_(sid, 'bank_soal');
  if (['', 'Quis', 'Tugas', 'Ujian Tengah Semester', 'Ujian Akhir Semester'].indexOf(ujian) < 0) throw new Error('Nama Ujian tidak dikenal.');
  kunci_(() => {
    siapkanKolomSoal_();
    soalMilik_(soal_(), s).filter(q => ids.indexOf(q.id) >= 0).forEach(q => isi_('Soal', q.baris, {nama_ujian: ujian}));
  });
  return dataAdmin(sid);
}

function hapusBanyakSoal(sid, ids) {
  const s = sesi_(sid, 'bank_soal');
  kunci_(() => soalMilik_(soal_(), s).filter(q => ids.indexOf(q.id) >= 0)
    .sort((a, b) => b.baris - a.baris)   // dari bawah agar nomor baris tidak bergeser
    .forEach(q => sheet_('Soal').deleteRow(q.baris)));
  return dataAdmin(sid);
}

// Jalankan SATU KALI dari editor: soal lama yang belum punya pemilik diberikan ke satu dosen
function isiAkunSoal() {
  const USERNAME = '';   // isi username dosen pemilik soal lama
  const x = USERNAME && akun_(USERNAME);
  if (!x || peranDari_(x.get('username'), x.get('role')) !== 'dosen') throw new Error('Isi USERNAME dengan akun dosen.');
  kunci_(() => {
    siapkanKolomSoal_();
    soal_().filter(q => !q.akun).forEach(q => isi_('Soal', q.baris, {akun: x.get('username')}));
  });
}

// hasil semester aktif, dilengkapi NPM dan kelas
// data mahasiswa beserta nilainya di semua semester; Dosen hanya miliknya
function cekStatus(sid) {
  kirimKedaluwarsa_();
  const s = sesi_(sid, 'hasil'), users = tabel_('Users').rows, kat = kategori_();
  const hasil = hasil_().map(r => {
    const x = users.find(a => a.get('username') === r.username);
    r.npm = (x && x.get('nidn/npm')) || r.npm;
    return r;
  });
  return mahasiswa_().filter(m => milik_(m, s)).map(m => ({
    nama: m.nama, npm: m.npm, kelas: m.kelas, matakuliah: m.matakuliah, prodi: m.prodi, sks: m.sks,
    status: m.status, semester: m.semester, tahun: m.tahun,
    nilai: hasil.filter(r => r.npm === m.npm && r.semester === m.semester && r.tahun === m.tahun).reduce((d, r) => {
      const k = Object.keys(r.categoryScores).find(k => rapi_(k) === rapi_(m.matakuliah));
      if (!k) return d;
      const a = kat.find(x => x.kode === k);
      return d.concat({ujian: r.ujian, skor: r.categoryScores[k], mulai: r.startTime, durasi: r.duration,
        lulus: r.categoryScores[k] >= Math.ceil((r.maksimum[k] || 0) * (a ? a.ambang / a.acuan : 0.6))});
    }, [])
  }));
}

function dataHasil(sid) {
  kirimKedaluwarsa_();
  return hasilUntuk_(sesi_(sid, 'hasil'));
}

// rincian soal, jawaban, kunci, dan skor milik satu mahasiswa
function detailHasil(sid, username, mk0, semester, tahun) {
  kirimKedaluwarsa_();
  const s = sesi_(sid, 'hasil');
  if (!hasilUntuk_(s).some(r => r.username === username)) return {rekam: false, daftar: []};
  const mk = s.peran === 'admin' ? null : mkDiampu_(s, akun_(username) ? akun_(username).get('nidn/npm') : '', mhsAktif_());
  const semua = barisHasil_(username, semester ? {semester, tahun} : null), baris = semua.filter(r => r.get('matakuliah') === mk0).pop() || semua.pop(), soal = soal_();
  if (!baris) return {rekam: false, daftar: []};
  const teks = (q, huruf) => !q || !huruf ? '' : huruf.split(',').map(h => q.options[HURUF.indexOf(h)].text).join(' / ');
  const rekam = !!baris.get('jawaban');
  // hasil lama tanpa rekaman: semua soal di Bank Soal ditampilkan beserta kuncinya
  const data = (rekam ? JSON.parse(baris.get('jawaban')) : soal.map(q => {
    const maks = Math.max.apply(null, q.options.map(o => o.score));
    return [q.id, '', q.options.filter(o => o.score === maks).map(o => o.label).join(','), null, q.category];
  })).filter(d => !mk || mk.indexOf(rapi_(d[4])) >= 0);
  return {rekam, daftar: data.map(d => {
    const q = soal.find(x => x.id === d[0]);
    return {text: q ? q.text : '(Soal sudah dihapus dari Bank Soal)', category: d[4] || (q ? q.category : ''),
      jawab: d[1], jawabTeks: teks(q, d[1]), kunci: d[2], kunciTeks: teks(q, d[2]), skor: d[3] == null ? null : bulat_(d[3])};
  })};
}

function resetHasil(sid, username, mk) {
  const s = sesi_(sid, 'hasil');
  if (s.peran !== 'admin' && !hasilUntuk_(s).some(r => r.username === username && r.matakuliah === mk))
    throw new Error('Peserta ini bukan mahasiswa Anda.');
  kunci_(() => {
    if (!aktif_()) throw new Error('Belum ada semester aktif.');
    barisHasil_(username).filter(r => r.get('matakuliah') === mk).reverse()
      .forEach(r => sheet_('Hasil').deleteRow(r.baris));
    const st = JSON.parse(props_().getProperty('u_' + username) || 'null');
    if (st && st.mk === mk) props_().deleteProperty('u_' + username);
  });
  return dataAdmin(sid);
}
