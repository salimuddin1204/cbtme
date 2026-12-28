/**
 * TAMBAHAN: Jumlah soal yang diujikan, acak soal per peserta, hapus banyak soal.
 * Buat file baru "Tambahan.gs" di proyek Apps Script, tempel seluruh isi ini.
 * Memakai fungsi yang sudah ada di Code.gs: dataAdmin, profil, mulai, hapusSoal.
 */
function bacaAturSoal_() {
  var v = PropertiesService.getScriptProperties().getProperty('ATUR_SOAL');
  var a = v ? JSON.parse(v) : {};
  return { acak: a.acak !== false, jumlah: a.jumlah || {} };
}

function ambilAturSoal(sid) {
  profil(sid); // memastikan sesi masih berlaku
  return bacaAturSoal_();
}

function aturSoal(sid, data) {
  if (!dataAdmin(sid).izin.pengaturan) throw new Error('Tidak punya akses pengaturan.');
  var kunci = LockService.getScriptLock();
  kunci.waitLock(10000);
  try {
    var a = bacaAturSoal_();
    a.acak = !!data.acak;
    Object.keys(data.jumlah || {}).forEach(function (mk) {
      var n = parseInt(data.jumlah[mk], 10);
      if (n > 0) a.jumlah[mk] = n; else delete a.jumlah[mk]; // kosong = semua soal
    });
    PropertiesService.getScriptProperties().setProperty('ATUR_SOAL', JSON.stringify(a));
    return a;
  } finally {
    kunci.releaseLock();
  }
}

// Urutan "acak" yang tetap untuk satu peserta, sehingga soal tidak berubah saat refresh
function nomorAcak_(teks) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, teks, Utilities.Charset.UTF_8));
}

function mulaiAcak(sid, kode, mk) {
  var d = mulai(sid, kode, mk);
  var a = bacaAturSoal_();
  var user = profil(sid).username;
  var grup = {}, urut = [];
  d.soal.forEach(function (q) {
    if (!grup[q.category]) { grup[q.category] = []; urut.push(q.category); }
    grup[q.category].push(q);
  });
  var hasil = [];
  urut.forEach(function (kat) {
    var daftar = grup[kat];
    if (a.acak) {
      daftar = daftar
        .map(function (q) { return { q: q, k: nomorAcak_(user + '|' + q.id) }; })
        .sort(function (x, y) { return x.k < y.k ? -1 : x.k > y.k ? 1 : 0; })
        .map(function (x) { return x.q; });
    }
    var n = a.jumlah[kat];
    hasil = hasil.concat(n ? daftar.slice(0, n) : daftar);
  });
  d.soal = hasil;
  return d;
}

function hapusBanyakSoal(sid, ids) {
  ids.forEach(function (id) { hapusSoal(sid, id); });
  return dataAdmin(sid);
}