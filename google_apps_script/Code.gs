/**
 * Simulasi Biaya Pengujian: backend Google Apps Script di atas Google Sheets.
 * Cara pasang: lihat SETUP.md.
 *
 * Script Properties:
 *   SHEET_ID          ID Google Sheet penyimpan data
 *   GOOGLE_CLIENT_ID  OAuth Client ID (sama dengan yang ada di index.html)
 *
 * Akses:
 *   Viewer      tanpa login: membaca tarif (doGet) dan mengirim catatan pemakaian (aksi "catat")
 *   Admin       login Google, mengubah sampel/parameter/tarif
 *   Super Admin Admin + kelola pengguna. Pemilik script selalu Super Admin.
 */

var SHEETS = {
  sampel: ['id', 'nama', 'kategori', 'catatan', 'syarat', 'versi'],
  metode: ['sampel_id', 'param_id', 'parameter', 'keterangan', 'metode', 'satuan', 'harga'],
  pengguna: ['email', 'nama', 'peran', 'aktif'],
  riwayat: ['waktu', 'email', 'aksi', 'sampel', 'rincian'],
  tarif: ['kode', 'nama', 'satuan', 'harga', 'kata_kunci'],
  akses: ['waktu', 'kejadian', 'kunjungan', 'perangkat', 'browser', 'sampel', 'jumlah', 'total', 'rincian']
};
var CACHE_KEY = 'data-publik-2';
var CACHE_DETIK = 300;

/* ---------- permintaan ---------- */

function doGet() {
  try {
    var cache = CacheService.getScriptCache();
    var hit = cache.get(CACHE_KEY);
    if (hit) return json_({ ok: true, data: JSON.parse(hit) });
    // Baca di bawah kunci supaya tidak menangkap data yang sedang setengah ditulis.
    var data = withLock_(function () {
      var fresh = { samples: readSamples_(), tarif: readTarif_() };
      try { cache.put(CACHE_KEY, JSON.stringify(fresh), CACHE_DETIK); } catch (err) { /* lebih dari 100 KB: tanpa cache */ }
      return fresh;
    });
    return json_({ ok: true, data: data });
  } catch (err) {
    return gagal_(err);
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    // Satu-satunya aksi tanpa login: menambah catatan pemakaian.
    if (body.action === 'catat') return json_({ ok: true, data: withLock_(function () { return catatAkses_(body); }) });
    var email = verifyIdToken_(body.idToken);
    if (!email) throw galat_('auth', 'Sesi login habis atau tidak valid. Silakan masuk lagi.');
    var peran = roleOf_(email);
    if (!peran) throw galat_('forbidden', email + ' belum terdaftar sebagai pengelola.');

    var aksi = AKSI_[body.action];
    if (!aksi) throw galat_('invalid', 'Aksi tidak dikenal.');
    if (aksi.super && peran !== 'super') throw galat_('forbidden', 'Hanya Super Admin yang boleh melakukan ini.');

    var user = { email: email, role: peran };
    var run = function () { return aksi.run(body, user); };
    return json_({ ok: true, data: aksi.tulis ? withLock_(run) : run() });
  } catch (err) {
    return gagal_(err);
  }
}

var AKSI_ = {
  me: { run: function (body, user) { return user; } },
  history: { run: function () { return bacaRiwayat_(); } },
  laporan: { run: function (b) { return bacaAkses_(b.dari, b.sampai); } },
  saveSample: { tulis: true, run: function (b, u) { return simpanSampel_(b, u); } },
  deleteSample: { tulis: true, run: function (b, u) { return hapusSampel_(b, u); } },
  seed: { tulis: true, super: true, run: function (b, u) { return isiAwal_(b, u); } },
  users: { super: true, run: function () { return daftarPengguna_(); } },
  saveUser: { tulis: true, super: true, run: function (b, u) { return simpanPengguna_(b, u); } },
  removeUser: { tulis: true, super: true, run: function (b, u) { return hapusPengguna_(b, u); } }
};

/* ---------- akses ---------- */

function cfg_(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

/** Verifikasi ID token lewat endpoint tokeninfo Google. Mengembalikan email atau null. */
function verifyIdToken_(idToken) {
  if (!idToken) return null;
  try {
    var res = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    var info = JSON.parse(res.getContentText());
    var clientId = cfg_('GOOGLE_CLIENT_ID');
    if (!clientId || info.aud !== clientId) return null;
    if (String(info.email_verified) !== 'true') return null;
    return String(info.email).toLowerCase();
  } catch (err) {
    return null;
  }
}

function pemilik_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

/** 'super', 'admin', atau null. */
function roleOf_(email) {
  if (email === pemilik_()) return 'super';
  var u = readRows_('pengguna').filter(function (r) { return String(r.email).toLowerCase() === email; })[0];
  if (!u || u.aktif !== 'ya') return null;
  return u.peran === 'super' || u.peran === 'admin' ? u.peran : null;
}

/* ---------- sheet ---------- */

function spreadsheet_() {
  var id = cfg_('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  var ss = spreadsheet_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readRows_(name) {
  var values = sheet_(name).getDataRange().getValues();
  var head = SHEETS[name];
  return values.slice(1)
    .filter(function (row) { return row.join('') !== ''; })
    .map(function (row) {
      var o = {};
      head.forEach(function (k, i) { o[k] = row[i] === undefined ? '' : row[i]; });
      return o;
    });
}

/** Teks diberi awalan ' supaya tidak pernah dibaca Sheets sebagai rumus, angka, atau tanggal. */
function sel_(v) {
  if (v === null || v === undefined || v === '') return '';
  return typeof v === 'number' ? v : "'" + v;
}

/** Tulis ulang isi sheet. Ditulis dulu baru sisa baris dibersihkan, supaya gagal di tengah tidak mengosongkan data. */
function writeRows_(name, rows) {
  var sh = sheet_(name);
  var head = SHEETS[name];
  var values = rows.map(function (o) { return head.map(function (k) { return sel_(o[k]); }); });
  var lama = sh.getLastRow();
  if (values.length) {
    var perlu = values.length + 1 - sh.getMaxRows();
    if (perlu > 0) sh.insertRowsAfter(sh.getMaxRows(), perlu);
    sh.getRange(2, 1, values.length, head.length).setValues(values);
  }
  var sisa = lama - (values.length + 1);
  if (sisa > 0) sh.getRange(values.length + 2, 1, sisa, head.length).clearContent();
}

/* ---------- data tarif ---------- */

function angka_(v) {
  return v === '' || v === null || isNaN(Number(v)) ? null : Number(v);
}

function readSamples_() {
  var perSampel = {};
  readRows_('metode').forEach(function (r) {
    var params = perSampel[r.sampel_id] || (perSampel[r.sampel_id] = []);
    var p = params.filter(function (x) { return x.id === String(r.param_id); })[0];
    if (!p) params.push(p = { id: String(r.param_id), nama: String(r.parameter), ket: String(r.keterangan), metode: [] });
    p.metode.push({ metode: String(r.metode), qty: angka_(r.satuan) || 1, harga: angka_(r.harga) });
  });
  return readRows_('sampel').map(function (s) {
    return {
      id: String(s.id), nama: String(s.nama), kategori: String(s.kategori), catatan: String(s.catatan),
      syarat: String(s.syarat), versi: angka_(s.versi) || 0, params: perSampel[s.id] || []
    };
  });
}

/**
 * Daftar tarif untuk saran isian pengelola, dibaca dari tab "tarif" (boleh diubah langsung di Sheet).
 * Tab yang belum ada atau kosong diisi dari TARIF_AWAL di bawah.
 * Mengubah tarif di sini TIDAK mengubah harga sampel yang sudah tersimpan.
 */
function readTarif_() {
  if (sheet_('tarif').getLastRow() < 2) {
    writeRows_('tarif', TARIF_AWAL.map(function (r) {
      return { kode: r[0], nama: r[1], satuan: r[2], harga: r[3], kata_kunci: r[4] };
    }));
  }
  return readRows_('tarif').filter(function (r) { return String(r.nama) !== ''; }).map(function (r) {
    return { kode: String(r.kode), nama: String(r.nama), satuan: String(r.satuan), harga: angka_(r.harga), kata_kunci: String(r.kata_kunci) };
  });
}

function teks_(v, label, maks, wajib) {
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (wajib && !s) throw galat_('invalid', label + ' wajib diisi.');
  if (s.length > maks) throw galat_('invalid', label + ' terlalu panjang (maksimal ' + maks + ' karakter).');
  return s;
}

function kode_(v) {
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(String(v))) throw galat_('invalid', 'ID tidak valid.');
  return String(v);
}

function bersihkanSampel_(s) {
  if (!s || !Array.isArray(s.params) || s.params.length > 60) throw galat_('invalid', 'Data sampel tidak lengkap.');
  var dipakai = {};
  return {
    id: kode_(s.id),
    nama: teks_(s.nama, 'Nama sampel', 200, true),
    kategori: teks_(s.kategori, 'Kategori', 80) || 'Lainnya',
    catatan: teks_(s.catatan, 'Keterangan', 300),
    syarat: teks_(s.syarat, 'Syarat sampel', 1000),
    params: s.params.map(function (p) {
      var id = kode_(p.id);
      if (dipakai[id]) throw galat_('invalid', 'ID parameter ganda.');
      dipakai[id] = true;
      if (!Array.isArray(p.metode) || !p.metode.length || p.metode.length > 20) {
        throw galat_('invalid', 'Setiap parameter butuh 1 sampai 20 metode.');
      }
      return {
        id: id,
        nama: teks_(p.nama, 'Nama parameter', 200, true),
        ket: teks_(p.ket, 'Keterangan parameter', 500),
        metode: p.metode.map(function (m) {
          var qty = Number(m.qty);
          var harga = m.harga === null || m.harga === '' || m.harga === undefined ? null : Number(m.harga);
          if (!(qty >= 1 && qty <= 999 && qty % 1 === 0)) throw galat_('invalid', 'Satuan harus bilangan bulat 1 sampai 999.');
          if (harga !== null && !(harga >= 0 && harga <= 1e9 && harga % 1 === 0)) {
            throw galat_('invalid', 'Harga harus bilangan bulat, 0 atau lebih.');
          }
          return { metode: teks_(m.metode, 'Nama metode', 300, true), qty: qty, harga: harga };
        })
      };
    })
  };
}

function barisMetode_(s) {
  var rows = [];
  s.params.forEach(function (p) {
    p.metode.forEach(function (m) {
      rows.push({
        sampel_id: s.id, param_id: p.id, parameter: p.nama, keterangan: p.ket,
        metode: m.metode, satuan: m.qty, harga: m.harga
      });
    });
  });
  return rows;
}

/** Ganti baris milik satu sampel di posisi semula; baris sampel lain dibiarkan. */
function gantiMetode_(id, baru) {
  var rows = readRows_('metode');
  var posisi = -1;
  var lain = rows.filter(function (r, i) {
    if (String(r.sampel_id) !== id) return true;
    if (posisi < 0) posisi = i;
    return false;
  });
  if (posisi < 0) posisi = lain.length;
  Array.prototype.splice.apply(lain, [posisi, 0].concat(baru));
  writeRows_('metode', lain);
}

function cekVersi_(lama, versi) {
  if (!lama || lama.versi !== Number(versi)) {
    throw galat_('conflict', 'Data ini sudah diubah atau dihapus orang lain. Muat ulang sebelum menyimpan.');
  }
}

function simpanSampel_(body, user) {
  var s = bersihkanSampel_(body.sample);
  var semua = readSamples_();
  var lama = semua.filter(function (x) { return x.id === s.id; })[0];
  if (body.versi === null || body.versi === undefined) {
    if (lama) throw galat_('conflict', 'ID sampel sudah dipakai.');
  } else {
    cekVersi_(lama, body.versi);
  }

  var beda = lama ? bedakan_(lama, s) : ['Sampel baru, total ' + total_(s)];
  if (!beda.length) return { samples: semua };
  s.versi = Date.now();

  var rows = readRows_('sampel');
  var i = rows.map(function (r) { return String(r.id); }).indexOf(s.id);
  if (i < 0) rows.push(s); else rows[i] = s;
  gantiMetode_(s.id, barisMetode_(s));
  writeRows_('sampel', rows);
  catat_(user, lama ? 'ubah' : 'tambah', s, beda);
  return selesaiTulis_();
}

function hapusSampel_(body, user) {
  var id = kode_(body.id);
  var lama = readSamples_().filter(function (x) { return x.id === id; })[0];
  cekVersi_(lama, body.versi);
  writeRows_('sampel', readRows_('sampel').filter(function (r) { return String(r.id) !== id; }));
  gantiMetode_(id, []);
  catat_(user, 'hapus', lama, ['Sampel dihapus, total terakhir ' + total_(lama)]);
  return selesaiTulis_();
}

/** Isi pertama kali dari daftar bawaan halaman. Hanya bila sheet masih kosong. */
function isiAwal_(body, user) {
  if (readRows_('sampel').length) throw galat_('conflict', 'Sheet sudah berisi data, pengisian awal dibatalkan.');
  if (!Array.isArray(body.samples) || !body.samples.length || body.samples.length > 500) {
    throw galat_('invalid', 'Data awal kosong atau terlalu banyak.');
  }
  var sekarang = Date.now();
  var bersih = body.samples.map(bersihkanSampel_);
  var metode = [];
  bersih.forEach(function (s) {
    s.versi = sekarang;
    metode = metode.concat(barisMetode_(s));
  });
  writeRows_('metode', metode);
  writeRows_('sampel', bersih);
  catat_(user, 'isi awal', { nama: '(semua)' }, [bersih.length + ' paket sampel dimasukkan']);
  return selesaiTulis_();
}

function selesaiTulis_() {
  CacheService.getScriptCache().remove(CACHE_KEY);
  return { samples: readSamples_() };
}

/* ---------- riwayat ---------- */

function rp_(n) {
  return n === null ? '(belum diisi)' : 'Rp' + String(n).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function total_(s) {
  return rp_(s.params.reduce(function (a, p) {
    return a + p.metode.reduce(function (b, m) { return b + (m.harga || 0) * m.qty; }, 0);
  }, 0));
}

function petaMetode_(s) {
  var peta = {};
  s.params.forEach(function (p) {
    p.metode.forEach(function (m) {
      var key = p.id + ' ' + m.metode;
      while (peta[key]) key += '+';
      peta[key] = { label: p.nama + ' / ' + m.metode, qty: m.qty, harga: m.harga, param: p.nama, ket: p.ket };
    });
  });
  return peta;
}

function bedakan_(lama, baru) {
  var out = [];
  [['nama', 'Nama'], ['kategori', 'Kategori'], ['catatan', 'Keterangan'], ['syarat', 'Syarat']].forEach(function (f) {
    if (lama[f[0]] !== baru[f[0]]) out.push(f[1] + ': "' + lama[f[0]] + '" → "' + baru[f[0]] + '"');
  });
  var a = petaMetode_(lama), b = petaMetode_(baru);
  Object.keys(a).forEach(function (k) {
    if (!b[k]) return out.push('Dihapus: ' + a[k].label + ' (' + rp_(a[k].harga) + ')');
    if (a[k].harga !== b[k].harga) out.push('Harga ' + b[k].label + ': ' + rp_(a[k].harga) + ' → ' + rp_(b[k].harga));
    if (a[k].qty !== b[k].qty) out.push('Satuan ' + b[k].label + ': ' + a[k].qty + ' → ' + b[k].qty);
    if (a[k].param !== b[k].param || a[k].ket !== b[k].ket) out.push('Parameter diubah: ' + a[k].param + ' → ' + b[k].param);
  });
  Object.keys(b).forEach(function (k) {
    if (!a[k]) out.push('Ditambah: ' + b[k].label + ' (' + rp_(b[k].harga) + ')');
  });
  if (!out.length && JSON.stringify(lama.params) !== JSON.stringify(baru.params)) out.push('Urutan parameter diubah');
  return out.filter(function (x, i) { return out.indexOf(x) === i; });
}

function catat_(user, aksi, s, rincian) {
  sheet_('riwayat').appendRow([
    new Date(), sel_(user.email), sel_(aksi), sel_(s.nama + (s.catatan ? ' (' + s.catatan + ')' : '')),
    sel_(rincian.join('\n').slice(0, 5000))
  ]);
}

function bacaRiwayat_() {
  return readRows_('riwayat').slice(-100).reverse().map(function (r) {
    return {
      waktu: r.waktu instanceof Date ? r.waktu.toISOString() : String(r.waktu),
      email: String(r.email), aksi: String(r.aksi), sampel: String(r.sampel), rincian: String(r.rincian)
    };
  });
}

/* ---------- pemakaian halaman ---------- */

/* Yang dicatat tidak memuat nama, email, atau alamat IP pengunjung. */
var KEJADIAN_ = ['buka', 'hitung', 'cetak', 'wa', 'galat'];
var BATAS_CATAT_PER_MENIT = 60;    // siapa pun bisa mengirim catatan, jadi jumlahnya dibatasi
var BATAS_BARIS_AKSES = 50000;
var SELISIH_WIT = 9 * 3600 * 1000; // Jayapura UTC+9, tanpa jam musim panas

function catatAkses_(b) {
  if (KEJADIAN_.indexOf(b.kejadian) < 0 || !/^[A-Za-z0-9]{6,20}$/.test(String(b.kunjungan))) {
    throw galat_('invalid', 'Catatan tidak dikenal.');
  }
  var cache = CacheService.getScriptCache();
  var kunci = 'akses-' + Math.floor(Date.now() / 60000);
  var n = Number(cache.get(kunci) || 0);
  var sh = sheet_('akses');
  if (n >= BATAS_CATAT_PER_MENIT || sh.getLastRow() > BATAS_BARIS_AKSES) return { dicatat: false };
  cache.put(kunci, String(n + 1), 120);

  var pendek = function (v, maks) { return sel_(String(v === null || v === undefined ? '' : v).slice(0, maks)); };
  var bulat = function (v) { var x = Math.round(Number(v)); return v !== undefined && x >= 0 && x <= 1e11 ? x : ''; };
  sh.appendRow([
    new Date(), sel_(b.kejadian), sel_(String(b.kunjungan)), pendek(b.perangkat, 20), pendek(b.browser, 20),
    pendek(b.sampel, 300), bulat(b.jumlah), bulat(b.total), pendek(b.rincian, 500)
  ]);
  return { dicatat: true };
}

/** Catatan pada periode tertentu (tanggal Jayapura, format yyyy-mm-dd). Paling banyak 5000 baris terbaru. */
function bacaAkses_(dari, sampai) {
  var pola = /^\d{4}-\d{2}-\d{2}$/;
  if (!pola.test(dari) || !pola.test(sampai)) throw galat_('invalid', 'Periode tidak valid.');
  var rows = [];
  readRows_('akses').forEach(function (r) {
    var waktu = r.waktu instanceof Date ? r.waktu : new Date(r.waktu);
    if (isNaN(waktu.getTime())) return;
    var hari = new Date(waktu.getTime() + SELISIH_WIT).toISOString().slice(0, 10);
    if (hari < dari || hari > sampai) return;
    rows.push({
      waktu: waktu.toISOString(), kejadian: String(r.kejadian), kunjungan: String(r.kunjungan),
      perangkat: String(r.perangkat), browser: String(r.browser), sampel: String(r.sampel),
      jumlah: angka_(r.jumlah), total: angka_(r.total), rincian: String(r.rincian)
    });
  });
  return { rows: rows.slice(-5000), terpotong: rows.length > 5000 };
}

/* ---------- pengguna ---------- */

function daftarPengguna_() {
  var pemilik = pemilik_();
  var lain = readRows_('pengguna').filter(function (r) { return String(r.email).toLowerCase() !== pemilik; })
    .map(function (r) {
      return { email: String(r.email).toLowerCase(), nama: String(r.nama), peran: String(r.peran), aktif: r.aktif === 'ya' };
    });
  return [{ email: pemilik, nama: 'Pemilik script', peran: 'super', aktif: true, tetap: true }].concat(lain);
}

function emailSasaran_(body, user) {
  var email = String(body.email || '').trim().toLowerCase();
  if (!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(email)) throw galat_('invalid', 'Email tidak valid.');
  if (email === pemilik_()) throw galat_('forbidden', 'Pemilik script selalu Super Admin dan tidak bisa diubah.');
  if (email === user.email) throw galat_('forbidden', 'Akun sendiri tidak bisa diubah. Minta Super Admin lain.');
  return email;
}

function simpanPengguna_(body, user) {
  var email = emailSasaran_(body, user);
  if (body.peran !== 'admin' && body.peran !== 'super') throw galat_('invalid', 'Level tidak dikenal.');
  var baru = { email: email, nama: teks_(body.nama, 'Nama', 100), peran: body.peran, aktif: body.aktif === false ? 'tidak' : 'ya' };
  var rows = readRows_('pengguna');
  var i = rows.map(function (r) { return String(r.email).toLowerCase(); }).indexOf(email);
  if (i < 0) rows.push(baru); else rows[i] = baru;
  writeRows_('pengguna', rows);
  catat_(user, 'pengguna', { nama: email }, ['Level ' + baru.peran + ', aktif: ' + baru.aktif]);
  return daftarPengguna_();
}

function hapusPengguna_(body, user) {
  var email = emailSasaran_(body, user);
  writeRows_('pengguna', readRows_('pengguna').filter(function (r) { return String(r.email).toLowerCase() !== email; }));
  catat_(user, 'pengguna', { nama: email }, ['Akses dihapus']);
  return daftarPengguna_();
}

/* ---------- bantu ---------- */

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var hasil = fn();
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    lock.releaseLock();
  }
}

function galat_(code, message) {
  var err = new Error(message);
  err.code = code;
  return err;
}

function gagal_(err) {
  return json_({ ok: false, code: err.code || 'server', error: String(err.message || err) });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Jalankan sekali dari editor Apps Script untuk membuat sheet dan memberi izin. */
function siapkan() {
  Object.keys(SHEETS).forEach(sheet_);
  readTarif_();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=cek', { muteHttpExceptions: true });
  Logger.log('Siap. Pemilik (Super Admin): ' + pemilik_());
}

/* ---------- isi awal tab tarif: Keputusan Kepala BPOM Nomor 489 Tahun 2024 ---------- */

var TARIF_AWAL = [
  ["I.1", "Uji organoleptik/makroskopik/mikroskopik/keseragaman bobot dan uji fisika sejenis", "Per Pengujian", 31257, "organoleptik/makroskopik/mikroskopik/keseragaman bobot/ uji zat larut dalam air/ benda asing/bagian yang tidak larut air/uji suhu lebur/jarak lebur dengan pipa kapiler /uji bobot jenis/uji suhu beku/ uji isi minimum/uji partikel logam (dalam salep mata)/uji bobot tuntas/uji volume terpindahkan/uji kejernihan larutan/uji penetapan volume injeksi dalam wadah/uji rotasi optik/uji kekentalan"],
  ["I.2", "Gravimetri (termasuk penetapan susut pengeringan)", "Per Pengujian", 164944, ""],
  ["I.3", "Destruksi kering (kadar abu/sisa pemijaran)", "Per Pengujian", 191319, ""],
  ["I.4", "Destruksi basah dengan microwave", "Per Pengujian", 249806, ""],
  ["I.5", "Uji suhu lebur/jarak lebur dengan thermal analyzer (DSC)", "Per Pengujian", 333358, ""],
  ["I.6", "Uji indeks bias/Uji jarak destilasi", "Per Pengujian", 190671, ""],
  ["I.7", "Uji pH dengan kertas lakmus/indikator universal", "Per Pengujian", 39390, ""],
  ["I.8", "Uji pH dengan pH meter", "Per Pengujian", 113278, ""],
  ["I.9", "Ekstraksi cair-cair/Ekstraksi padat-cair (SPE)", "Per Pengujian", 392015, ""],
  ["I.10", "Ekstraksi padat-cair dengan immunoaffinity column", "Per Pengujian", 989143, ""],
  ["I.11", "Destilasi", "Per Pengujian", 231883, ""],
  ["I.12", "Uji CO2/aktivitas air", "Per Pengujian", 66704, ""],
  ["II.1", "Uji reaksi warna", "Per Senyawa", 90190, ""],
  ["II.2", "Reaksi hidrolisis dengan enzimatik/asam/basa", "Per Pengujian", 170691, ""],
  ["II.3", "Uji batas logam berat", "Per Pengujian", 195627, ""],
  ["II.4", "Titrimetri, kecuali argentometri", "Per Pengujian", 301265, ""],
  ["II.5", "Titrasi argentometri", "Per Pengujian", 1220325, ""],
  ["II.6", "Titrimetri dengan potensiometer (kecuali argentometri)", "Per Pengujian", 472360, ""],
  ["II.7", "Titrasi argentometri dengan potensiometer", "Per Pengujian", 1472360, ""],
  ["II.8", "Uji spektrofotometri Serapan Atom Flame/Flameless (1-3 senyawa/elemen)", "Per Pengujian", 682236, "AAS SSA"],
  ["II.9", "Uji spektrofotometri Serapan Atom Flame/Flameless (4 senyawa/elemen atau lebih)", "Per Pengujian", 940875, "AAS SSA"],
  ["II.10", "Uji spektrofotometri Serapan Atom dengan Hydride Vapor Generator", "Per Pengujian", 1193917, "AAS SSA HVG"],
  ["II.11", "Uji spektrofotometri UV-Vis/Infra merah", "Per Pengujian", 731992, "UV-Vis IR"],
  ["II.12", "Uji Inductively Coupled Plasma - Optical Emission Spectrometry (ICPOES)/ Inductively Coupled Plasma Mass Spectrometry (ICP-MS) (1-3 elemen)", "Per Pengujian", 1776900, "ICP ICPMS ICPOES"],
  ["II.13", "Uji Inductively Coupled Plasma - Optical Emission Spectrometry (ICPOES)/ Inductively Coupled Plasma Mass Spectrometry (ICP-MS) (4 senyawa/elemen atau lebih)", "Per Pengujian", 2217219, "ICP ICPMS ICPOES"],
  ["II.14", "Uji raksa dengan merkuri analyzer", "Per Senyawa", 421202, "Hg merkuri"],
  ["II.15", "Uji kadar air secara titrasi", "Per Pengujian", 354008, "Karl Fischer"],
  ["III.1", "Uji kromatografi kertas", "Per Pengujian", 183243, ""],
  ["III.2", "Uji kromatografi lapis tipis", "Per Pengujian", 389738, "KLT TLC"],
  ["III.3", "Uji kromatografi lapis tipis dengan densitometer", "Per Pengujian", 735895, "KLT TLC densitometri"],
  ["III.4", "Uji kromatografi gas (1-3 senyawa)", "Per Pengujian", 853814, "KG GC"],
  ["III.5", "Uji kromatografi gas (4 senyawa atau lebih)", "Per Pengujian", 993121, "KG GC"],
  ["III.6", "Uji kromatografi gas dengan derivatisasi", "Per Pengujian", 955967, "KG GC"],
  ["III.7", "Uji kromatografi gas dengan spektrometri massa atau kromatografi gas dengan tandem spektrometri massa (GCMS/GCMS-MS) (1-3 senyawa)", "Per Pengujian", 2685703, "GCMS GC-MS"],
  ["III.8", "Uji kromatografi gas dengan spektrometri massa atau kromatografi gas dengan tandem spektrometri massa (GCMS/GCMS-MS) (4 senyawa atau lebih)", "Per Pengujian", 3216483, "GCMS GC-MS"],
  ["III.9", "Uji kromatografi gas dengan spektrometri massa atau kromatografi gas dengan tandem spektrometri massa (GCMS/GCMS-MS) dengan derivatisasi", "Per Pengujian", 3164713, "GCMS GC-MS"],
  ["III.10", "Uji kromatografi gas dengan spektrometri massa (GCMS-MS) Khusus untuk pengujian Dioksin (PCDDs, PCDFs, PCBs)", "Per Pengujian", 8385699, "GCMS dioksin"],
  ["III.11", "Uji kromatografi cair kinerja tinggi/UPLC/Kromatografi Ion (1-3 senyawa)", "Per Pengujian", 851297, "KCKT HPLC UPLC"],
  ["III.12", "Uji kromatografi cair kinerja tinggi/UPLC/Kromatografi Ion (4 senyawa atau lebih)", "Per Pengujian", 901297, "KCKT HPLC UPLC"],
  ["III.13", "Uji kromatografi cair kinerja tinggi/UPLC/Kromatografi Ion dengan derivatisasi", "Per Pengujian", 921297, "KCKT HPLC UPLC"],
  ["III.14", "Uji kromatografi cair kinerja tinggi dengan spektrometri massa (LCMS) atau kromatografi cair kinerja tinggi dengan tandem spektrometri massa (LC-MS/MS) (1-3 senyawa)", "Per Pengujian", 2249552, "LCMS LC-MSMS"],
  ["III.15", "Uji kromatografi cair kinerja tinggi dengan spektrometri massa (LCMS) dan kromatografi cair kinerja tinggi dengan tandem spektrometri massa (LC-MS/MS) (4 senyawa atau lebih)", "Per Pengujian", 2508549, "LCMS LC-MSMS"],
  ["III.16", "Uji kromatografi cair kinerja tinggi dengan spektrometri massa (LCMS) atau kromatografi cair kinerja tinggi dengan tandem spektrometri massa (LC-MS/MS) dengan derivatisasi", "Per Pengujian", 2528549, "LCMS LC-MSMS"],
  ["III.17", "Uji kromatografi cair dengan spektrometri massa - High Resolution (LC-HRMS)", "Per Pengujian", 4301114, "LCHRMS"],
  ["III.18", "Uji Enzym Linked Immunosorbent Assay (ELISA) (1-3 sampel)", "Per Pengujian", 1033041, ""],
  ["III.19", "Uji Enzym Linked Immunosorbent Assay (ELISA) (4 sampel atau lebih)", "Per Pengujian", 1258041, ""],
  ["III.20", "Uji disolusi menggunakan metode spektrofotometri", "Per Pengujian", 1003574, ""],
  ["III.21", "Uji disolusi menggunakan metode kromatografi cair kinerja tinggi", "Per Pengujian", 1550055, ""],
  ["III.22", "Uji keseragaman kandungan menggunakan metode spektrofotometri", "Per Pengujian", 869409, ""],
  ["III.23", "Uji keseragaman kandungan menggunakan metode kromatografi cair kinerja tinggi", "Per Pengujian", 1342353, ""],
  ["III.24", "Uji rokok", "Per Pengujian", 2560849, ""],
  ["IV.1", "Uji penetapan kadar menggunakan metode spektrofotometri (baku pembanding internasional)", "Per Pengujian", 1036679, ""],
  ["IV.2", "Uji penetapan kadar menggunakan metode kromatografi cair kinerja tinggi (baku pembanding internasional)", "Per Pengujian", 2646040, ""],
  ["IV.3", "Uji keseragaman kandungan menggunakan metode spektrofotometri (baku pembanding internasional)", "Per Pengujian", 1333632, ""],
  ["IV.4", "Uji keseragaman kandungan menggunakan metode kromatografi cair kinerja tinggi (baku pembanding internasional)", "Per Pengujian", 3666765, ""],
  ["IV.5", "Uji disolusi menggunakan metode spektrofotometri (baku pembanding internasional)", "Per Pengujian", 2281137, ""],
  ["IV.6", "Uji disolusi menggunakan metode kromatografi cair kinerja tinggi (baku pembanding internasional)", "Per Pengujian", 3358775, ""],
  ["IV.7", "Uji Cemaran (baku pembanding internasional)", "Per Pengujian", 4300860, ""],
  ["V.1", "Uji potensi antibiotik", "Per Pengujian", 732518, ""],
  ["V.2", "Uji sterilitas", "Per Pengujian", 1763243, ""],
  ["V.3", "Uji cemaran mikroba metode kualitatif produk non pangan (obat, suplemen Kesehatan, OBA (Obat Bahan Alam), obat kuasi, dan kosmetik)", "Per Pengujian", 694576, ""],
  ["V.4", "Uji cemaran mikroba metode kuantitatif/semi kuantitatif produk non pangan (obat, suplemen kesehatan, OBA (Obat Bahan Alam), obat kuasi, dan kosmetik)", "Per Pengujian", 518980, ""],
  ["V.5", "Uji cemaran mikroba metode kualitatif produk pangan (1-3x pengujian)", "Per Pengujian", 728741, ""],
  ["V.6", "Uji cemaran mikroba metode kualitatif produk pangan (4x pengujian atau lebih)", "1-4 Sampel per Parameter Uji", 1642350, ""],
  ["V.7", "Uji cemaran mikroba metode kuantitatif/semi kuantitatif produk pangan (1-3x pengujian)", "5-10 Sampel per Parameter Uji", 669480, ""],
  ["V.8", "Uji cemaran mikroba metode kuantitatif/semi kuantitatif produk pangan (4x pengujian atau lebih)", "1-4 Sampel per Parameter Uji", 1154627, ""],
  ["VI.1", "Uji potensi vaksin Poliomyelitis Oral (OPV)", "Per Pengujian", 5304417, ""],
  ["VI.2", "Uji potensi dan stabilitas vaksin Poliomyelitis Oral (OPV)", "Per Pengujian", 7653870, ""],
  ["VI.3", "Uji potensi vaksin Poliomyelitis Terinaktivasi (IPV)", "Per Pengujian", 3625108, ""],
  ["VI.4", "Uji potensi vaksin campak", "Per Pengujian", 5650223, ""],
  ["VI.5", "Uji potensi dan stabilitas vaksin campak", "Per Pengujian", 7034958, ""],
  ["VI.6", "Uji potensi vaksin Bacillus Calmette Guerin (BCG)", "Per Pengujian", 2222867, ""],
  ["VI.7", "Uji potensi dan stabilitas vaksin BCG", "Per Pengujian", 3022233, ""],
  ["VI.8", "Uji opasitas vaksin BCG", "Per Pengujian", 274245, ""],
  ["VI.9", "Uji identifikasi vaksin BCG dengan pewarnaan", "Per Pengujian", 227031, ""],
  ["VI.10", "Uji identifikasi vaksin BCG dengan metode Polymerase Chain Reaction (PCR) multipleks", "Per Pengujian", 1720342, ""],
  ["VI.11", "Uji potensi vaksin pertusis/rabies", "Per Pengujian", 8045065, ""],
  ["VI.12", "Uji potensi vaksin tetanus", "Per Pengujian", 7941449, ""],
  ["VI.13", "Uji potensi vaksin difteri", "Per Pengujian", 10105276, ""],
  ["VI.14", "Uji identifikasi vaksin difteri/tetanus dengan metode flokulasi", "Per Pengujian", 704208, ""],
  ["VI.15", "Uji identifikasi toksoid Tetanus/ toksoid Difteri dengan metode ELISA", "Per Pengujian", 3219239, ""],
  ["VI.16", "Uji potensi vaksin Hepatitis B secara in vivo", "Per Pengujian", 36981491, ""],
  ["VI.17", "Uji potensi vaksin Hepatitis B secara in vitro", "Per Pengujian", 3947820, ""],
  ["VI.18", "Uji potensi anti serum Tetanus/anti serum Difteri", "Per Pengujian", 2173954, ""],
  ["VI.19", "Uji potensi vaksin HIB (Haemophyllus Influenzae tipe B) dengan metode (High Performance Anion Exchange Chromatography with Pulsed Amperometric Detection) (HPAEC-PAD)", "Per Pengujian", 5471248, ""],
  ["VI.20", "Uji potensi vaksin Influenza", "Per Pengujian", 2974632, ""],
  ["VI.21", "Uji potensi vaksin Varicella/ Japaneses encephalitis (JE)", "Per Pengujian", 7613946, ""],
  ["VI.22", "Uji Penetapan Kandungan Antigen Meningokokus ACYW secara Roket Imunoelektroforesis", "Per Pengujian", 25908216, ""],
  ["VI.23", "Uji potensi vaksin secara in vitro", "Per Pengujian", 4860523, ""],
  ["VI.24", "Uji potensi vaksin secara in vivo", "Per Pengujian", 8695770, ""],
  ["VI.25", "Uji pirogenitas", "Per Pengujian", 5829868, ""],
  ["VI.26", "Uji iritasi kulit", "Per Pengujian", 4387701, ""],
  ["VI.27", "Uji iritasi mata", "Per Pengujian", 3601756, ""],
  ["VI.28", "Uji toksisitas khas vaksin pertusis (Mouse Weight Gain Test/MWGT", "Per Pengujian", 3658441, ""],
  ["VI.29", "Uji toksisitas khas Difteri Tetanus;", "Per Pengujian", 4282921, ""],
  ["VI.30", "Uji toksisitas khas tetanus", "Per Pengujian", 3615463, ""],
  ["VI.31", "Uji injeksi sistematik", "Per Pengujian", 2479845, ""],
  ["VI.32", "Uji endotoksin bakteri (kuantitatif)", "Per Pengujian", 9775089, ""],
  ["VI.33", "Uji endotoksin bakteri (semi kuantitatif)", "Per Pengujian", 5820596, ""],
  ["VI.34", "Uji mikrobakterium vaksin BCG", "Per Pengujian", 5120139, ""],
  ["VI.35", "Pembacaan ulang preparat Neurovirulence Test (NVT) (second reading) tipe 3", "Per Pengujian", 2210490, ""],
  ["VI.36", "Pembacaan ulang preparat NVT (second reading) tipe 1 atau 2", "Per Pengujian", 1645737, ""],
  ["VII.1", "Uji Screening Genetic Modified Organism (GMO)", "Per Sampel", 4578009, ""],
  ["VII.2", "Uji identifikasi DNA spesifik spesies pada produk olahan kompleks Realtime PCR", "Per Sampel", 4578009, ""],
  ["VII.3", "Uji identifikasi DNA spesifik spesies pada produk olahan sederhana Realtime PCR", "Per Sampel", 1877952, ""]
];
