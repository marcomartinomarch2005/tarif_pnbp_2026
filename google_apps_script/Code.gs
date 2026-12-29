/**
 * Simulasi Biaya Pengujian: backend Google Apps Script di atas Google Sheets.
 * Cara pasang: lihat SETUP.md.
 *
 * Script Properties:
 *   SHEET_ID          ID Google Sheet penyimpan data
 *   GOOGLE_CLIENT_ID  OAuth Client ID (sama dengan yang ada di index.html)
 *
 * Akses:
 *   Viewer      tanpa login, hanya bisa membaca tarif (doGet)
 *   Admin       login Google, mengubah sampel/parameter/tarif
 *   Super Admin Admin + kelola pengguna. Pemilik script selalu Super Admin.
 */

var SHEETS = {
  sampel: ['id', 'nama', 'kategori', 'catatan', 'syarat', 'versi'],
  metode: ['sampel_id', 'param_id', 'parameter', 'keterangan', 'metode', 'satuan', 'harga'],
  pengguna: ['email', 'nama', 'peran', 'aktif'],
  riwayat: ['waktu', 'email', 'aksi', 'sampel', 'rincian']
};
var CACHE_KEY = 'data-publik';
var CACHE_DETIK = 300;

/* ---------- permintaan ---------- */

function doGet() {
  try {
    var cache = CacheService.getScriptCache();
    var hit = cache.get(CACHE_KEY);
    if (hit) return json_({ ok: true, data: JSON.parse(hit) });
    // Baca di bawah kunci supaya tidak menangkap data yang sedang setengah ditulis.
    var data = withLock_(function () {
      var fresh = { samples: readSamples_() };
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
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=cek', { muteHttpExceptions: true });
  Logger.log('Siap. Pemilik (Super Admin): ' + pemilik_());
}
