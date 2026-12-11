/**
 * Code.gs — Backend database bersama untuk "SMP ISLAM AYMAN – Sistem Informasi Sekolah"
 * Penyimpanan: Google Sheets (sheet "DB"), tiap kunci data (users, siswa, nilai, absen, dst.)
 * disimpan terpisah, dipecah per 40.000 karakter karena batas 50.000 karakter per sel.
 *
 * LANGKAH PASANG
 * 1. Buka script.google.com > Proyek baru. Tempel seluruh kode ini ke Code.gs.
 * 2. Pilih fungsi `setup` lalu klik Jalankan (izinkan akses). Lihat tab "Eksekusi/Log":
 *    akan tampil SETUP_KEY dan URL spreadsheet. Simpan SETUP_KEY.
 * 3. Deploy > Deployment baru > Jenis: Aplikasi web.
 *      Jalankan sebagai: Saya (pemilik)   |   Yang memiliki akses: Siapa saja
 * 4. Salin URL web app (berakhiran /exec) ke index.html (lihat catatan di bawah).
 * 5. Setiap mengubah kode ini: Deploy > Kelola deployment > Edit > Versi baru > Deploy.
 *
 * CATATAN KLIEN: kirim POST dengan header "Content-Type: text/plain;charset=utf-8"
 * (bukan application/json) agar tidak memicu preflight CORS. Body berupa string JSON.
 *
 * ENDPOINT (semua lewat POST kecuali ping):
 *   GET  ?action=ping                         -> {ok, empty, nama}
 *   POST {action:'bootstrap', setupKey, data} -> isi database pertama kali (hanya jika masih kosong)
 *   POST {action:'login', u, p}               -> {ok, token, user, data, versions}  (p = hash SHA-256 dari klien)
 *   POST {action:'register', kode, u, p, nama, hp} -> daftar wali murid (tanpa login)
 *   POST {action:'load', token}               -> {ok, data, versions}
 *   POST {action:'save', token, changes:{key:value}, base:{key:versi}}
 *                                             -> {ok, versions} atau {ok:false, conflict:[...], data, versions}
 *   POST {action:'logout', token}
 */

var SHEET_NAME = 'DB';
var CHUNK = 40000;               // < 50.000 (batas sel Sheets)
var SESSION_TTL = 21600;         // 6 jam (maksimal CacheService)
var MAX_FAIL = 5;                // gagal login sebelum dikunci
var LOCK_SECONDS = 300;          // lama kunci login (detik)
var CORE_KEYS = ['users', 'siswa'];

/* ============ SETUP (jalankan sekali dari editor) ============ */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SSID');
  var ss;
  if (id) { ss = SpreadsheetApp.openById(id); }
  else {
    ss = SpreadsheetApp.create('Database SIS SMP Islam Ayman');
    props.setProperty('SSID', ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 4).setValues([['key', 'part', 'version', 'chunk']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  if (!props.getProperty('SETUP_KEY')) props.setProperty('SETUP_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  Logger.log('SETUP_KEY : ' + props.getProperty('SETUP_KEY'));
  Logger.log('Spreadsheet: ' + ss.getUrl());
}

/* ============ ROUTER ============ */
function doGet(e) {
  try {
    var a = (e && e.parameter && e.parameter.action) || 'ping';
    if (a === 'ping') return out_(ping_());
    return out_({ ok: false, error: 'Aksi tidak dikenal' });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (req.action) {
      case 'bootstrap': return out_(bootstrap_(req));
      case 'login':     return out_(login_(req));
      case 'register':  return out_(register_(req));
      case 'load':      return out_(load_(req));
      case 'save':      return out_(save_(req));
      case 'logout':    return out_(logout_(req));
      default:          return out_({ ok: false, error: 'Aksi tidak dikenal' });
    }
  } catch (err) { return out_({ ok: false, error: 'Server: ' + err }); }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ============ AKSI ============ */
function ping_() {
  var db = readAll_();
  var sek = db.data.sek;
  return { ok: true, empty: !db.data.users, nama: sek && sek.nama ? sek.nama : '' };
}

function bootstrap_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('SETUP_KEY');
  if (!key || req.setupKey !== key) return { ok: false, error: 'SETUP_KEY salah' };
  return withLock_(function () {
    var db = readAll_();
    if (db.data.users) return { ok: false, error: 'Database sudah berisi data' };
    var data = req.data || {};
    if (!Array.isArray(data.users) || !data.users.length) return { ok: false, error: 'Data awal tidak valid' };
    var versions = {};
    Object.keys(data).forEach(function (k) { versions[k] = writeKey_(k, data[k], 0); });
    return { ok: true, versions: versions };
  });
}

function login_(req) {
  var u = String(req.u || '').trim().toLowerCase();
  var p = String(req.p || '');
  if (!u || !p) return { ok: false, error: 'Username atau password salah' };

  var cache = CacheService.getScriptCache();
  var fk = 'fail_' + u;
  var fails = Number(cache.get(fk) || 0);
  if (fails >= MAX_FAIL) return { ok: false, error: 'Terlalu banyak percobaan, coba lagi beberapa menit lagi' };

  var db = readAll_();
  var users = db.data.users || [];
  var user = null;
  for (var i = 0; i < users.length; i++) { if (users[i].u === u) { user = users[i]; break; } }
  if (!user || user.p !== p) {
    cache.put(fk, String(fails + 1), LOCK_SECONDS);
    return { ok: false, error: 'Username atau password salah' };
  }
  cache.remove(fk);
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  cache.put('tok_' + token, JSON.stringify({ u: user.u, role: user.role }), SESSION_TTL);
  return { ok: true, token: token, user: user.u, data: db.data, versions: db.versions };
}

function register_(req) {
  var kode = String(req.kode || '').trim().toUpperCase();
  var u = String(req.u || '').trim().toLowerCase();
  var p = String(req.p || '');
  var nama = String(req.nama || '').trim();
  var hp = String(req.hp || '').trim();
  if (!kode || u.length < 4 || !p || !nama) return { ok: false, error: 'Data pendaftaran belum lengkap' };

  return withLock_(function () {
    var db = readAll_();
    var users = db.data.users || [];
    var siswa = db.data.siswa || [];
    var s = null;
    for (var i = 0; i < siswa.length; i++) { if (String(siswa[i].kode) === kode) { s = siswa[i]; break; } }
    if (!s || s.used) return { ok: false, error: 'Kode tidak valid atau sudah dipakai' };
    for (var j = 0; j < users.length; j++) { if (users[j].u === u) return { ok: false, error: 'Username sudah dipakai' }; }

    users.push({ u: u, p: p, role: 'wali', name: nama, ref: null, hp: hp });
    if (hp && !s.hp) s.hp = hp;
    s.used = true;
    s.walis = s.walis || [];
    s.walis.push(u);

    var notif = db.data.notif || [];
    var kepsek = users.filter(function (x) { return x.role === 'kepsek'; }).map(function (x) { return x.u; });
    notif.push({
      id: Math.random().toString(36).slice(2, 9), to: kepsek, tipe: 'reg',
      judul: 'Wali murid baru terdaftar', isi: nama + ' terhubung dengan ' + s.nama,
      tgl: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'), sid: s.id, read: []
    });

    writeKey_('users', users, db.versions.users || 0);
    writeKey_('siswa', siswa, db.versions.siswa || 0);
    writeKey_('notif', notif, db.versions.notif || 0);
    return { ok: true };
  });
}

function load_(req) {
  var s = session_(req.token);
  if (!s) return { ok: false, auth: false, error: 'Sesi berakhir, silakan masuk lagi' };
  var db = readAll_();
  return { ok: true, data: db.data, versions: db.versions };
}

function save_(req) {
  var s = session_(req.token);
  if (!s) return { ok: false, auth: false, error: 'Sesi berakhir, silakan masuk lagi' };
  var changes = req.changes || {};
  var base = req.base || {};
  var keys = Object.keys(changes);
  if (!keys.length) return { ok: true, versions: {} };

  return withLock_(function () {
    var db = readAll_();

    // Murid & wali tidak boleh mengubah daftar pengguna milik orang lain (cek ringan).
    if ((s.role === 'murid' || s.role === 'wali') && changes.users) {
      var cur = db.data.users || [];
      var next = changes.users;
      if (!Array.isArray(next) || next.length !== cur.length) return { ok: false, error: 'Tidak diizinkan mengubah daftar pengguna' };
      for (var i = 0; i < cur.length; i++) {
        if (cur[i].u !== s.u && JSON.stringify(cur[i]) !== JSON.stringify(next[i])) {
          return { ok: false, error: 'Tidak diizinkan mengubah akun lain' };
        }
      }
    }

    var conflict = [];
    keys.forEach(function (k) {
      var have = db.versions[k] || 0;
      var mine = base[k] === undefined ? 0 : Number(base[k]);
      if (have !== mine) conflict.push(k);
    });
    if (conflict.length) {
      return { ok: false, conflict: conflict, data: db.data, versions: db.versions, error: 'Data sudah diubah pengguna lain' };
    }

    var versions = {};
    keys.forEach(function (k) { versions[k] = writeKey_(k, changes[k], db.versions[k] || 0); });
    return { ok: true, versions: versions };
  });
}

function logout_(req) {
  if (req.token) CacheService.getScriptCache().remove('tok_' + req.token);
  return { ok: true };
}

/* ============ SESI ============ */
function session_(token) {
  if (!token) return null;
  var raw = CacheService.getScriptCache().get('tok_' + token);
  if (!raw) return null;
  CacheService.getScriptCache().put('tok_' + token, raw, SESSION_TTL); // perpanjang
  return JSON.parse(raw);
}

/* ============ PENYIMPANAN (Google Sheets) ============ */
function sheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SSID');
  if (!id) throw new Error('Jalankan fungsi setup() terlebih dahulu');
  var sh = SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Sheet "' + SHEET_NAME + '" tidak ditemukan, jalankan setup()');
  return sh;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Baca semua kunci: {data:{key:nilai}, versions:{key:versi}} */
function readAll_() {
  var sh = sheet_();
  var last = sh.getLastRow();
  var data = {}, versions = {}, parts = {};
  if (last < 2) return { data: data, versions: versions };
  var rows = sh.getRange(2, 1, last - 1, 4).getValues();
  rows.forEach(function (r) {
    var k = String(r[0]);
    if (!k) return;
    (parts[k] = parts[k] || []).push({ n: Number(r[1]), t: String(r[3]) });
    versions[k] = Number(r[2]) || 0;
  });
  Object.keys(parts).forEach(function (k) {
    parts[k].sort(function (a, b) { return a.n - b.n; });
    var txt = parts[k].map(function (x) { return x.t; }).join('');
    try { data[k] = JSON.parse(txt); } catch (err) { /* potongan rusak: lewati */ }
  });
  return { data: data, versions: versions };
}

/** Tulis satu kunci (ganti seluruh potongan lama). Mengembalikan versi baru. */
function writeKey_(key, value, oldVersion) {
  var sh = sheet_();
  var last = sh.getLastRow();

  // hapus baris lama untuk kunci ini (dari bawah ke atas, per blok berurutan)
  if (last >= 2) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    var idx = [];
    for (var i = 0; i < keys.length; i++) { if (String(keys[i][0]) === key) idx.push(i + 2); }
    var end = idx.length - 1;
    while (end >= 0) {
      var start = end;
      while (start > 0 && idx[start - 1] === idx[start] - 1) start--;
      sh.deleteRows(idx[start], end - start + 1);
      end = start - 1;
    }
  }

  var json = JSON.stringify(value === undefined ? null : value);
  var ver = Number(oldVersion || 0) + 1;
  var rows = [];
  for (var p = 0, pos = 0; pos < json.length || p === 0; p++, pos += CHUNK) {
    rows.push([key, p, ver, json.slice(pos, pos + CHUNK)]);
  }
  var startRow = Math.max(sh.getLastRow(), 1) + 1;
  // pastikan kolom teks agar angka/json tidak diubah format otomatis
  sh.getRange(startRow, 1, rows.length, 4).setNumberFormat('@').setValues(rows);
  return ver;
}
