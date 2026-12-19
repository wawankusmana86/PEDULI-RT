/**
 * LIWET SQUADRT — Smart RT berbasis Google Apps Script
 * Backend: Kode.gs  (PRD v1.0 + Addendum v1.1)
 * Prinsip: SPA murni (doGet sekali), 1 endpoint komposit `bootstrap`, CacheService per sheet,
 * batch read/write, LockService pada tulis, hak akses diperiksa di server pada setiap permintaan.
 */

// ====================== KONFIGURASI & SKEMA ======================
var APP_NAME = 'LIWET SQUADRT';
var TZ = 'Asia/Jakarta';
var ROLES = ['warga', 'bendahara', 'sekretaris', 'ketua', 'admin'];
var NUMERIC = { nominal: 1, jumlah: 1, nilai: 1, urutan: 1 };

var SCHEMA = {
  Users:      ['user_id', 'no_hp', 'nama', 'pin_hash', 'salt', 'peran', 'kk_id', 'aktif'],
  KK:         ['kk_id', 'no_kk', 'kepala_keluarga', 'blok', 'no_rumah', 'status_hunian', 'alamat', 'no_hp', 'aktif', 'foto_kk_file_id'],
  Warga:      ['warga_id', 'kk_id', 'nik', 'nama', 'tgl_lahir', 'no_hp', 'kontak_darurat', 'jenis_kelamin', 'agama', 'status_pernikahan', 'hubungan_kk', 'aktif'],
  Tagihan:    ['tagihan_id', 'kk_id', 'periode', 'jenis', 'nominal', 'status'],
  Pembayaran: ['bayar_id', 'tagihan_id', 'tanggal', 'bukti_file_id', 'status', 'verifikator', 'alasan', 'kas_id'],
  Kas:        ['kas_id', 'tanggal', 'tipe', 'kategori', 'nominal', 'keterangan', 'nota_file_id', 'periode', 'kk_id', 'bayar_id', 'sumber'],
  Surat:      ['surat_id', 'warga_id', 'jenis', 'keperluan', 'status', 'nomor', 'pdf_file_id', 'kode_verifikasi', 'kk_id', 'tgl_ajuan', 'catatan_draf', 'alasan_tolak', 'tgl_putus'],
  Laporan:    ['laporan_id', 'user_id', 'kategori', 'deskripsi', 'foto_file_id', 'lokasi', 'status', 'tanggal', 'tanggapan'],
  Konten:     ['konten_id', 'tipe', 'judul', 'isi', 'tanggal', 'urutan'],
  Pengaturan: ['kunci', 'nilai'],
  Log:        ['waktu', 'user_id', 'aksi', 'objek'],
  Inventaris: ['barang_id', 'kode', 'nama', 'kategori', 'jumlah', 'kondisi', 'lokasi', 'tgl_perolehan', 'nilai', 'foto_file_id'],
  Peminjaman: ['pinjam_id', 'barang_id', 'kk_id', 'jumlah', 'tgl_pinjam', 'tgl_kembali', 'status', 'tgl_realisasi']
};
var FOLDERS = ['Bukti Bayar', 'Nota', 'Foto Laporan', 'PDF Surat', 'Scan KK', 'Aset', 'Inventaris', 'Backup'];

// ====================== ENTRY POINT (SPA, hanya sekali) ======================
function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  // ?v=KODE hanya dipakai oleh QR verifikasi surat; routing tetap 100% client-side.
  t.verifyCode = JSON.stringify(String((e && e.parameter && e.parameter.v) || '').replace(/[^A-Za-z0-9]/g, '').substr(0, 16));
  return t.evaluate().setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }
function ok_(data, msg) { return { success: true, data: data === undefined ? null : data, message: msg || '' }; }
function fail_(msg) { return { success: false, data: null, message: String(msg || 'Terjadi kesalahan.') }; }

// ====================== PENYIMPANAN: SHEETS + CACHE ======================
var MEM_ = {};
function props_() { return PropertiesService.getScriptProperties(); }
function ss_() {
  var id = props_().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Aplikasi belum di-setup. Jalankan setupAppEnvironment() dulu.');
  return SpreadsheetApp.openById(id);
}
function norm_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : v; }

function cachePut_(key, str) {
  var c = CacheService.getScriptCache(), n = Math.ceil(str.length / 90000) || 1, o = {};
  o[key + '#n'] = String(n);
  for (var i = 0; i < n; i++) o[key + '#' + i] = str.substr(i * 90000, 90000);
  try { c.putAll(o, 21600); } catch (e) { /* terlalu besar: abaikan cache */ }
}
function cacheGet_(key) {
  var c = CacheService.getScriptCache(), n = c.get(key + '#n');
  if (!n) return null;
  var keys = []; for (var i = 0; i < +n; i++) keys.push(key + '#' + i);
  var got = c.getAll(keys), s = '';
  for (var j = 0; j < keys.length; j++) { if (got[keys[j]] == null) return null; s += got[keys[j]]; }
  return s;
}
function bust_(name) {
  delete MEM_[name];
  var c = CacheService.getScriptCache(), n = c.get('db_' + name + '#n'), k = ['db_' + name + '#n'];
  for (var i = 0; i < +(n || 0); i++) k.push('db_' + name + '#' + i);
  c.removeAll(k);
}
/** Baca seluruh sheet sebagai array objek (batch, ber-cache). */
function rows_(name) {
  if (MEM_[name]) return MEM_[name];
  var s = cacheGet_('db_' + name), data;
  if (s) data = JSON.parse(s);
  else {
    var sh = ss_().getSheetByName(name);
    var v = sh ? sh.getDataRange().getValues() : [];
    data = [];
    if (v.length > 1) {
      var h = v[0];
      for (var r = 1; r < v.length; r++) {
        if (v[r].join('') === '') continue;
        var o = {};
        for (var c = 0; c < h.length; c++) {
          var x = norm_(v[r][c]);
          o[h[c]] = NUMERIC[h[c]] ? (Number(x) || 0) : (x === null || x === undefined ? '' : x);
        }
        data.push(o);
      }
    }
    cachePut_('db_' + name, JSON.stringify(data));
  }
  MEM_[name] = data;
  return data;
}
function headers_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]; }
function toRow_(h, o) { return h.map(function (k) { return o[k] === undefined || o[k] === null ? '' : o[k]; }); }
function fmtText_(rng) { rng.setNumberFormat('@'); }

/** Tambah banyak baris sekaligus (satu setValues). */
function append_(name, objs) {
  if (!objs.length) return;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = ss_().getSheetByName(name), h = headers_(sh), start = sh.getLastRow() + 1, need = start + objs.length - 1;
    if (need > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows() + 50);
    var rng = sh.getRange(start, 1, objs.length, h.length);
    fmtText_(rng);
    rng.setValues(objs.map(function (o) { return toRow_(h, o); }));
    bust_(name);
  } finally { lock.releaseLock(); }
}
/** Ubah baris berdasar kunci (satu baca, satu tulis). Mengembalikan objek baru atau null. */
function update_(name, idf, id, fields) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = ss_().getSheetByName(name), v = sh.getDataRange().getValues(), h = v[0], ci = h.indexOf(idf);
    for (var r = 1; r < v.length; r++) {
      if (String(v[r][ci]) === String(id)) {
        var o = {}; h.forEach(function (k, i) { o[k] = norm_(v[r][i]); });
        for (var k in fields) if (h.indexOf(k) > -1) o[k] = fields[k];
        var rng = sh.getRange(r + 1, 1, 1, h.length); fmtText_(rng); rng.setValues([toRow_(h, o)]);
        bust_(name); return o;
      }
    }
    return null;
  } finally { lock.releaseLock(); }
}
function remove_(name, idf, id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = ss_().getSheetByName(name), v = sh.getDataRange().getValues(), ci = v[0].indexOf(idf);
    for (var r = v.length - 1; r >= 1; r--) if (String(v[r][ci]) === String(id)) { sh.deleteRow(r + 1); bust_(name); return true; }
    return false;
  } finally { lock.releaseLock(); }
}
function find_(name, idf, id) {
  var a = rows_(name); for (var i = 0; i < a.length; i++) if (String(a[i][idf]) === String(id)) return a[i]; return null;
}
function uid_() { return Utilities.getUuid().replace(/-/g, '').substr(0, 12); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function log_(user, aksi, objek) {
  try { append_('Log', [{ waktu: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), user_id: user ? user.user_id : '-', aksi: aksi, objek: objek }]); } catch (e) {}
}
function cfg_() {
  var o = {}; rows_('Pengaturan').forEach(function (r) { o[r.kunci] = r.nilai; }); return o;
}
function setCfg_(k, v) {
  if (update_('Pengaturan', 'kunci', k, { nilai: v }) === null) append_('Pengaturan', [{ kunci: k, nilai: v }]);
}

// ====================== SETUP OTOMATIS & MIGRASI SKEMA ======================
/** Jalankan SEKALI dari editor Apps Script. Aman diulang (idempoten). */
function setupAppEnvironment() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000); var held = true;
  try {
    var p = props_(), root;
    var rid = p.getProperty('ROOT_FOLDER_ID');
    if (rid) root = DriveApp.getFolderById(rid);
    else { root = DriveApp.createFolder('LIWET_SQUADRT_Storage'); p.setProperty('ROOT_FOLDER_ID', root.getId()); }
    FOLDERS.forEach(function (n) {
      var key = 'FOLDER_' + n.replace(/\s/g, '_').toUpperCase();
      if (!p.getProperty(key)) p.setProperty(key, root.createFolder(n).getId());
    });
    var ssId = p.getProperty('SPREADSHEET_ID'), ss, fresh = false;
    if (ssId) ss = SpreadsheetApp.openById(ssId);
    else {
      ss = SpreadsheetApp.create('LIWET_SQUADRT_Database'); fresh = true;
      DriveApp.getFileById(ss.getId()).moveTo(root); p.setProperty('SPREADSHEET_ID', ss.getId());
    }
    upgradeSchema_(ss);
    var d = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
    if (d && ss.getSheets().length > 1) ss.deleteSheet(d);
    lock.releaseLock(); held = false; // seedData_ memakai lock sendiri (lock tidak bersarang)
    if (fresh || ss.getSheetByName('Users').getLastRow() < 2) seedData_();
    ['Users', 'KK', 'Warga', 'Tagihan', 'Pembayaran', 'Kas', 'Surat', 'Laporan', 'Konten', 'Pengaturan', 'Log', 'Inventaris', 'Peminjaman'].forEach(bust_);
    Logger.log('Setup selesai. Spreadsheet: ' + ss.getUrl());
    return ok_({ url: ss.getUrl() }, 'Setup selesai.');
  } catch (e) { Logger.log('ERROR setup: ' + e); return fail_(e.message); }
  finally { if (held) lock.releaseLock(); }
}
/** Membuat sheet baru & menambah kolom baru di PALING KANAN tanpa menyentuh data lama. */
function upgradeSchema_(ss) {
  Object.keys(SCHEMA).forEach(function (name) {
    var want = SCHEMA[name], sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name); sh.getRange(1, 1, 1, want.length).setValues([want]);
    } else {
      var have = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
      var add = want.filter(function (c) { return have.indexOf(c) === -1; });
      if (add.length) sh.getRange(1, have.length + 1, 1, add.length).setValues([add]);
    }
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#0B1238').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    fmtText_(sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), sh.getLastColumn()));
  });
}
/** Dapat dijalankan manual dari editor setelah memperbarui kode. */
function upgradeSchema() { upgradeSchema_(ss_()); Object.keys(SCHEMA).forEach(bust_); return ok_(null, 'Skema diperbarui.'); }

// ====================== PIN & SESI ======================
function hashPin_(pin, salt) {
  var d = pin + ':' + salt;
  for (var i = 0; i < 300; i++) {
    d = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, d + salt, Utilities.Charset.UTF_8));
  }
  return d;
}
function newUser_(nama, hp, pin, peran, kk) {
  var salt = Utilities.getUuid();
  return { user_id: 'U' + uid_(), no_hp: normHp_(hp), nama: nama, pin_hash: hashPin_(pin, salt), salt: salt, peran: peran, kk_id: kk || '', aktif: 'ya' };
}
function normHp_(s) { s = String(s || '').replace(/[^0-9+]/g, ''); if (s.indexOf('+62') === 0) s = '0' + s.substr(3); else if (s.indexOf('62') === 0) s = '0' + s.substr(2); return s; }

function login(hp, pin) {
  try {
    hp = normHp_(hp); pin = String(pin || '');
    if (!/^[0-9]{6}$/.test(pin) || hp.length < 9) return fail_('Nomor HP atau PIN 6 digit tidak valid.');
    var c = CacheService.getScriptCache(), lk = c.get('lock_' + hp);
    if (lk) return fail_('Akun terkunci sementara. Coba lagi dalam 15 menit.');
    var u = rows_('Users').filter(function (x) { return x.no_hp === hp; })[0];
    if (!u || u.aktif !== 'ya' || hashPin_(pin, u.salt) !== u.pin_hash) {
      var n = Number(c.get('fail_' + hp) || 0) + 1;
      if (n >= 5) { c.put('lock_' + hp, '1', 900); c.remove('fail_' + hp); log_(u, 'akun_terkunci', hp); return fail_('Terlalu banyak percobaan. Akun dikunci 15 menit.'); }
      c.put('fail_' + hp, String(n), 900);
      return fail_('No. HP atau PIN salah. Sisa percobaan: ' + (5 - n) + '.');
    }
    c.remove('fail_' + hp);
    var token = Utilities.getUuid();
    c.put('s_' + token, u.user_id, 21600);
    log_(u, 'login', u.no_hp);
    return ok_({ token: token });
  } catch (e) { return fail_(e.message); }
}
function logout(token) { try { CacheService.getScriptCache().remove('s_' + token); } catch (e) {} return ok_(); }

/** Validasi sesi; mengembalikan user atau melempar error 'SESI'. */
function auth_(token, roles) {
  var c = CacheService.getScriptCache(), id = token ? c.get('s_' + token) : null;
  if (!id) throw new Error('SESI');
  var u = find_('Users', 'user_id', id);
  if (!u || u.aktif !== 'ya') throw new Error('SESI');
  c.put('s_' + token, id, 21600);
  if (roles && roles.indexOf(u.peran) === -1) throw new Error('Anda tidak memiliki hak akses untuk aksi ini.');
  return u;
}
/** Pembungkus standar: sesi + peran + try/catch. */
function api_(token, roles, fn) {
  try { var u = auth_(token, roles); return fn(u); }
  catch (e) { return e.message === 'SESI' ? { success: false, sesi: false, message: 'Sesi berakhir, silakan masuk lagi.' } : fail_(e.message); }
}
function changePin(token, oldPin, newPin) {
  return api_(token, null, function (u) {
    if (!/^[0-9]{6}$/.test(String(newPin))) return fail_('PIN baru harus 6 digit angka.');
    if (hashPin_(String(oldPin), u.salt) !== u.pin_hash) return fail_('PIN lama salah.');
    var salt = Utilities.getUuid();
    update_('Users', 'user_id', u.user_id, { salt: salt, pin_hash: hashPin_(String(newPin), salt) });
    log_(u, 'ganti_pin', u.user_id); return ok_(null, 'PIN berhasil diganti.');
  });
}

// ====================== HAK AKSES & PEMBATASAN DATA ======================
function isPengurus_(r) { return r === 'bendahara' || r === 'sekretaris' || r === 'ketua'; }
function maskNik_(n) { n = String(n || ''); return n.length >= 10 ? n.substr(0, 6) + '******' + n.substr(-4) : n; }
function maskKk_(n) { return maskNik_(n); }
function kkIndex_() { var m = {}; rows_('KK').forEach(function (k) { m[k.kk_id] = k; }); return m; }
function wargaNama_(id) { var w = find_('Warga', 'warga_id', id); return w ? w.nama : ''; }

/** Koleksi data per peran. Satu fungsi dipakai bootstrap & semua mutasi. */
function collections_(u, keys) {
  var r = u.peran, out = {}, own = u.kk_id;
  keys.forEach(function (k) {
    switch (k) {
      case 'kk':
        var kk = rows_('KK');
        if (r === 'warga') kk = kk.filter(function (x) { return x.kk_id === own; });
        out.kk = kk.map(function (x) {
          var o = JSON.parse(JSON.stringify(x));
          if (!(r === 'sekretaris' || (r === 'warga' && x.kk_id === own))) o.no_kk = maskKk_(o.no_kk);
          if (r === 'bendahara' || r === 'admin') { o.alamat = ''; o.no_hp = ''; o.foto_kk_file_id = ''; }
          o.ada_foto = o.foto_kk_file_id ? 1 : 0; delete o.foto_kk_file_id;
          return o;
        }); break;
      case 'warga':
        var w = rows_('Warga');
        if (r === 'warga') w = w.filter(function (x) { return x.kk_id === own; });
        else if (!(r === 'sekretaris' || r === 'ketua')) w = [];
        out.warga = w.map(function (x) {
          var o = JSON.parse(JSON.stringify(x));
          if (!(r === 'sekretaris' || r === 'warga')) o.nik = maskNik_(o.nik);
          return o;
        }); break;
      case 'tagihan':
        out.tagihan = (r === 'warga') ? rows_('Tagihan').filter(function (x) { return x.kk_id === own; })
          : (r === 'bendahara' || r === 'ketua') ? rows_('Tagihan') : []; break;
      case 'pembayaran':
        var tg = {}; (r === 'warga' ? rows_('Tagihan').filter(function (x) { return x.kk_id === own; }) : []).forEach(function (t) { tg[t.tagihan_id] = 1; });
        out.pembayaran = (r === 'warga') ? rows_('Pembayaran').filter(function (x) { return tg[x.tagihan_id]; })
          : (r === 'bendahara' || r === 'ketua') ? rows_('Pembayaran') : [];
        out.pembayaran = out.pembayaran.map(function (x) { var o = JSON.parse(JSON.stringify(x)); o.ada_bukti = x.bukti_file_id ? 1 : 0; delete o.bukti_file_id; return o; }); break;
      case 'kas':
        if (r === 'admin') { out.kas = []; break; }
        var full = (r === 'bendahara' || r === 'ketua'), km = kkIndex_();
        out.kas = rows_('Kas').map(function (x) {
          var o = JSON.parse(JSON.stringify(x));
          if (!full) {
            if (o.sumber === 'otomatis') { var kx = km[o.kk_id]; o.keterangan = 'Iuran warga' + (kx ? ' Blok ' + kx.blok + ' No. ' + kx.no_rumah : '') + ' • ' + periodeLabel_(o.periode); }
            o.kk_id = ''; o.bayar_id = '';
          }
          o.ada_nota = o.nota_file_id ? 1 : 0; delete o.nota_file_id;
          if (!full) o.ada_nota = 0;
          return o;
        }); break;
      case 'surat':
        var s = rows_('Surat');
        if (r === 'warga') s = s.filter(function (x) { return x.kk_id === own; });
        else if (!(r === 'sekretaris' || r === 'ketua')) s = [];
        var wm = {}; rows_('Warga').forEach(function (a) { wm[a.warga_id] = a; });
        out.surat = s.map(function (x) { var o = JSON.parse(JSON.stringify(x)); o.pemohon = wm[x.warga_id] ? wm[x.warga_id].nama : '-'; o.ada_pdf = x.pdf_file_id ? 1 : 0; delete o.pdf_file_id; return o; }); break;
      case 'laporan':
        var l = rows_('Laporan'); if (r === 'warga') l = l.filter(function (x) { return x.user_id === u.user_id; }); if (r === 'admin') l = [];
        var um = {}; rows_('Users').forEach(function (a) { um[a.user_id] = a.nama; });
        out.laporan = l.map(function (x) { var o = JSON.parse(JSON.stringify(x)); o.pelapor = um[x.user_id] || '-'; o.ada_foto = x.foto_file_id ? 1 : 0; delete o.foto_file_id; return o; }); break;
      case 'konten': out.konten = rows_('Konten'); break;
      case 'inventaris':
        out.inventaris = rows_('Inventaris').map(function (x) { var o = JSON.parse(JSON.stringify(x)); o.ada_foto = x.foto_file_id ? 1 : 0; delete o.foto_file_id; if (r === 'warga') o.nilai = 0; return o; }); break;
      case 'peminjaman':
        var pm = rows_('Peminjaman'); if (r === 'warga') pm = pm.filter(function (x) { return x.kk_id === own; }); if (r === 'admin') pm = [];
        out.peminjaman = pm; break;
      case 'users':
        out.users = r === 'admin' ? rows_('Users').map(function (x) { return { user_id: x.user_id, no_hp: x.no_hp, nama: x.nama, peran: x.peran, kk_id: x.kk_id, aktif: x.aktif }; }) : []; break;
      case 'log':
        out.log = (r === 'admin' || r === 'ketua') ? rows_('Log').slice(-150).reverse() : []; break;
    }
  });
  return out;
}
var ALL_KEYS = ['kk', 'warga', 'tagihan', 'pembayaran', 'kas', 'surat', 'laporan', 'konten', 'inventaris', 'peminjaman', 'users', 'log'];
function kPer_(k) { return k.periode || String(k.tanggal).substr(0, 7); }
function periodeLabel_(p) {
  var m = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'], a = String(p || '').split('-');
  return a.length === 2 ? m[+a[1] - 1] + ' ' + a[0] : String(p || '');
}

/** Agregat tanpa data pribadi untuk grafik beranda (aman untuk semua peran). */
function dash_() {
  var kk = {}; rows_('KK').forEach(function (k) { kk[k.kk_id] = k; });
  var per = {};
  rows_('Tagihan').forEach(function (t) {
    if (t.jenis !== 'Iuran Bulanan' || !kk[t.kk_id]) return;
    var p = per[t.periode] = per[t.periode] || { total: 0, lunas: 0, menunggu: 0, blok: {} };
    var b = p.blok[kk[t.kk_id].blok] = p.blok[kk[t.kk_id].blok] || { total: 0, lunas: 0 };
    p.total++; b.total++;
    if (t.status === 'Lunas') { p.lunas++; b.lunas++; } else if (t.status === 'Menunggu Verifikasi') p.menunggu++;
  });
  return { periode: per, kkAktif: rows_('KK').filter(function (k) { return k.aktif === 'ya'; }).length };
}

/** ENDPOINT KOMPOSIT: semua data awal dalam 1 panggilan (prinsip instant UX). */
function bootstrap(token) {
  return api_(token, null, function (u) {
    var c = cfg_(), pub = {};
    ['nama_perumahan', 'alamat_kop', 'rt', 'rw', 'saldo_awal', 'iuran_default', 'qris_ada', 'rekening_info', 'kode_surat', 'backup_terakhir'].forEach(function (k) { pub[k] = c[k] || ''; });
    var data = collections_(u, ALL_KEYS);
    data.user = { user_id: u.user_id, nama: u.nama, peran: u.peran, kk_id: u.kk_id, no_hp: u.no_hp };
    data.cfg = pub; data.dash = dash_(); data.serverTime = new Date().toISOString();
    return ok_(data);
  });
}
function getBranding() {
  try {
    var c = cfg_();
    return ok_({ nama: c.nama_perumahan || '', rt: c.rt || '', rw: c.rw || '', logo: logoUri_('logo_perumahan_file_id'), logoDaerah: logoUri_('logo_daerah_file_id') });
  } catch (e) { return ok_({ nama: APP_NAME, rt: '', rw: '', logo: '', logoDaerah: '' }); }
}
function getLogos(token) {
  return api_(token, null, function () { return ok_({ perumahan: logoUri_('logo_perumahan_file_id'), daerah: logoUri_('logo_daerah_file_id') }); });
}
function logoUri_(key) {
  var id = cfg_()[key]; if (!id) return '';
  var ck = 'logo_' + id, c = cacheGet_(ck); if (c) return c;
  try { var b = DriveApp.getFileById(id).getBlob(), uri = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); cachePut_(ck, uri); return uri; }
  catch (e) { return ''; }
}

// ====================== BERKAS (Drive privat) ======================
function folder_(n) {
  var id = props_().getProperty('FOLDER_' + n.replace(/\s/g, '_').toUpperCase());
  return id ? DriveApp.getFolderById(id) : DriveApp.getFolderById(props_().getProperty('ROOT_FOLDER_ID'));
}
function saveFile_(folderName, dataUrl, name) {
  var m = String(dataUrl).match(/^data:([a-zA-Z0-9\/+.-]+);base64,(.+)$/);
  if (!m) throw new Error('Format berkas tidak valid.');
  if (['image/jpeg', 'image/png', 'image/webp', 'application/pdf'].indexOf(m[1]) === -1) throw new Error('Hanya JPG, PNG, WEBP, atau PDF.');
  var bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 2.5 * 1024 * 1024) throw new Error('Ukuran berkas maksimal sekitar 2 MB.');
  var f = folder_(folderName).createFile(Utilities.newBlob(bytes, m[1], name));
  f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  return f.getId();
}
/** Berkas hanya dikirim setelah hak akses diperiksa. kind: bukti|nota|laporan|surat|kk|inventaris|qris */
function getFile(token, kind, recId) {
  return api_(token, null, function (u) {
    var r = u.peran, id = '', name = kind;
    if (kind === 'bukti') {
      var p = find_('Pembayaran', 'bayar_id', recId), t = p && find_('Tagihan', 'tagihan_id', p.tagihan_id);
      if (!p || !t) throw new Error('Berkas tidak ditemukan.');
      if (!(r === 'bendahara' || r === 'ketua' || (r === 'warga' && t.kk_id === u.kk_id))) throw new Error('Tidak berhak.');
      id = p.bukti_file_id;
    } else if (kind === 'nota') {
      if (!(r === 'bendahara' || r === 'ketua')) throw new Error('Tidak berhak.');
      var k = find_('Kas', 'kas_id', recId); id = k && k.nota_file_id;
    } else if (kind === 'laporan') {
      var l = find_('Laporan', 'laporan_id', recId);
      if (!l || !(r === 'sekretaris' || r === 'ketua' || r === 'bendahara' || l.user_id === u.user_id)) throw new Error('Tidak berhak.');
      id = l.foto_file_id;
    } else if (kind === 'surat') {
      var s = find_('Surat', 'surat_id', recId);
      if (!s || !(r === 'sekretaris' || r === 'ketua' || (r === 'warga' && s.kk_id === u.kk_id))) throw new Error('Tidak berhak.');
      if (s.status !== 'Disetujui') throw new Error('Surat belum disetujui.');
      id = s.pdf_file_id; name = 'Surat-' + String(s.nomor).replace(/[\/]/g, '-');
    } else if (kind === 'kk') {
      var kk = find_('KK', 'kk_id', recId);
      if (!kk || !(r === 'sekretaris' || (r === 'warga' && kk.kk_id === u.kk_id))) throw new Error('Tidak berhak.');
      id = kk.foto_kk_file_id;
    } else if (kind === 'inventaris') { var b = find_('Inventaris', 'barang_id', recId); id = b && b.foto_file_id; }
    else if (kind === 'qris') { id = cfg_().qris_file_id; }
    if (!id) throw new Error('Berkas belum tersedia.');
    var blob = DriveApp.getFileById(id).getBlob();
    return ok_({ mime: blob.getContentType(), name: name, data: Utilities.base64Encode(blob.getBytes()) });
  });
}

// ====================== WARGA & KK ======================
function validWarga_(w, existing) {
  if (!String(w.nama || '').trim()) throw new Error('Nama lengkap wajib diisi.');
  if (!/^[0-9]{16}$/.test(String(w.nik || ''))) throw new Error('NIK harus 16 digit angka.');
  if (rows_('Warga').some(function (x) { return x.nik === String(w.nik) && x.warga_id !== (existing || ''); })) throw new Error('NIK sudah terdaftar.');
  if (!w.tgl_lahir) throw new Error('Tanggal lahir wajib diisi.');
  if (['Laki-laki', 'Perempuan'].indexOf(w.jenis_kelamin) === -1) throw new Error('Pilih jenis kelamin.');
}
function saveKK(token, d) {
  return api_(token, ['sekretaris'], function (u) {
    var isNew = !d.kk_id, kid = d.kk_id || 'KK' + uid_();
    if (!/^[0-9]{16}$/.test(String(d.no_kk || ''))) return fail_('Nomor KK harus 16 digit angka.');
    if (rows_('KK').some(function (x) { return x.no_kk === String(d.no_kk) && x.kk_id !== kid; })) return fail_('Nomor KK sudah terdaftar.');
    if (!String(d.blok || '').trim() || !String(d.no_rumah || '').trim()) return fail_('Blok dan nomor rumah wajib diisi.');
    if (['Tetap', 'Kontrak/Kos', 'Rumah kosong'].indexOf(d.status_hunian) === -1) return fail_('Pilih status hunian.');
    var foto = '';
    if (d.foto) foto = saveFile_('Scan KK', d.foto, 'KK-' + d.no_kk);
    var rec = { kk_id: kid, no_kk: String(d.no_kk), blok: String(d.blok).toUpperCase().trim(), no_rumah: String(d.no_rumah).trim(), status_hunian: d.status_hunian, alamat: d.alamat || '', no_hp: normHp_(d.no_hp), aktif: 'ya' };
    if (isNew) {
      var k = d.kepala || {}; k.hubungan_kk = 'Kepala Keluarga'; validWarga_(k);
      var wid = 'W' + uid_();
      rec.kepala_keluarga = k.nama.trim(); rec.foto_kk_file_id = foto;
      append_('KK', [rec]);
      append_('Warga', [{ warga_id: wid, kk_id: kid, nik: String(k.nik), nama: k.nama.trim(), tgl_lahir: k.tgl_lahir, no_hp: normHp_(k.no_hp), kontak_darurat: k.kontak_darurat || '', jenis_kelamin: k.jenis_kelamin, agama: k.agama || 'Islam', status_pernikahan: k.status_pernikahan || 'Kawin', hubungan_kk: 'Kepala Keluarga', aktif: 'ya' }]);
      log_(u, 'tambah_kk', kid);
    } else {
      var f = { no_kk: rec.no_kk, blok: rec.blok, no_rumah: rec.no_rumah, status_hunian: rec.status_hunian, alamat: rec.alamat, no_hp: rec.no_hp };
      if (foto) f.foto_kk_file_id = foto;
      if (d.kepala_warga_id) {
        var kw = find_('Warga', 'warga_id', d.kepala_warga_id);
        if (!kw || kw.kk_id !== kid) return fail_('Kepala keluarga harus dipilih dari anggota KK ini.');
        f.kepala_keluarga = kw.nama;
        rows_('Warga').filter(function (x) { return x.kk_id === kid && x.hubungan_kk === 'Kepala Keluarga' && x.warga_id !== kw.warga_id; })
          .forEach(function (x) { update_('Warga', 'warga_id', x.warga_id, { hubungan_kk: 'Famili lain' }); });
        update_('Warga', 'warga_id', kw.warga_id, { hubungan_kk: 'Kepala Keluarga' });
      }
      update_('KK', 'kk_id', kid, f); log_(u, 'ubah_kk', kid);
    }
    return ok_({ kk_id: kid, c: collections_(u, ['kk', 'warga']) }, 'Data KK tersimpan.');
  });
}
function toggleKK(token, kkId) {
  return api_(token, ['sekretaris'], function (u) {
    var k = find_('KK', 'kk_id', kkId); if (!k) return fail_('KK tidak ditemukan.');
    var n = k.aktif === 'ya' ? 'tidak' : 'ya'; update_('KK', 'kk_id', kkId, { aktif: n });
    log_(u, n === 'ya' ? 'aktifkan_kk' : 'nonaktifkan_kk', kkId);
    return ok_({ c: collections_(u, ['kk']) }, 'Status KK diperbarui.');
  });
}
function saveWarga(token, w) {
  return api_(token, ['sekretaris'], function (u) {
    if (!find_('KK', 'kk_id', w.kk_id)) return fail_('KK tidak ditemukan.');
    var isNew = !w.warga_id, id = w.warga_id || 'W' + uid_();
    if (!isNew && !find_('Warga', 'warga_id', id)) return fail_('Anggota tidak ditemukan.');
    validWarga_(w, isNew ? '' : id);
    if (['Islam', 'Kristen', 'Katolik', 'Hindu', 'Buddha', 'Konghucu', 'Lainnya'].indexOf(w.agama) === -1) return fail_('Pilih agama.');
    if (['Belum Kawin', 'Kawin', 'Cerai Hidup', 'Cerai Mati'].indexOf(w.status_pernikahan) === -1) return fail_('Pilih status pernikahan.');
    if (['Kepala Keluarga', 'Istri', 'Anak', 'Famili lain'].indexOf(w.hubungan_kk) === -1) return fail_('Pilih hubungan dalam KK.');
    var rec = { warga_id: id, kk_id: w.kk_id, nik: String(w.nik), nama: w.nama.trim(), tgl_lahir: w.tgl_lahir, no_hp: normHp_(w.no_hp), kontak_darurat: w.kontak_darurat || '', jenis_kelamin: w.jenis_kelamin, agama: w.agama, status_pernikahan: w.status_pernikahan, hubungan_kk: w.hubungan_kk, aktif: 'ya' };
    if (isNew) append_('Warga', [rec]); else update_('Warga', 'warga_id', id, rec);
    if (rec.hubungan_kk === 'Kepala Keluarga') update_('KK', 'kk_id', w.kk_id, { kepala_keluarga: rec.nama });
    log_(u, isNew ? 'tambah_anggota' : 'ubah_anggota', id);
    return ok_({ c: collections_(u, ['kk', 'warga']) }, 'Anggota keluarga tersimpan.');
  });
}
function toggleWarga(token, id) {
  return api_(token, ['sekretaris'], function (u) {
    var w = find_('Warga', 'warga_id', id); if (!w) return fail_('Tidak ditemukan.');
    update_('Warga', 'warga_id', id, { aktif: w.aktif === 'ya' ? 'tidak' : 'ya' }); log_(u, 'toggle_anggota', id);
    return ok_({ c: collections_(u, ['warga']) });
  });
}

// ====================== IURAN & PEMBAYARAN ======================
function terbitTagihan(token, periode, jenis, nominal) {
  return api_(token, ['bendahara'], function (u) {
    nominal = Number(nominal);
    if (!/^[0-9]{4}-(0[1-9]|1[0-2])$/.test(periode)) return fail_('Periode tidak valid.');
    if (!(nominal > 0)) return fail_('Nominal harus lebih dari nol.');
    jenis = jenis || 'Iuran Bulanan';
    var ada = {}; rows_('Tagihan').forEach(function (t) { if (t.periode === periode && t.jenis === jenis) ada[t.kk_id] = 1; });
    var baru = rows_('KK').filter(function (k) { return k.aktif === 'ya' && k.status_hunian !== 'Rumah kosong' && !ada[k.kk_id]; })
      .map(function (k) { return { tagihan_id: 'T' + uid_(), kk_id: k.kk_id, periode: periode, jenis: jenis, nominal: nominal, status: 'Belum Bayar' }; });
    append_('Tagihan', baru); log_(u, 'terbit_tagihan', periode + ' x' + baru.length);
    return ok_({ jumlah: baru.length, c: collections_(u, ['tagihan']), dash: dash_() }, baru.length + ' tagihan diterbitkan' + (baru.length ? '.' : ' (semua KK sudah punya tagihan periode ini).'));
  });
}
function ajukanBukti(token, tagihanId, foto) {
  return api_(token, ['warga'], function (u) {
    var t = find_('Tagihan', 'tagihan_id', tagihanId);
    if (!t || t.kk_id !== u.kk_id) return fail_('Tagihan tidak ditemukan.');
    if (t.status === 'Lunas' || t.status === 'Menunggu Verifikasi') return fail_('Tagihan sudah dibayar atau sedang diverifikasi.');
    if (!foto) return fail_('Unggah bukti pembayaran terlebih dahulu.');
    var fid = saveFile_('Bukti Bayar', foto, 'bukti-' + tagihanId + '.jpg');
    append_('Pembayaran', [{ bayar_id: 'P' + uid_(), tagihan_id: tagihanId, tanggal: today_(), bukti_file_id: fid, status: 'Menunggu Verifikasi', verifikator: '', alasan: '', kas_id: '' }]);
    update_('Tagihan', 'tagihan_id', tagihanId, { status: 'Menunggu Verifikasi' });
    log_(u, 'unggah_bukti', tagihanId);
    return ok_({ c: collections_(u, ['tagihan', 'pembayaran']), dash: dash_() }, 'Bukti terkirim. Menunggu verifikasi Bendahara.');
  });
}
/** Setuju → Lunas + otomatis transaksi Kas (Iuran Warga). Tolak → alasan wajib. */
function verifikasiBayar(token, bayarId, keputusan, alasan) {
  return api_(token, ['bendahara'], function (u) {
    var p = find_('Pembayaran', 'bayar_id', bayarId); if (!p) return fail_('Pembayaran tidak ditemukan.');
    if (p.status !== 'Menunggu Verifikasi') return fail_('Pembayaran ini sudah diproses.');
    var t = find_('Tagihan', 'tagihan_id', p.tagihan_id), k = find_('KK', 'kk_id', t.kk_id);
    if (keputusan === 'Lunas') {
      var kasId = 'K' + uid_();
      append_('Kas', [{ kas_id: kasId, tanggal: today_(), tipe: 'Masuk', kategori: 'Iuran Warga', nominal: t.nominal, keterangan: 'Iuran ' + k.kepala_keluarga + ' • Blok ' + k.blok + ' No. ' + k.no_rumah + ' • ' + periodeLabel_(t.periode), nota_file_id: '', periode: t.periode, kk_id: t.kk_id, bayar_id: bayarId, sumber: 'otomatis' }]);
      update_('Pembayaran', 'bayar_id', bayarId, { status: 'Lunas', verifikator: u.nama, kas_id: kasId });
      update_('Tagihan', 'tagihan_id', t.tagihan_id, { status: 'Lunas' }); log_(u, 'verifikasi_lunas', bayarId);
    } else {
      if (!String(alasan || '').trim()) return fail_('Alasan penolakan wajib diisi.');
      update_('Pembayaran', 'bayar_id', bayarId, { status: 'Ditolak', verifikator: u.nama, alasan: alasan });
      update_('Tagihan', 'tagihan_id', t.tagihan_id, { status: 'Ditolak' }); log_(u, 'verifikasi_tolak', bayarId);
    }
    return ok_({ c: collections_(u, ['tagihan', 'pembayaran', 'kas']), dash: dash_() }, keputusan === 'Lunas' ? 'Pembayaran Lunas & masuk buku kas.' : 'Pembayaran ditolak.');
  });
}
/** Pembatalan verifikasi: satu-satunya jalan menghapus transaksi otomatis. */
function batalVerifikasi(token, bayarId, alasan) {
  return api_(token, ['bendahara'], function (u) {
    var p = find_('Pembayaran', 'bayar_id', bayarId); if (!p || p.status !== 'Lunas') return fail_('Hanya pembayaran Lunas yang bisa dibatalkan.');
    if (!String(alasan || '').trim()) return fail_('Alasan pembatalan wajib diisi.');
    if (p.kas_id) remove_('Kas', 'kas_id', p.kas_id);
    update_('Pembayaran', 'bayar_id', bayarId, { status: 'Menunggu Verifikasi', verifikator: '', kas_id: '', alasan: '' });
    update_('Tagihan', 'tagihan_id', p.tagihan_id, { status: 'Menunggu Verifikasi' });
    log_(u, 'batal_verifikasi', bayarId + ' | ' + alasan);
    return ok_({ c: collections_(u, ['tagihan', 'pembayaran', 'kas']), dash: dash_() }, 'Verifikasi dibatalkan, transaksi kas otomatis dihapus.');
  });
}

// ====================== KAS ======================
var KAT_MASUK = ['Iuran Warga', 'Donasi', 'Lain-lain'], KAT_KELUAR = ['Keamanan', 'Kebersihan', 'Infrastruktur', 'Sosial', 'Lain-lain'];
function saldoKas_() {
  var s = Number(cfg_().saldo_awal) || 0; rows_('Kas').forEach(function (k) { s += k.tipe === 'Masuk' ? k.nominal : -k.nominal; }); return s;
}
function saveTransaksi(token, d) {
  return api_(token, ['bendahara'], function (u) {
    var nom = Number(d.nominal);
    if (!d.tanggal) return fail_('Tanggal tidak boleh kosong.');
    if (!(nom > 0)) return fail_('Nominal harus lebih dari nol.');
    if (['Masuk', 'Keluar'].indexOf(d.tipe) === -1) return fail_('Pilih jenis transaksi.');
    if ((d.tipe === 'Masuk' ? KAT_MASUK : KAT_KELUAR).indexOf(d.kategori) === -1) return fail_('Kategori tidak sesuai jenis transaksi.');
    var periode = /^[0-9]{4}-[0-9]{2}$/.test(d.periode || '') ? d.periode : String(d.tanggal).substr(0, 7);
    var old = d.kas_id ? find_('Kas', 'kas_id', d.kas_id) : null;
    if (d.kas_id && !old) return fail_('Transaksi tidak ditemukan.');
    if (old && old.sumber === 'otomatis') return fail_('Transaksi otomatis tidak bisa diubah. Batalkan lewat pembatalan verifikasi.');
    var sisa = saldoKas_() - (old ? (old.tipe === 'Masuk' ? old.nominal : -old.nominal) : 0);
    if (d.tipe === 'Keluar' && nom > sisa && !d.lanjut) return { success: false, warning: true, message: 'Pengeluaran ' + rpFmt_(nom) + ' melebihi saldo kas ' + rpFmt_(sisa) + '.' };
    var nota = old ? old.nota_file_id : ''; if (d.nota) nota = saveFile_('Nota', d.nota, 'nota-' + Date.now() + '.jpg');
    var rec = { kas_id: old ? old.kas_id : 'K' + uid_(), tanggal: d.tanggal, tipe: d.tipe, kategori: d.kategori, nominal: nom, keterangan: String(d.keterangan || '').trim(), nota_file_id: nota, periode: periode, kk_id: '', bayar_id: '', sumber: 'manual' };
    if (old) { update_('Kas', 'kas_id', old.kas_id, rec); log_(u, 'koreksi_kas', old.kas_id); } else { append_('Kas', [rec]); log_(u, 'tambah_kas', rec.kas_id); }
    return ok_({ c: collections_(u, ['kas']) }, 'Transaksi tersimpan.');
  });
}
function hapusTransaksi(token, kasId) {
  return api_(token, ['bendahara'], function (u) {
    var k = find_('Kas', 'kas_id', kasId); if (!k) return fail_('Transaksi tidak ditemukan.');
    if (k.sumber === 'otomatis') return fail_('Transaksi otomatis tidak bisa dihapus langsung. Gunakan pembatalan verifikasi di menu Iuran.');
    remove_('Kas', 'kas_id', kasId); log_(u, 'hapus_kas', kasId + ' | ' + k.kategori + ' | ' + k.nominal);
    return ok_({ c: collections_(u, ['kas']) }, 'Transaksi dihapus.');
  });
}

// ====================== SURAT ======================
var JENIS_SURAT = ['Pengantar KTP', 'Pengantar KK', 'Pengantar Domisili', 'Pengantar SKTM', 'Pengantar Nikah'];
function ajukanSurat(token, d) {
  return api_(token, ['warga'], function (u) {
    var w = find_('Warga', 'warga_id', d.warga_id);
    if (!w || w.kk_id !== u.kk_id) return fail_('Pilih pemohon dari anggota keluarga Anda.');
    if (JENIS_SURAT.indexOf(d.jenis) === -1) return fail_('Pilih jenis surat.');
    if (!String(d.keperluan || '').trim()) return fail_('Keperluan wajib diisi.');
    append_('Surat', [{ surat_id: 'S' + uid_(), warga_id: w.warga_id, jenis: d.jenis, keperluan: d.keperluan.trim(), status: 'Diajukan', nomor: '', pdf_file_id: '', kode_verifikasi: '', kk_id: u.kk_id, tgl_ajuan: today_(), catatan_draf: '', alasan_tolak: '', tgl_putus: '' }]);
    log_(u, 'ajukan_surat', d.jenis);
    return ok_({ c: collections_(u, ['surat']) }, 'Pengajuan surat terkirim.');
  });
}
function buatDraf(token, suratId, catatan) {
  return api_(token, ['sekretaris'], function (u) {
    var s = find_('Surat', 'surat_id', suratId); if (!s || ['Diajukan', 'Draf Sekretaris'].indexOf(s.status) === -1) return fail_('Surat tidak dapat dibuat draf.');
    update_('Surat', 'surat_id', suratId, { status: 'Draf Sekretaris', catatan_draf: catatan || '' }); log_(u, 'draf_surat', suratId);
    return ok_({ c: collections_(u, ['surat']) }, 'Draf dikirim ke Ketua RT.');
  });
}
function nomorSurat_() {
  var c = cfg_(), d = new Date(), rom = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
  var lk = LockService.getScriptLock(), n; lk.waitLock(20000);
  try { n = (Number(props_().getProperty('NO_URUT_SURAT')) || 0) + 1; props_().setProperty('NO_URUT_SURAT', String(n)); } finally { lk.releaseLock(); }
  return ('000' + n).slice(-3) + '/' + (c.kode_surat || 'RT-LWS') + '/' + rom[d.getMonth()] + '/' + d.getFullYear();
}
function setujuiSurat(token, suratId) {
  return api_(token, ['ketua'], function (u) {
    var s = find_('Surat', 'surat_id', suratId); if (!s || s.status !== 'Draf Sekretaris') return fail_('Surat belum berstatus Draf Sekretaris.');
    var nomor = nomorSurat_(), kode = ('LWS' + uid_()).toUpperCase().substr(0, 10);
    var pdf = suratPdf_(s, nomor, kode, u), f = folder_('PDF Surat').createFile(pdf.setName('Surat-' + nomor.replace(/\//g, '-') + '.pdf'));
    f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    update_('Surat', 'surat_id', suratId, { status: 'Disetujui', nomor: nomor, kode_verifikasi: kode, pdf_file_id: f.getId(), tgl_putus: today_() });
    log_(u, 'setujui_surat', nomor);
    return ok_({ c: collections_(u, ['surat']) }, 'Surat disetujui & PDF dibuat.');
  });
}
function tolakSurat(token, suratId, alasan) {
  return api_(token, ['ketua'], function (u) {
    if (!String(alasan || '').trim()) return fail_('Alasan penolakan wajib diisi.');
    var s = find_('Surat', 'surat_id', suratId); if (!s || ['Diajukan', 'Draf Sekretaris'].indexOf(s.status) === -1) return fail_('Surat tidak dapat ditolak.');
    update_('Surat', 'surat_id', suratId, { status: 'Ditolak', alasan_tolak: alasan, tgl_putus: today_() }); log_(u, 'tolak_surat', suratId);
    return ok_({ c: collections_(u, ['surat']) }, 'Surat ditolak.');
  });
}
/** Halaman verifikasi publik (QR). Hanya data minimum. */
function verifySurat(code) {
  try {
    code = String(code || '').trim().toUpperCase(); if (code.length < 6) return fail_('Kode tidak valid.');
    var s = rows_('Surat').filter(function (x) { return x.kode_verifikasi === code && x.status === 'Disetujui'; })[0];
    if (!s) return ok_({ valid: false }, 'Surat tidak ditemukan atau tidak valid.');
    var w = find_('Warga', 'warga_id', s.warga_id), nm = w ? w.nama.split(' ').map(function (p, i) { return i === 0 ? p : p.charAt(0) + '***'; }).join(' ') : '-';
    var b = getBranding().data;
    return ok_({ valid: true, nomor: s.nomor, jenis: s.jenis, pemohon: nm, tanggal: s.tgl_putus, perumahan: b.nama, logo: b.logo });
  } catch (e) { return fail_(e.message); }
}

// ====================== PDF BERKOP ======================
function kopHtml_() {
  var c = cfg_(), l = logoUri_('logo_daerah_file_id'), r = logoUri_('logo_perumahan_file_id');
  var img = function (u) { return u ? '<img src="' + u + '" width="70" height="70">' : ''; };
  var rtrw = 'RUKUN TETANGGA ' + (c.rt || '...') + ' / RUKUN WARGA ' + (c.rw || '...');
  return '<table width="100%" style="border-bottom:4px double #000;padding-bottom:6px"><tr><td width="80" align="center">' + img(l) + '</td><td align="center" style="font-family:Arial">' +
    '<div style="font-size:16pt;font-weight:bold">' + esc_(c.nama_perumahan || 'PERUMAHAN MUTIARA CUKANG GALIH 2') + '</div><div style="font-size:12pt;font-weight:bold">' + rtrw + '</div>' +
    '<div style="font-size:10pt">' + esc_(c.alamat_kop || 'Desa Cukang Galih, Kecamatan Curug, Kabupaten Tangerang') + '</div></td><td width="80" align="center">' + img(r) + '</td></tr></table>';
}
function rpFmt_(n) { return 'Rp ' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (m) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]; }); }
function pengurus_(jabatan) {
  var k = rows_('Konten').filter(function (x) { return x.tipe === 'pengurus' && x.judul === jabatan; })[0]; return k ? String(k.isi).split('|')[0] : '........................';
}
function qrImg_(url) {
  try { var b = UrlFetchApp.fetch('https://api.qrserver.com/v1/create-qr-code/?size=140x140&data=' + encodeURIComponent(url)).getBlob(); return '<img src="data:image/png;base64,' + Utilities.base64Encode(b.getBytes()) + '" width="90" height="90">'; }
  catch (e) { return ''; }
}
function tglIndo_(s) {
  var m = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'], a = String(s).split('-');
  return a.length === 3 ? (+a[2]) + ' ' + m[+a[1] - 1] + ' ' + a[0] : s;
}
function suratPdf_(s, nomor, kode, ketua) {
  var w = find_('Warga', 'warga_id', s.warga_id), kk = find_('KK', 'kk_id', s.kk_id), c = cfg_();
  var url = ScriptApp.getService().getUrl() + '?v=' + kode;
  var row = function (a, b) { return '<tr><td width="150" valign="top">' + a + '</td><td width="10" valign="top">:</td><td>' + esc_(b) + '</td></tr>'; };
  var html = '<html><body style="font-family:Times New Roman,serif;font-size:12pt;margin:20px">' + kopHtml_() +
    '<div align="center" style="margin-top:18px"><b><u>SURAT ' + esc_(s.jenis.toUpperCase()) + '</u></b><br>Nomor: ' + esc_(nomor) + '</div>' +
    '<p style="margin-top:18px">Yang bertanda tangan di bawah ini, Ketua RT ' + esc_(c.rt || '...') + ' RW ' + esc_(c.rw || '...') + ' ' + esc_(c.nama_perumahan || '') + ', menerangkan bahwa:</p>' +
    '<table width="100%" style="font-size:12pt">' + row('Nama', w.nama) + row('NIK', w.nik) + row('Tempat/Tgl. Lahir', tglIndo_(w.tgl_lahir)) + row('Jenis Kelamin', w.jenis_kelamin) + row('Agama', w.agama) + row('Status Perkawinan', w.status_pernikahan) +
    row('Alamat', 'Blok ' + kk.blok + ' No. ' + kk.no_rumah + ', ' + (c.nama_perumahan || '')) + row('No. KK', kk.no_kk) + '</table>' +
    '<p>Adalah benar warga kami dan berdomisili di alamat tersebut. Surat pengantar ini dibuat untuk keperluan: <b>' + esc_(s.keperluan) + '</b>.</p>' +
    (s.catatan_draf ? '<p>' + esc_(s.catatan_draf) + '</p>' : '') +
    '<p>Demikian surat pengantar ini dibuat untuk dipergunakan sebagaimana mestinya.</p>' +
    '<table width="100%" style="margin-top:20px"><tr><td width="50%" valign="bottom">' + qrImg_(url) + '<div style="font-size:8pt">Pindai QR untuk cek keaslian.<br>Kode: ' + kode + '<br><i>Bukan tanda tangan elektronik tersertifikasi.</i></div></td>' +
    '<td align="center">Cukang Galih, ' + tglIndo_(today_()) + '<br>Ketua RT ' + esc_(c.rt || '...') + '<br><br><br><br><b><u>' + esc_(ketua.nama) + '</u></b></td></tr></table></body></html>';
  return HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf');
}
/** Laporan kas PDF: mode 'bulanan' (tahun, bulan) atau 'tahunan' (tahun). */
function getLaporanPdf(token, mode, tahun, bulan) {
  return api_(token, ['bendahara', 'ketua'], function (u) {
    var kas = rows_('Kas').slice().sort(function (a, b) { return String(a.tanggal) < String(b.tanggal) ? -1 : 1; });
    var rp = rpFmt_, awal = Number(cfg_().saldo_awal) || 0, body = '', judul;
    var th = 'style="border:1px solid #000;padding:4px;background:#0B1238;color:#fff"', td = 'style="border:1px solid #000;padding:4px"', tdr = 'style="border:1px solid #000;padding:4px;text-align:right"';
    if (mode === 'tahunan') {
      judul = 'REKAP KAS TAHUN ' + tahun; var saldo = awal;
      kas.forEach(function (k) { if (kPer_(k).substr(0, 4) < String(tahun)) saldo += k.tipe === 'Masuk' ? k.nominal : -k.nominal; });
      body = '<table width="100%" style="border-collapse:collapse;font-size:10pt"><tr><th ' + th + '>Bulan</th><th ' + th + '>Masuk</th><th ' + th + '>Keluar</th><th ' + th + '>Selisih</th><th ' + th + '>Saldo Akhir</th></tr>';
      for (var m = 1; m <= 12; m++) {
        var p = tahun + '-' + ('0' + m).slice(-2), mi = 0, ke = 0;
        kas.forEach(function (k) { if (kPer_(k) === p) { if (k.tipe === 'Masuk') mi += k.nominal; else ke += k.nominal; } });
        saldo += mi - ke; body += '<tr><td ' + td + '>' + periodeLabel_(p) + '</td><td ' + tdr + '>' + rp(mi) + '</td><td ' + tdr + '>' + rp(ke) + '</td><td ' + tdr + '>' + rp(mi - ke) + '</td><td ' + tdr + '>' + rp(saldo) + '</td></tr>';
      }
      body += '</table>';
    } else {
      var per = tahun + '-' + ('0' + bulan).slice(-2); judul = 'RINCIAN KAS ' + periodeLabel_(per).toUpperCase();
      var sal = awal; kas.forEach(function (k) { if (kPer_(k) < per) sal += k.tipe === 'Masuk' ? k.nominal : -k.nominal; });
      body = '<p style="font-size:10pt">Saldo awal bulan: <b>' + rp(sal) + '</b></p><table width="100%" style="border-collapse:collapse;font-size:10pt"><tr><th ' + th + '>Tanggal</th><th ' + th + '>Kategori</th><th ' + th + '>Keterangan</th><th ' + th + '>Masuk</th><th ' + th + '>Keluar</th><th ' + th + '>Saldo</th></tr>';
      var tm = 0, tk = 0, sub = {};
      kas.filter(function (k) { return kPer_(k) === per; }).forEach(function (k) {
        sal += k.tipe === 'Masuk' ? k.nominal : -k.nominal; if (k.tipe === 'Masuk') tm += k.nominal; else tk += k.nominal;
        sub[k.tipe + ' - ' + k.kategori] = (sub[k.tipe + ' - ' + k.kategori] || 0) + k.nominal;
        body += '<tr><td ' + td + '>' + tglIndo_(k.tanggal) + '</td><td ' + td + '>' + esc_(k.kategori) + '</td><td ' + td + '>' + esc_(k.keterangan) + '</td><td ' + tdr + '>' + (k.tipe === 'Masuk' ? rp(k.nominal) : '') + '</td><td ' + tdr + '>' + (k.tipe === 'Keluar' ? rp(k.nominal) : '') + '</td><td ' + tdr + '>' + rp(sal) + '</td></tr>';
      });
      body += '<tr><td ' + td + ' colspan="3"><b>Total</b></td><td ' + tdr + '><b>' + rp(tm) + '</b></td><td ' + tdr + '><b>' + rp(tk) + '</b></td><td ' + tdr + '><b>' + rp(sal) + '</b></td></tr></table><p style="font-size:10pt"><b>Subtotal per kategori</b></p><ul style="font-size:10pt">' +
        Object.keys(sub).map(function (k) { return '<li>' + esc_(k) + ': ' + rp(sub[k]) + '</li>'; }).join('') + '</ul>';
    }
    var html = '<html><body style="font-family:Arial;margin:18px">' + kopHtml_() + '<h3 align="center" style="margin:14px 0">' + judul + '</h3>' + body +
      '<table width="100%" style="margin-top:30px;font-size:10pt"><tr><td align="center" width="50%">Ketua RT<br><br><br><br><b><u>' + esc_(pengurus_('Ketua RT')) + '</u></b></td><td align="center">Bendahara<br><br><br><br><b><u>' + esc_(pengurus_('Bendahara')) + '</u></b></td></tr></table></body></html>';
    var blob = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf');
    log_(u, 'unduh_laporan_pdf', mode + ' ' + tahun + (bulan ? '-' + bulan : ''));
    return ok_({ name: 'Laporan-Kas-' + tahun + (bulan ? '-' + bulan : '') + '.pdf', mime: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) });
  });
}

// ====================== LAPOR LINGKUNGAN ======================
function kirimLaporan(token, d) {
  return api_(token, ['warga', 'bendahara', 'sekretaris', 'ketua'], function (u) {
    if (!String(d.deskripsi || '').trim()) return fail_('Deskripsi wajib diisi.');
    if (['Kebersihan', 'Keamanan', 'Infrastruktur', 'Sosial', 'Lainnya'].indexOf(d.kategori) === -1) return fail_('Pilih kategori.');
    var f = d.foto ? saveFile_('Foto Laporan', d.foto, 'lap-' + Date.now() + '.jpg') : '';
    append_('Laporan', [{ laporan_id: 'L' + uid_(), user_id: u.user_id, kategori: d.kategori, deskripsi: d.deskripsi.trim(), foto_file_id: f, lokasi: d.lokasi || '', status: 'Baru', tanggal: today_(), tanggapan: '' }]);
    log_(u, 'kirim_laporan', d.kategori); return ok_({ c: collections_(u, ['laporan']) }, 'Laporan terkirim. Terima kasih sudah peduli!');
  });
}
function updateLaporan(token, id, status, tanggapan) {
  return api_(token, ['sekretaris', 'ketua'], function (u) {
    if (['Baru', 'Diproses', 'Selesai'].indexOf(status) === -1) return fail_('Status tidak valid.');
    if (!update_('Laporan', 'laporan_id', id, { status: status, tanggapan: tanggapan || '' })) return fail_('Laporan tidak ditemukan.');
    log_(u, 'update_laporan', id + ' ' + status); return ok_({ c: collections_(u, ['laporan']) }, 'Status laporan diperbarui.');
  });
}

// ====================== PENGUMUMAN & PENGURUS ======================
function saveKonten(token, d) {
  return api_(token, ['sekretaris', 'ketua'], function (u) {
    if (['pengumuman', 'pengurus', 'ronda', 'kerjabakti'].indexOf(d.tipe) === -1) return fail_('Tipe tidak valid.');
    if (!String(d.judul || '').trim()) return fail_('Judul wajib diisi.');
    var rec = { konten_id: d.konten_id || 'C' + uid_(), tipe: d.tipe, judul: d.judul.trim(), isi: d.isi || '', tanggal: d.tanggal || today_(), urutan: Number(d.urutan) || 0 };
    if (d.konten_id) update_('Konten', 'konten_id', d.konten_id, rec); else append_('Konten', [rec]);
    log_(u, 'simpan_konten', rec.tipe + ':' + rec.judul); return ok_({ c: collections_(u, ['konten']) }, 'Tersimpan.');
  });
}
function hapusKonten(token, id) {
  return api_(token, ['sekretaris', 'ketua'], function (u) { remove_('Konten', 'konten_id', id); log_(u, 'hapus_konten', id); return ok_({ c: collections_(u, ['konten']) }, 'Dihapus.'); });
}

// ====================== INVENTARIS & PEMINJAMAN ======================
function saveBarang(token, d) {
  return api_(token, ['sekretaris', 'bendahara'], function (u) {
    if (!String(d.nama || '').trim()) return fail_('Nama barang wajib diisi.');
    if (!(Number(d.jumlah) >= 0)) return fail_('Jumlah tidak valid.');
    if (['Baik', 'Rusak Ringan', 'Rusak Berat'].indexOf(d.kondisi) === -1) return fail_('Pilih kondisi.');
    var old = d.barang_id ? find_('Inventaris', 'barang_id', d.barang_id) : null;
    var foto = old ? old.foto_file_id : ''; if (d.foto) foto = saveFile_('Inventaris', d.foto, 'inv-' + Date.now() + '.jpg');
    var kode = d.kode || (old && old.kode) || 'INV-' + ('000' + (rows_('Inventaris').length + 1)).slice(-3);
    if (rows_('Inventaris').some(function (x) { return x.kode === kode && (!old || x.barang_id !== old.barang_id); })) return fail_('Kode barang sudah dipakai.');
    var rec = { barang_id: old ? old.barang_id : 'B' + uid_(), kode: kode, nama: d.nama.trim(), kategori: d.kategori || 'Perlengkapan', jumlah: Number(d.jumlah), kondisi: d.kondisi, lokasi: d.lokasi || '', tgl_perolehan: d.tgl_perolehan || '', nilai: Number(d.nilai) || 0, foto_file_id: foto };
    if (old) update_('Inventaris', 'barang_id', old.barang_id, rec); else append_('Inventaris', [rec]);
    log_(u, 'simpan_barang', kode); return ok_({ c: collections_(u, ['inventaris']) }, 'Barang tersimpan.');
  });
}
function hapusBarang(token, id) {
  return api_(token, ['sekretaris', 'bendahara'], function (u) {
    if (rows_('Peminjaman').some(function (p) { return p.barang_id === id && p.status === 'Dipinjam'; })) return fail_('Barang masih dipinjam.');
    remove_('Inventaris', 'barang_id', id); log_(u, 'hapus_barang', id); return ok_({ c: collections_(u, ['inventaris']) }, 'Barang dihapus.');
  });
}
function dipinjam_(barangId) { var n = 0; rows_('Peminjaman').forEach(function (p) { if (p.barang_id === barangId && p.status === 'Dipinjam') n += p.jumlah; }); return n; }
/** Warga mengajukan; pengurus mencatat langsung (status Dipinjam). */
function pinjamBarang(token, d) {
  return api_(token, ['warga', 'sekretaris', 'bendahara'], function (u) {
    var b = find_('Inventaris', 'barang_id', d.barang_id), jml = Number(d.jumlah);
    if (!b) return fail_('Barang tidak ditemukan.'); if (!(jml > 0)) return fail_('Jumlah harus lebih dari nol.');
    if (b.kondisi === 'Rusak Berat') return fail_('Barang rusak berat tidak dapat dipinjam.');
    if (!d.tgl_pinjam || !d.tgl_kembali || d.tgl_kembali < d.tgl_pinjam) return fail_('Tanggal kembali tidak boleh sebelum tanggal pinjam.');
    var kk = u.peran === 'warga' ? u.kk_id : d.kk_id; if (!kk || !find_('KK', 'kk_id', kk)) return fail_('Pilih peminjam (KK).');
    if (jml > b.jumlah - dipinjam_(b.barang_id)) return fail_('Stok tersedia tidak cukup.');
    append_('Peminjaman', [{ pinjam_id: 'M' + uid_(), barang_id: b.barang_id, kk_id: kk, jumlah: jml, tgl_pinjam: d.tgl_pinjam, tgl_kembali: d.tgl_kembali, status: u.peran === 'warga' ? 'Diajukan' : 'Dipinjam', tgl_realisasi: '' }]);
    log_(u, 'pinjam_barang', b.kode); return ok_({ c: collections_(u, ['peminjaman']) }, u.peran === 'warga' ? 'Pengajuan pinjam terkirim.' : 'Peminjaman dicatat.');
  });
}
function updatePinjam(token, id, status) {
  return api_(token, ['sekretaris', 'bendahara'], function (u) {
    var p = find_('Peminjaman', 'pinjam_id', id); if (!p) return fail_('Data tidak ditemukan.');
    if (['Dipinjam', 'Dikembalikan', 'Ditolak'].indexOf(status) === -1) return fail_('Status tidak valid.');
    if (status === 'Dipinjam') { var b = find_('Inventaris', 'barang_id', p.barang_id); if (p.jumlah > b.jumlah - dipinjam_(b.barang_id)) return fail_('Stok tidak cukup.'); }
    update_('Peminjaman', 'pinjam_id', id, { status: status, tgl_realisasi: status === 'Dikembalikan' ? today_() : '' });
    log_(u, 'status_pinjam', id + ' ' + status); return ok_({ c: collections_(u, ['peminjaman']) }, 'Status peminjaman diperbarui.');
  });
}

// ====================== PENGATURAN & AKUN (Admin IT) ======================
function saveSettings(token, d) {
  return api_(token, ['admin', 'sekretaris'], function (u) {
    var allow = ['nama_perumahan', 'alamat_kop', 'rt', 'rw', 'kode_surat']; if (u.peran === 'admin') allow = allow.concat(['saldo_awal', 'iuran_default', 'rekening_info']);
    allow.forEach(function (k) { if (d[k] !== undefined) setCfg_(k, String(d[k]).trim()); });
    log_(u, 'simpan_pengaturan', 'kop'); return ok_({ cfg: pubCfg_() }, 'Pengaturan tersimpan.');
  });
}
function pubCfg_() { var c = cfg_(), o = {}; ['nama_perumahan', 'alamat_kop', 'rt', 'rw', 'saldo_awal', 'iuran_default', 'qris_ada', 'rekening_info', 'kode_surat', 'backup_terakhir'].forEach(function (k) { o[k] = c[k] || ''; }); return o; }
function uploadAset(token, jenis, foto) {
  var peran = jenis === 'qris' ? ['admin', 'bendahara'] : ['admin'];
  return api_(token, peran, function (u) {
    var key = { logo_daerah: 'logo_daerah_file_id', logo_perumahan: 'logo_perumahan_file_id', qris: 'qris_file_id' }[jenis];
    if (!key) return fail_('Jenis aset tidak valid.');
    var id = saveFile_('Aset', foto, jenis + '-' + Date.now()); setCfg_(key, id); if (jenis === 'qris') setCfg_('qris_ada', 'ya');
    log_(u, 'unggah_aset', jenis); return ok_({ cfg: pubCfg_() }, 'Berkas tersimpan.');
  });
}
function saveUser(token, d) {
  return api_(token, ['admin'], function (u) {
    if (ROLES.indexOf(d.peran) === -1) return fail_('Peran tidak valid.');
    var hp = normHp_(d.no_hp); if (hp.length < 9) return fail_('No. HP tidak valid.');
    if (d.peran === 'warga' && !find_('KK', 'kk_id', d.kk_id)) return fail_('Akun warga harus ditautkan ke KK.');
    var ex = d.user_id ? find_('Users', 'user_id', d.user_id) : null;
    if (rows_('Users').some(function (x) { return x.no_hp === hp && (!ex || x.user_id !== ex.user_id); })) return fail_('No. HP sudah dipakai akun lain.');
    if (ex) {
      var f = { nama: d.nama, no_hp: hp, peran: d.peran, kk_id: d.kk_id || '', aktif: d.aktif === 'tidak' ? 'tidak' : 'ya' };
      if (d.pin) { if (!/^[0-9]{6}$/.test(d.pin)) return fail_('PIN harus 6 digit.'); f.salt = Utilities.getUuid(); f.pin_hash = hashPin_(d.pin, f.salt); }
      update_('Users', 'user_id', ex.user_id, f); log_(u, 'ubah_akun', ex.user_id);
    } else {
      if (!/^[0-9]{6}$/.test(d.pin || '')) return fail_('PIN awal harus 6 digit.');
      append_('Users', [newUser_(d.nama, hp, d.pin, d.peran, d.kk_id)]); log_(u, 'tambah_akun', hp);
    }
    return ok_({ c: collections_(u, ['users']) }, 'Akun tersimpan.');
  });
}
function backupMingguan() {
  var f = folder_('Backup'), name = 'Backup_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm');
  DriveApp.getFileById(props_().getProperty('SPREADSHEET_ID')).makeCopy(name, f);
  var it = f.getFiles(), all = []; while (it.hasNext()) all.push(it.next());
  all.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); }); all.slice(8).forEach(function (x) { x.setTrashed(true); });
  setCfg_('backup_terakhir', Utilities.formatDate(new Date(), TZ, 'd MMM yyyy HH:mm'));
}
function runBackup(token) { return api_(token, ['admin'], function (u) { backupMingguan(); log_(u, 'backup', 'manual'); return ok_({ cfg: pubCfg_() }, 'Cadangan dibuat.'); }); }
/** Jalankan sekali dari editor untuk jadwal backup mingguan otomatis. */
function pasangTriggerBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupMingguan') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupMingguan').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(2).create();
}

// ====================== DATA CONTOH (Okt–Des 2026) ======================
function seedData_() {
  var N1 = ['Budi', 'Siti', 'Agus', 'Dewi', 'Hendra', 'Rina', 'Joko', 'Ani', 'Dedi', 'Yuni', 'Rudi', 'Lina', 'Eko', 'Maya', 'Fajar', 'Tuti', 'Andi', 'Wati', 'Bambang', 'Sari', 'Yusuf', 'Nur', 'Tono', 'Ratna', 'Imam', 'Fitri', 'Hadi', 'Putri', 'Slamet', 'Endang', 'Doni', 'Rini', 'Wahyu', 'Ika', 'Anwar', 'Lestari'];
  var N2 = ['Santoso', 'Wijaya', 'Pratama', 'Hidayat', 'Saputra', 'Kusuma', 'Nugroho', 'Setiawan', 'Rahmat', 'Firmansyah', 'Utomo', 'Lestari'];
  var p = []; var users = [], kk = [], wg = [], tg = [], by = [], kas = [], bayarOk = {};
  var iuran = 75000, blokList = ['A', 'B', 'C', 'D'];
  users.push(newUser_('Admin IT', '081200000001', '123456', 'admin', ''));
  users.push(newUser_('Pak Ketua RT', '081200000002', '123456', 'ketua', ''));
  users.push(newUser_('Bu Sekretaris', '081200000003', '123456', 'sekretaris', ''));
  users.push(newUser_('Pak Bendahara', '081200000004', '123456', 'bendahara', ''));
  var seq = 0;
  for (var i = 0; i < 36; i++) {
    var blok = blokList[Math.floor(i / 9)], no = (i % 9) + 1, kid = 'KK' + ('00' + (i + 1)).slice(-3), nama = N1[i] + ' ' + N2[i % N2.length];
    var hunian = i % 11 === 10 ? 'Kontrak/Kos' : (i % 17 === 16 ? 'Rumah kosong' : 'Tetap');
    kk.push({ kk_id: kid, no_kk: '3603' + ('000000000000' + (100 + i)).slice(-12), kepala_keluarga: nama, blok: blok, no_rumah: ('0' + no).slice(-2), status_hunian: hunian, alamat: 'Blok ' + blok + ' No. ' + no, no_hp: '0812000010' + ('0' + i).slice(-2), aktif: 'ya', foto_kk_file_id: '' });
    var mk = function (hub, nm, jk, thn, st) { seq++; return { warga_id: 'W' + ('000' + seq).slice(-4), kk_id: kid, nik: '3603' + ('00000000000' + (1000 + seq)).slice(-12), nama: nm, tgl_lahir: thn + '-0' + (1 + seq % 9) + '-1' + (seq % 9), no_hp: '', kontak_darurat: '', jenis_kelamin: jk, agama: seq % 13 === 0 ? 'Kristen' : 'Islam', status_pernikahan: st, hubungan_kk: hub, aktif: 'ya' }; };
    var kep = mk('Kepala Keluarga', nama, 'Laki-laki', 1965 + (i % 25), 'Kawin'); kep.no_hp = '0812000010' + ('0' + i).slice(-2); wg.push(kep);
    if (i % 5 !== 4) wg.push(mk('Istri', N1[(i + 7) % 36] + ' ' + N2[i % N2.length], 'Perempuan', 1968 + (i % 25), 'Kawin'));
    for (var a = 0; a < i % 3; a++) wg.push(mk('Anak', N1[(i + a + 3) % 36] + ' ' + N2[i % N2.length], a % 2 ? 'Perempuan' : 'Laki-laki', 1995 + ((i + a * 4) % 28), 'Belum Kawin'));
    if (i < 8) users.push(newUser_(nama, '0812000010' + ('0' + i).slice(-2), '123456', 'warga', kid));
    if (hunian === 'Rumah kosong') continue;
    ['2026-10', '2026-11', '2026-12'].forEach(function (per, pi) {
      var tid = 'T' + ('0000' + (tg.length + 1)).slice(-5), thr = [0.92, 0.85, 0.6][pi], r = ((i * 37 + pi * 11) % 100) / 100, st = r < thr ? 'Lunas' : (pi === 2 && r < thr + 0.08 ? 'Menunggu Verifikasi' : 'Belum Bayar');
      tg.push({ tagihan_id: tid, kk_id: kid, periode: per, jenis: 'Iuran Bulanan', nominal: iuran, status: st });
      if (st !== 'Belum Bayar') {
        var bid = 'P' + ('0000' + (by.length + 1)).slice(-5), kid2 = 'K' + ('0000' + (kas.length + 1)).slice(-5), d = per + '-' + ('0' + (2 + (i % 20))).slice(-2);
        by.push({ bayar_id: bid, tagihan_id: tid, tanggal: d, bukti_file_id: '', status: st, verifikator: st === 'Lunas' ? 'Pak Bendahara' : '', alasan: '', kas_id: st === 'Lunas' ? kid2 : '' });
        if (st === 'Lunas') kas.push({ kas_id: kid2, tanggal: d, tipe: 'Masuk', kategori: 'Iuran Warga', nominal: iuran, keterangan: 'Iuran ' + nama + ' • Blok ' + blok + ' No. ' + ('0' + no).slice(-2) + ' • ' + periodeLabel_(per), nota_file_id: '', periode: per, kk_id: kid, bayar_id: bid, sumber: 'otomatis' });
      }
    });
  }
  var man = [['2026-10-05', 'Keluar', 'Keamanan', 1500000, 'Honor satpam Oktober'], ['2026-10-12', 'Keluar', 'Kebersihan', 800000, 'Honor petugas kebersihan'], ['2026-10-18', 'Masuk', 'Donasi', 500000, 'Donasi HUT RI'], ['2026-10-25', 'Keluar', 'Sosial', 350000, 'Santunan warga sakit'],
    ['2026-11-04', 'Keluar', 'Keamanan', 1500000, 'Honor satpam November'], ['2026-11-10', 'Keluar', 'Kebersihan', 800000, 'Honor petugas kebersihan'], ['2026-11-15', 'Keluar', 'Infrastruktur', 1200000, 'Perbaikan lampu jalan'], ['2026-11-22', 'Masuk', 'Donasi', 750000, 'Donasi warga'],
    ['2026-12-03', 'Keluar', 'Keamanan', 1500000, 'Honor satpam Desember'], ['2026-12-09', 'Keluar', 'Kebersihan', 800000, 'Honor petugas kebersihan'], ['2026-12-12', 'Keluar', 'Infrastruktur', 950000, 'Perbaikan selokan Blok C'], ['2026-12-14', 'Masuk', 'Lain-lain', 200000, 'Jasa sewa tenda']];
  man.forEach(function (m, i) { kas.push({ kas_id: 'KM' + ('00' + i).slice(-3), tanggal: m[0], tipe: m[1], kategori: m[2], nominal: m[3], keterangan: m[4], nota_file_id: '', periode: m[0].substr(0, 7), kk_id: '', bayar_id: '', sumber: 'manual' }); });
  var sur = [], lap = [], con = [], inv = [], pem = [];
  var w0 = wg[0], k0 = kk[0];
  sur.push({ surat_id: 'S001', warga_id: w0.warga_id, jenis: 'Pengantar KTP', keperluan: 'Perpanjangan KTP', status: 'Diajukan', nomor: '', pdf_file_id: '', kode_verifikasi: '', kk_id: k0.kk_id, tgl_ajuan: '2026-12-15', catatan_draf: '', alasan_tolak: '', tgl_putus: '' });
  sur.push({ surat_id: 'S002', warga_id: wg[3].warga_id, jenis: 'Pengantar Domisili', keperluan: 'Persyaratan kerja', status: 'Draf Sekretaris', nomor: '', pdf_file_id: '', kode_verifikasi: '', kk_id: wg[3].kk_id, tgl_ajuan: '2026-12-10', catatan_draf: '', alasan_tolak: '', tgl_putus: '' });
  lap.push({ laporan_id: 'L001', user_id: users[4].user_id, kategori: 'Infrastruktur', deskripsi: 'Lampu jalan Blok B mati sejak 3 hari.', foto_file_id: '', lokasi: 'Blok B depan No. 4', status: 'Baru', tanggal: '2026-12-16', tanggapan: '' });
  lap.push({ laporan_id: 'L002', user_id: users[5].user_id, kategori: 'Kebersihan', deskripsi: 'Sampah menumpuk di pojok Blok D.', foto_file_id: '', lokasi: 'Blok D pojok', status: 'Diproses', tanggal: '2026-12-11', tanggapan: 'Sudah dijadwalkan kerja bakti.' });
  con.push({ konten_id: 'C001', tipe: 'pengumuman', judul: 'Kerja bakti akhir tahun', isi: 'Minggu, 28 Des 2026 pukul 07.00 di Blok A–D. Mohon membawa peralatan kebersihan.', tanggal: '2026-12-16', urutan: 1 });
  con.push({ konten_id: 'C002', tipe: 'pengumuman', judul: 'Batas pembayaran iuran Desember', isi: 'Iuran bulan Desember ditutup tanggal 25 Des 2026. Bayar lewat QRIS dan unggah bukti di aplikasi.', tanggal: '2026-12-10', urutan: 2 });
  [['Ketua RT', 'Pak Ketua RT|081200000002'], ['Sekretaris', 'Bu Sekretaris|081200000003'], ['Bendahara', 'Pak Bendahara|081200000004']].forEach(function (x, i) { con.push({ konten_id: 'CP' + i, tipe: 'pengurus', judul: x[0], isi: x[1], tanggal: '2026-12-01', urutan: i + 1 }); });
  con.push({ konten_id: 'CR1', tipe: 'ronda', judul: 'Senin', isi: 'Blok A', tanggal: '2026-12-01', urutan: 1 }); con.push({ konten_id: 'CR2', tipe: 'ronda', judul: 'Selasa', isi: 'Blok B', tanggal: '2026-12-01', urutan: 2 });
  inv.push({ barang_id: 'B001', kode: 'INV-001', nama: 'Tenda Pesta 4x6', kategori: 'Perlengkapan Acara', jumlah: 3, kondisi: 'Baik', lokasi: 'Pos Satpam', tgl_perolehan: '2025-03-10', nilai: 4500000, foto_file_id: '' });
  inv.push({ barang_id: 'B002', kode: 'INV-002', nama: 'Kursi Lipat', kategori: 'Perlengkapan Acara', jumlah: 80, kondisi: 'Baik', lokasi: 'Gudang RT', tgl_perolehan: '2025-03-10', nilai: 4000000, foto_file_id: '' });
  inv.push({ barang_id: 'B003', kode: 'INV-003', nama: 'Pengeras Suara', kategori: 'Elektronik', jumlah: 2, kondisi: 'Rusak Ringan', lokasi: 'Pos Satpam', tgl_perolehan: '2024-08-17', nilai: 2200000, foto_file_id: '' });
  inv.push({ barang_id: 'B004', kode: 'INV-004', nama: 'Gerobak Sampah', kategori: 'Kebersihan', jumlah: 2, kondisi: 'Baik', lokasi: 'Gudang RT', tgl_perolehan: '2024-01-05', nilai: 1800000, foto_file_id: '' });
  pem.push({ pinjam_id: 'M001', barang_id: 'B001', kk_id: 'KK005', jumlah: 1, tgl_pinjam: '2026-12-08', tgl_kembali: '2026-12-10', status: 'Dipinjam', tgl_realisasi: '' });
  pem.push({ pinjam_id: 'M002', barang_id: 'B002', kk_id: 'KK002', jumlah: 20, tgl_pinjam: '2026-12-17', tgl_kembali: '2026-12-22', status: 'Dipinjam', tgl_realisasi: '' });
  var cfg = { nama_perumahan: 'PERUMAHAN MUTIARA CUKANG GALIH 2', alamat_kop: 'Desa Cukang Galih, Kecamatan Curug, Kabupaten Tangerang', rt: '..', rw: '..', saldo_awal: 5000000, iuran_default: iuran, kode_surat: 'RT-LWS', no_urut_surat: 0, rekening_info: 'QRIS statis RT — unggah di Pengaturan.' };
  append_('Users', users); append_('KK', kk); append_('Warga', wg); append_('Tagihan', tg); append_('Pembayaran', by); append_('Kas', kas); append_('Surat', sur); append_('Laporan', lap); append_('Konten', con); append_('Inventaris', inv); append_('Peminjaman', pem);
  append_('Pengaturan', Object.keys(cfg).map(function (k) { return { kunci: k, nilai: cfg[k] }; }));
  Logger.log('Akun contoh (PIN 123456): Admin 081200000001 | Ketua 081200000002 | Sekretaris 081200000003 | Bendahara 081200000004 | Warga 081200001000..1007');
}
