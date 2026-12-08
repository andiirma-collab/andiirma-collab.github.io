/**
 * Choco Fun 13 — server pesanan (Google Apps Script)
 *
 * Cara pasang:
 * 1. Buat Google Sheet baru, misalnya "Pesanan Choco Fun 13".
 * 2. Menu Ekstensi > Apps Script. Hapus isi Code.gs, tempel seluruh file ini, lalu Simpan.
 * 3. Ikon gir (Setelan project) > Properti skrip > Tambahkan properti:
 *      Nama: OWNER_KEY   Nilai: kata sandi pemilik (sama dengan kata sandi di aplikasi)
 * 4. Terapkan > Deployment baru > pilih jenis "Aplikasi web".
 *      Jalankan sebagai: Saya      Yang memiliki akses: Siapa saja
 *    Tekan Terapkan, izinkan akses akun Google, lalu salin URL yang berakhiran /exec.
 * 5. Di halaman pemilik aplikasi, tempel URL itu di "Server pesanan", lalu Simpan.
 *
 * Kalau kode ini diubah, terapkan ulang lewat Terapkan > Kelola deployment > Edit > Versi baru.
 *
 * Penyimpanan foto ke Google Drive: setelah menempel kode ini, pilih fungsi "izinkan" di atas
 * editor lalu tekan Jalankan sekali, dan izinkan akses Google Drive. Setelah itu baru terapkan versi baru.
 */

function izinkan() {
  DriveApp.getRootFolder();
  SpreadsheetApp.getActiveSpreadsheet();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  return 'Izin sudah diberikan';
}

/** Jalankan sekali dari editor untuk menguji penyimpanan foto ke Google Drive. */
function tesFoto() {
  const f = fotoFolder_().createFile(Utilities.newBlob('tes', 'text/plain', 'tes-foto.txt'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  Logger.log('BERHASIL. Folder foto: ' + fotoFolder_().getUrl());
  f.setTrashed(true);
}

const CFG_SHEET = 'Pengaturan';
const CHUNK = 40000;

function cfgSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(CFG_SHEET);
  if (!s) s = ss.insertSheet(CFG_SHEET);
  return s;
}

function readCfg_() {
  const s = cfgSheet_();
  const n = s.getLastRow();
  if (n < 1) return null;
  const txt = s.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0] || '').replace(/^~/, ''); }).join('');
  if (!txt) return null;
  try { return JSON.parse(txt); } catch (e) { return null; }
}

function writeCfg_(obj) {
  const txt = JSON.stringify(obj);
  const s = cfgSheet_();
  s.clear();
  const rows = [];
  for (let i = 0; i < txt.length; i += CHUNK) rows.push(['~' + txt.slice(i, i + CHUNK)]);
  if (rows.length) s.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
}

function sheetBy_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(cols); s.setFrozenRows(1); }
  return s;
}

function limit_(key, max, seconds) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(key) || 0);
  if (n >= max) return false;
  c.put(key, String(n + 1), seconds);
  return true;
}

function fotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOTO_DIR');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Foto Choco Fun 13');
  props.setProperty('FOTO_DIR', f.getId());
  return f;
}

const SHEET_NAME = 'Pesanan';
const STATUSES = [
  'Pesanan masuk',
  'Pesanan diterima',
  'Pesanan diproses',
  'Pesanan dikirim / siap ambil',
  'Pesanan selesai',
  'Pesanan batal'
];
const COLS = ['kode', 'waktu', 'nama', 'hp', 'total', 'status', 'ambil', 'rincian', 'update', 'bayar', 'bukti'];
const CUST_SHEET = 'Pelanggan';
const CUST_COLS = ['hp', 'nama', 'pertama', 'terakhir', 'login'];

function custSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(CUST_SHEET);
  if (!s) {
    s = ss.insertSheet(CUST_SHEET);
    s.appendRow(CUST_COLS);
    s.setFrozenRows(1);
  }
  return s;
}

function doGet() {
  return out_({ ok: true, info: 'Server pesanan Choco Fun 13 aktif' });
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  try {
    if (p.action === 'chat') return chat_(p);
    if (p.action === 'otp') return otp_(p);
    if (p.action === 'fotodata') return fotodata_(p);
    return handle_(p);
  } catch (err) {
    console.error(err);
    return out_({ ok: false, err: 'server', msg: String(err && err.message || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.appendRow(COLS);
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < COLS.length) {
    s.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  }
  return s;
}

function isOwner_(k) {
  const real = PropertiesService.getScriptProperties().getProperty('OWNER_KEY') || '';
  return real.length >= 6 && String(k || '').trim() === real.trim();
}

function cleanHp_(h) {
  h = String(h || '').replace(/\D/g, '');
  if (h.indexOf('62') === 0) h = '0' + h.slice(2);
  return h;
}

function rows_() {
  const v = sheet_().getDataRange().getValues();
  const list = [];
  for (let i = 1; i < v.length; i++) {
    const o = { row: i + 1 };
    COLS.forEach(function (c, j) { o[c] = v[i][j]; });
    o.kode = String(o.kode);
    o.hp = cleanHp_(o.hp);
    if (String(o.status) === 'Pesanan sudah diterima') o.status = 'Pesanan selesai';
    list.push(o);
  }
  return list;
}

function pub_(o) {
  const t = function (d) { return d instanceof Date ? d.toISOString() : String(d || ''); };
  return {
    kode: o.kode, waktu: t(o.waktu), nama: String(o.nama || ''), hp: o.hp,
    total: Number(o.total) || 0, status: String(o.status || ''), ambil: String(o.ambil || ''),
    rincian: String(o.rincian || ''), update: t(o.update),
    bayar: String(o.bayar || ''), bukti: !!String(o.bukti || '')
  };
}

function setStatus_(row, status) {
  const s = sheet_();
  s.getRange(row, 6).setValue(status);
  s.getRange(row, 9).setValue(new Date());
}

function handle_(p) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return out_({ ok: false, err: 'sibuk' }); }
  try {
    const a = String(p.action || '');

    if (a === 'create') {
      const kode = String(p.kode || '').toUpperCase();
      const nama = String(p.nama || '').trim().slice(0, 60);
      const hp = cleanHp_(p.hp);
      if (!/^KUE-\d{6}-[A-Z0-9]{4}$/.test(kode) || !nama || !/^08\d{8,12}$/.test(hp)) {
        return out_({ ok: false, err: 'data' });
      }
      if (waOn_() && !vOk_(hp, p.vt)) return out_({ ok: false, err: 'verif' });
      if (rows_().some(function (r) { return r.kode === kode; })) {
        return out_({ ok: true, kode: kode, status: STATUSES[0] });
      }
      const now = new Date();
      sheet_().appendRow([
        kode, now, nama, "'" + hp, Number(p.total) || 0, STATUSES[0],
        String(p.ambil || '').slice(0, 200), String(p.rincian || '').slice(0, 4000), now, '', ''
      ]);
      notifWa_({ kode: kode, nama: nama, hp: hp, total: Number(p.total) || 0, ambil: String(p.ambil || '') }, STATUSES[0]);
      return out_({ ok: true, kode: kode, status: STATUSES[0] });
    }

    if (a === 'mine') {
      const hp = cleanHp_(p.hp);
      const kodes = (Array.isArray(p.kodes) ? p.kodes : []).map(String).slice(0, 30);
      const list = rows_().filter(function (r) { return r.hp === hp && kodes.indexOf(r.kode) >= 0; }).map(pub_);
      return out_({ ok: true, orders: list });
    }

    if (a === 'confirm') {
      const hp = cleanHp_(p.hp), kode = String(p.kode || '');
      const r = rows_().filter(function (x) { return x.kode === kode && x.hp === hp; })[0];
      if (!r) return out_({ ok: false, err: 'tidak ada' });
      if (r.status === STATUSES[3]) { setStatus_(r.row, STATUSES[4]); notifWa_(r, STATUSES[4]); }
      return out_({ ok: true });
    }

    if (a === 'list') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const list = rows_().reverse().slice(0, 300).map(pub_);
      return out_({ ok: true, orders: list });
    }

    if (a === 'status') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const st = String(p.status || '');
      if (STATUSES.indexOf(st) < 0) return out_({ ok: false, err: 'status' });
      const r = rows_().filter(function (x) { return x.kode === String(p.kode || ''); })[0];
      if (!r) return out_({ ok: false, err: 'tidak ada' });
      const lama = String(r.status || '');
      setStatus_(r.row, st);
      const wa = lama !== st ? notifWa_(r, st) : null;
      return out_({ ok: true, wa: wa });
    }

    if (a === 'bukti') {
      const hp = cleanHp_(p.hp), kode = String(p.kode || '');
      const r = rows_().filter(function (x) { return x.kode === kode && x.hp === hp; })[0];
      if (!r) return out_({ ok: false, err: 'tidak ada' });
      if (waOn_() && !vOk_(hp, p.vt)) return out_({ ok: false, err: 'verif' });
      if (String(r.bayar) === 'Lunas') return out_({ ok: false, err: 'lunas' });
      if (!limit_('bukti:' + hp, 10, 3600)) return out_({ ok: false, err: 'batas' });
      const m = String(p.data || '').match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
      if (!m || m[2].length > 3000000) return out_({ ok: false, err: 'data' });
      const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], 'bukti-' + kode + '-' + Date.now() + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
      const file = buktiFolder_().createFile(blob);
      const s = sheet_();
      s.getRange(r.row, 10).setValue('Menunggu cek');
      s.getRange(r.row, 11).setValue(file.getId());
      s.getRange(r.row, 9).setValue(new Date());
      return out_({ ok: true, bayar: 'Menunggu cek' });
    }

    if (a === 'buktiimg') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const r = rows_().filter(function (x) { return x.kode === String(p.kode || ''); })[0];
      if (!r || !String(r.bukti || '')) return out_({ ok: false, err: 'tidak ada' });
      const b = DriveApp.getFileById(String(r.bukti)).getBlob();
      return out_({ ok: true, data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) });
    }

    if (a === 'bayar') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const v = String(p.bayar || '');
      if (['', 'Menunggu cek', 'Lunas', 'Ditolak'].indexOf(v) < 0) return out_({ ok: false, err: 'data' });
      const r = rows_().filter(function (x) { return x.kode === String(p.kode || ''); })[0];
      if (!r) return out_({ ok: false, err: 'tidak ada' });
      sheet_().getRange(r.row, 10).setValue(v);
      const wa = (v === 'Lunas' || v === 'Ditolak') && String(r.bayar) !== v ? notifWa_(r, v === 'Lunas' ? 'BAYAR_LUNAS' : 'BAYAR_TOLAK') : null;
      return out_({ ok: true, wa: wa });
    }

    if (a === 'notifstat') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      return out_({ ok: true, on: notifOn_(), wa: waOn_() });
    }

    if (a === 'setnotif') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const props = PropertiesService.getScriptProperties();
      if (p.on) props.setProperty('NOTIF_ON', '1'); else props.deleteProperty('NOTIF_ON');
      return out_({ ok: true, on: notifOn_(), wa: waOn_() });
    }

    if (a === 'login') {
      const nama = String(p.nama || '').trim().slice(0, 60);
      const hp = cleanHp_(p.hp);
      if (!nama || !/^08\d{8,12}$/.test(hp)) return out_({ ok: false, err: 'data' });
      const s = custSheet_();
      const v = s.getDataRange().getValues();
      const now = new Date();
      for (let i = 1; i < v.length; i++) {
        if (cleanHp_(v[i][0]) === hp) {
          s.getRange(i + 1, 2).setValue(nama);
          s.getRange(i + 1, 4).setValue(now);
          s.getRange(i + 1, 5).setValue((Number(v[i][4]) || 0) + 1);
          return out_({ ok: true });
        }
      }
      s.appendRow(["'" + hp, nama, now, now, 1]);
      return out_({ ok: true });
    }

    if (a === 'customers') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const t = function (d) { return d instanceof Date ? d.toISOString() : String(d || ''); };
      const v = custSheet_().getDataRange().getValues();
      const list = [];
      for (let i = 1; i < v.length; i++) {
        list.push({ hp: cleanHp_(v[i][0]), nama: String(v[i][1] || ''), pertama: t(v[i][2]), terakhir: t(v[i][3]), login: Number(v[i][4]) || 0 });
      }
      list.sort(function (x, y) { return x.terakhir < y.terakhir ? 1 : -1; });
      return out_({ ok: true, customers: list.slice(0, 1000) });
    }

    if (a === 'getcfg') {
      return out_({ ok: true, cfg: readCfg_() });
    }

    if (a === 'cek') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      return out_({ ok: true });
    }

    if (a === 'savecfg') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const c = p.cfg;
      if (!c || typeof c !== 'object' || Array.isArray(c)) return out_({ ok: false, err: 'data' });
      delete c.auth2;
      if (JSON.stringify(c).length > 400000) return out_({ ok: false, err: 'besar' });
      writeCfg_(c);
      return out_({ ok: true });
    }

    if (a === 'setpw') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const nw = String(p.nw || '').trim();
      if (nw.length < 6) return out_({ ok: false, err: 'pendek' });
      PropertiesService.getScriptProperties().setProperty('OWNER_KEY', nw);
      return out_({ ok: true });
    }

    if (a === 'survei') {
      const hp = cleanHp_(p.hp);
      if (!/^08\d{8,12}$/.test(hp)) return out_({ ok: false, err: 'data' });
      if (!limit_('sv:' + hp, 3, 3600)) return out_({ ok: false, err: 'batas' });
      const t = function (v, n) { return String(v || '').trim().slice(0, n); };
      sheetBy_('Survei', ['waktu', 'nama', 'hp', 'tahu_toko', 'tahu_aplikasi', 'acara', 'alasan'])
        .appendRow([new Date(), t(p.nama, 60), "'" + hp, t(p.t1, 200), t(p.t2, 200), t(p.t3, 200), t(p.alasan, 300)]);
      return out_({ ok: true });
    }

    if (a === 'masukan') {
      const isi = String(p.isi || '').trim().slice(0, 1000);
      if (isi.length < 3) return out_({ ok: false, err: 'data' });
      const hp = cleanHp_(p.hp);
      if (!limit_('mb:' + (hp || 'anon'), 5, 3600)) return out_({ ok: false, err: 'batas' });
      const nilai = Math.max(0, Math.min(5, Math.round(Number(p.nilai) || 0)));
      sheetBy_('Masukan', ['waktu', 'nama', 'hp', 'nilai', 'isi'])
        .appendRow([new Date(), String(p.nama || '').trim().slice(0, 60), hp ? "'" + hp : '', nilai, isi]);
      return out_({ ok: true });
    }

    if (a === 'feedback') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const iso = function (d) { return d instanceof Date ? d.toISOString() : String(d || ''); };
      const rows = function (name, cols, n) {
        const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
        if (!sh || sh.getLastRow() < 2) return [];
        const v = sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).getValues();
        return v.filter(function (r) { return r[0]; }).map(function (r) {
          const o = {}; cols.forEach(function (c, i) { o[c] = c === 'waktu' ? iso(r[i]) : (c === 'hp' ? cleanHp_(r[i]) : r[i]); }); return o;
        }).reverse().slice(0, n);
      };
      return out_({ ok: true,
        survei: rows('Survei', ['waktu', 'nama', 'hp', 't1', 't2', 't3', 'alasan'], 1000),
        masukan: rows('Masukan', ['waktu', 'nama', 'hp', 'nilai', 'isi'], 500) });
    }

    if (a === 'verif') {
      const hp = cleanHp_(p.hp);
      const kode = String(p.kode || '').replace(/\D/g, '');
      if (!/^08\d{8,12}$/.test(hp) || kode.length !== 6) return out_({ ok: false, err: 'data' });
      if (revOn_() && hp === REVIEW_HP) {
        if (kode !== revCode_()) return out_({ ok: false, err: 'salah' });
        const rvt = Utilities.getUuid();
        vSheet_().appendRow(["'" + hp, rvt, new Date()]);
        return out_({ ok: true, vt: rvt });
      }
      const c = CacheService.getScriptCache();
      const n = Number(c.get('otpn:' + hp) || 0);
      if (n >= 5) return out_({ ok: false, err: 'batas' });
      const real = c.get('otp:' + hp);
      if (!real) return out_({ ok: false, err: 'kadaluarsa' });
      if (real !== kode) { c.put('otpn:' + hp, String(n + 1), 600); return out_({ ok: false, err: 'salah' }); }
      c.remove('otp:' + hp); c.remove('otpn:' + hp);
      const vt = Utilities.getUuid();
      vSheet_().appendRow(["'" + hp, vt, new Date()]);
      return out_({ ok: true, vt: vt });
    }

    if (a === 'revstat') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      return out_({ ok: true, on: revOn_(), hp: REVIEW_HP, code: revCode_() });
    }

    if (a === 'setrev') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const props = PropertiesService.getScriptProperties();
      const code = String(p.code || '').replace(/\D/g, '');
      if (code && code.length !== 6) return out_({ ok: false, err: 'data' });
      if (code) props.setProperty('REVIEW_CODE', code);
      if (p.on) props.setProperty('REVIEW_ON', '1'); else props.deleteProperty('REVIEW_ON');
      return out_({ ok: true, on: revOn_(), hp: REVIEW_HP, code: revCode_() });
    }

    if (a === 'wastat') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      return out_({ ok: true, on: waOn_() });
    }

    if (a === 'setwa') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const k = String(p.wa || '').trim();
      const props = PropertiesService.getScriptProperties();
      if (!k) { props.deleteProperty('FONNTE_TOKEN'); return out_({ ok: true }); }
      if (!/^[A-Za-z0-9_\-+!@#.]{8,200}$/.test(k)) return out_({ ok: false, err: 'data' });
      props.setProperty('FONNTE_TOKEN', k);
      return out_({ ok: true });
    }

    if (a === 'aistat') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      return out_({ ok: true, on: !!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') });
    }

    if (a === 'setai') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const k = String(p.ai || '').trim();
      const props = PropertiesService.getScriptProperties();
      if (!k) { props.deleteProperty('GEMINI_KEY'); return out_({ ok: true }); }
      if (!/^[A-Za-z0-9_\-]{20,120}$/.test(k)) return out_({ ok: false, err: 'data' });
      props.setProperty('GEMINI_KEY', k);
      return out_({ ok: true });
    }

    if (a === 'hapusdata') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm.ss');
      const kosongkan = function (sh, nama) {
        const last = sh.getLastRow();
        if (last < 2) return;
        sh.copyTo(ss).setName('Cadangan ' + nama + ' ' + stamp);
        sh.getRange(2, 1, last - 1, Math.max(1, sh.getLastColumn())).clearContent();
      };
      if (p.pesanan) kosongkan(sheet_(), 'Pesanan');
      if (p.pelanggan) kosongkan(custSheet_(), 'Pelanggan');
      return out_({ ok: true });
    }

    if (a === 'foto') {
      if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
      const m = String(p.data || '').match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
      if (!m || m[2].length > 4000000) return out_({ ok: false, err: 'data' });
      const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], 'kue-' + Date.now() + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
      const file = fotoFolder_().createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out_({ ok: true, id: file.getId() });
    }

    return out_({ ok: false, err: 'aksi' });
  } finally {
    lock.releaseLock();
  }
}

/* ===== Asisten AI (Gemini) untuk tanya produk ===== */
const AI_MODELS = ['gemini-3.1-flash-lite', 'gemini-flash-latest', 'gemini-2.5-flash-lite'];

/* ---------- verifikasi nomor WhatsApp (kode OTP lewat Fonnte) ---------- */
/** Foto katalog/topper sebagai data (untuk ditampilkan di kue 3D). Hanya file di folder foto toko. */
function fotodata_(p) {
  const id = String(p.id || '');
  if (!/^[A-Za-z0-9_-]{20,90}$/.test(id)) return out_({ ok: false, err: 'data' });
  if (!limit_('fotodata:menit', 300, 60)) return out_({ ok: false, err: 'batas' });
  let f;
  try { f = DriveApp.getFileById(id); } catch (e) { return out_({ ok: false, err: 'tidak ada' }); }
  const dir = fotoFolder_().getId();
  let ok = false;
  const it = f.getParents();
  while (it.hasNext()) { if (it.next().getId() === dir) { ok = true; break; } }
  if (!ok) return out_({ ok: false, err: 'auth' });
  const b = f.getBlob();
  const bytes = b.getBytes();
  if (bytes.length > 4000000) return out_({ ok: false, err: 'besar' });
  return out_({ ok: true, data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(bytes) });
}

/* ---------- WhatsApp otomatis ke pelanggan & bukti transfer ---------- */
function notifOn_() {
  return PropertiesService.getScriptProperties().getProperty('NOTIF_ON') === '1' && waOn_();
}

function buktiFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('BUKTI_DIR');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Bukti Transfer Chocofun13');
  props.setProperty('BUKTI_DIR', f.getId());
  return f;
}

function rpTxt_(n) {
  return 'Rp' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

/** Kirim WhatsApp ke pelanggan. Tidak pernah menggagalkan proses utama. */
function notifWa_(o, jenis) {
  try {
    if (!notifOn_()) return null;
    const hp = cleanHp_(o.hp);
    if (!/^08\d{8,12}$/.test(hp) || hp === REVIEW_HP) return null;
    const nama = String(o.nama || 'Kak').split(' ')[0];
    const kode = '*' + String(o.kode) + '*';
    const ambil = String(o.ambil || '');
    let t = '';
    if (jenis === STATUSES[0]) {
      t = 'Halo ' + nama + ', pesanan ' + kode + ' sudah kami terima 🎂\n' +
        (Number(o.total) > 0 ? 'Total: ' + rpTxt_(o.total) + '\n' : 'Total akhir akan dikonfirmasi admin.\n') +
        (ambil ? 'Pengambilan: ' + ambil + '\n' : '') +
        '\nSilakan transfer ke rekening resmi Chocofun13 yang tertera di aplikasi, lalu unggah bukti transfer di menu *Pesanan saya*.';
    } else if (jenis === STATUSES[1]) {
      t = 'Halo ' + nama + ', pesanan ' + kode + ' sudah dikonfirmasi dan masuk antrean pembuatan 👍';
    } else if (jenis === STATUSES[2]) {
      t = 'Halo ' + nama + ', kue pesanan ' + kode + ' sedang kami buat 👩‍🍳';
    } else if (jenis === STATUSES[3]) {
      t = 'Halo ' + nama + ', kue pesanan ' + kode + ' sudah siap! 🎉' + (ambil ? '\n' + ambil : '') +
        '';
    } else if (jenis === STATUSES[4]) {
      t = 'Pesanan ' + kode + ' selesai. Terima kasih sudah memesan di Chocofun13! 💕\nKritik & saran Anda bisa dikirim lewat aplikasi.';
    } else if (jenis === STATUSES[5]) {
      t = 'Halo ' + nama + ', pesanan ' + kode + ' dibatalkan. Hubungi WhatsApp toko bila ada pertanyaan.';
    } else if (jenis === 'BAYAR_LUNAS') {
      t = 'Halo ' + nama + ', pembayaran pesanan ' + kode + ' sudah kami terima ✅ Terima kasih!';
    } else if (jenis === 'BAYAR_TOLAK') {
      t = 'Halo ' + nama + ', bukti transfer pesanan ' + kode + ' belum sesuai. Mohon periksa nominal/rekening lalu unggah ulang di menu Pesanan saya, atau hubungi WhatsApp toko.';
    }
    if (!t) return null;
    const j = waSend_(hp, t + '\n\n— Chocofun13');
    return j.status ? 'terkirim' : 'gagal: ' + String(j.reason || j.detail || '');
  } catch (e) {
    return 'gagal: ' + String(e && e.message || e);
  }
}

/* nomor uji untuk peninjau Google Play: masuk dengan kode tetap, tanpa kirim WhatsApp */
const REVIEW_HP = '081300001313';
function revOn_() {
  return PropertiesService.getScriptProperties().getProperty('REVIEW_ON') === '1';
}
function revCode_() {
  return PropertiesService.getScriptProperties().getProperty('REVIEW_CODE') || '131313';
}

function waOn_() {
  return !!PropertiesService.getScriptProperties().getProperty('FONNTE_TOKEN');
}

function vSheet_() {
  return sheetBy_('Verifikasi WA', ['hp', 'token', 'waktu']);
}

function vOk_(hp, vt) {
  vt = String(vt || '');
  if (vt.length < 20) return false;
  const v = vSheet_().getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][1]) === vt && cleanHp_(v[i][0]) === hp) return true;
  }
  return false;
}

function waSend_(hp, msg) {
  const token = PropertiesService.getScriptProperties().getProperty('FONNTE_TOKEN') || '';
  const r = UrlFetchApp.fetch('https://api.fonnte.com/send', {
    method: 'post', headers: { Authorization: token },
    payload: { target: hp, message: msg, countryCode: '62' }, muteHttpExceptions: true
  });
  let j = {};
  try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) {}
  return j;
}

function otp_(p) {
  const hp = cleanHp_(p.hp);
  if (!/^08\d{8,12}$/.test(hp)) return out_({ ok: false, err: 'data' });
  if (p.tes) {
    if (!isOwner_(p.key)) return out_({ ok: false, err: 'auth' });
    if (!waOn_()) return out_({ ok: false, err: 'off' });
    const t = waSend_(hp, 'Tes dari aplikasi Pesan Kue Chocofun13. Pengiriman kode verifikasi WhatsApp sudah berjalan.');
    return out_(t.status ? { ok: true } : { ok: false, err: 'kirim', msg: String(t.reason || t.detail || '') });
  }
  if (revOn_() && hp === REVIEW_HP) return out_({ ok: true });
  if (!waOn_()) return out_({ ok: true, off: true });
  if (!limit_('otp:' + hp + ':n', 3, 900)) return out_({ ok: false, err: 'batas' });
  if (!limit_('otp:hari', 500, 21600)) return out_({ ok: false, err: 'batas' });
  const kode = String(Math.floor(100000 + Math.random() * 900000));
  const c = CacheService.getScriptCache();
  c.put('otp:' + hp, kode, 600);
  c.remove('otpn:' + hp);
  const j = waSend_(hp, '*' + kode + '* adalah kode verifikasi Pesan Kue Chocofun13.\n\nBerlaku 10 menit. Jangan berikan kode ini kepada siapa pun, termasuk yang mengaku dari Chocofun13.');
  if (!j.status) return out_({ ok: false, err: 'kirim', msg: String(j.reason || j.detail || '') });
  return out_({ ok: true });
}

function chat_(p) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_KEY');
  if (!key) return out_({ ok: false, err: 'nokey' });

  // Batasi pemakaian: per nomor HP 15 pesan / 10 menit, total 400 pesan / hari.
  const cache = CacheService.getScriptCache();
  const who = 'c:' + String(p.hp || 'anon').replace(/\D/g, '').slice(0, 15);
  const n = Number(cache.get(who) || 0);
  if (n >= 15) return out_({ ok: false, err: 'batas' });
  cache.put(who, String(n + 1), 600);
  const dayKey = 'd:' + Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyyMMdd');
  const d = Number(cache.get(dayKey) || 0);
  if (d >= 400) return out_({ ok: false, err: 'batas' });
  cache.put(dayKey, String(d + 1), 21600);

  const info = String(p.info || '').slice(0, 6000);
  const msgs = (Array.isArray(p.msgs) ? p.msgs : []).slice(-10)
    .map(function (m) { return { role: m && m.r === 'a' ? 'model' : 'user', parts: [{ text: String(m && m.t || '').slice(0, 600) }] }; })
    .filter(function (m) { return m.parts[0].text; });
  if (!msgs.length || msgs[msgs.length - 1].role !== 'user') return out_({ ok: false, err: 'data' });
  while (msgs.length && msgs[0].role !== 'user') msgs.shift();

  const sys = 'Kamu adalah asisten layanan pelanggan toko kue "Choco Fun 13 - Cake & Buket Makassar" di dalam aplikasi pemesanan. ' +
    'Jawab dalam bahasa Indonesia yang ramah dan sopan (panggil pelanggan "kak"), singkat dan jelas (maksimal 5 kalimat, boleh pakai daftar pendek). ' +
    'Gunakan HANYA informasi toko di bawah. Jangan mengarang harga, stok, promo, diskon, atau jadwal yang tidak tertulis. ' +
    'Kalau jawabannya tidak ada di info toko (misalnya desain sangat khusus, ketersediaan hari ini, harga ukuran "tanya harga", biaya antar), katakan dengan jujur dan sarankan menghubungi WhatsApp toko. ' +
    'Untuk pembayaran, sebutkan hanya rekening resmi yang tertulis. Jangan meminta data kartu, PIN, atau kode OTP. ' +
    'Kalau pertanyaan di luar urusan toko kue, arahkan kembali dengan sopan ke produk dan pemesanan.\n\nINFO TOKO:\n' + info;

  const body = {
    systemInstruction: { parts: [{ text: sys }] },
    contents: msgs,
    generationConfig: { temperature: 0.4, maxOutputTokens: 500 }
  };
  const models = (props.getProperty('GEMINI_MODEL') ? [props.getProperty('GEMINI_MODEL')] : []).concat(AI_MODELS);
  let last = '';
  for (let i = 0; i < models.length; i++) {
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(body), muteHttpExceptions: true
    });
    const code = r.getResponseCode();
    let j = {};
    try { j = JSON.parse(r.getContentText()); } catch (e) {}
    if (code === 200) {
      const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
      const text = parts.map(function (x) { return x.text || ''; }).join('').trim();
      return out_({ ok: true, reply: text || 'Maaf kak, aku belum bisa menjawab itu. Silakan tanya lewat WhatsApp toko ya.' });
    }
    last = (j.error && j.error.message) || ('HTTP ' + code);
    if (code !== 404 && code !== 400) break;
  }
  return out_({ ok: false, err: 'ai', msg: String(last).slice(0, 200) });
}

