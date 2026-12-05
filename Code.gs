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
  'Pesanan sudah diterima',
  'Pesanan selesai',
  'Pesanan batal'
];
const COLS = ['kode', 'waktu', 'nama', 'hp', 'total', 'status', 'ambil', 'rincian', 'update'];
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
    list.push(o);
  }
  return list;
}

function pub_(o) {
  const t = function (d) { return d instanceof Date ? d.toISOString() : String(d || ''); };
  return {
    kode: o.kode, waktu: t(o.waktu), nama: String(o.nama || ''), hp: o.hp,
    total: Number(o.total) || 0, status: String(o.status || ''), ambil: String(o.ambil || ''),
    rincian: String(o.rincian || ''), update: t(o.update)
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
      if (rows_().some(function (r) { return r.kode === kode; })) {
        return out_({ ok: true, kode: kode, status: STATUSES[0] });
      }
      const now = new Date();
      sheet_().appendRow([
        kode, now, nama, "'" + hp, Number(p.total) || 0, STATUSES[0],
        String(p.ambil || '').slice(0, 200), String(p.rincian || '').slice(0, 4000), now
      ]);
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
      if (r.status === STATUSES[3]) setStatus_(r.row, STATUSES[4]);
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
      setStatus_(r.row, st);
      return out_({ ok: true });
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
