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
 */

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
  return handle_(p);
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

    return out_({ ok: false, err: 'aksi' });
  } finally {
    lock.releaseLock();
  }
}
