/**
 * API Aplikasi Cuti Pegawai (multi-divisi) — Google Apps Script
 * 1. Buka Google Sheet baru → Ekstensi → Apps Script → tempel seluruh isi file ini.
 * 2. Jalankan fungsi setup() sekali (izinkan akses).
 * 3. Terapkan → Deployment baru → Jenis: Aplikasi web → Jalankan sebagai: Saya,
 *    Yang memiliki akses: Siapa saja → Terapkan → salin URL /exec.
 * PIN awal Admin Utama: 123456 (segera ganti dari menu Pengaturan di aplikasi).
 */
const SHEETS = {
  Divisi:     ['kode', 'nama', 'pin', 'admin', 'atasan_nama', 'atasan_nip', 'atasan_jab'],
  Pegawai:    ['id', 'divisi', 'nama', 'nip', 'pangkat', 'jabatan', 'status', 'jk', 'tmt', 'unit', 'telp', 'saldo', 'komp', 'diubah'],
  Cuti:       ['id', 'divisi', 'pid', 'jenis', 'mulai', 'selesai', 'alasan', 'alamat', 'telp', 'status', 'tglAju', 'nomor', 'oleh', 'diubah', 'verif'],
  Libur:      ['t', 'n', 'k'],
  Pengaturan: ['kunci', 'nilai']
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (n) {
    const h = SHEETS[n];
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const d = ss.getSheetByName('Divisi');
  if (d.getLastRow() < 2) {
    d.getRange(2, 1, 1, 7).setNumberFormat('@').setValues([['ADMIN', 'Admin Utama', '123456', 'TRUE', '', '', 'Kepala Sekolah']]);
  }
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
}

function doGet() { return out({ ok: true, pesan: 'API Cuti Pegawai aktif' }); }

function doPost(e) {
  let res;
  try { res = handle(JSON.parse(e.postData.contents)); }
  catch (err) { res = { ok: false, err: String((err && err.message) || err) }; }
  return out(res);
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle(q) {
  if (q.a === 'divisi') return { ok: true, divisi: rows('Divisi').map(function (d) { return { kode: d.kode, nama: d.nama }; }) };
  const me = rows('Divisi').filter(function (d) { return d.kode === String(q.kode) && d.pin === String(q.pin); })[0];
  if (!me) return { ok: false, err: 'Kode divisi atau PIN salah.' };
  const adm = String(me.admin).toUpperCase() === 'TRUE';
  if (q.a === 'login') return { ok: true, me: pub(me) };
  if (q.a === 'load') {
    return {
      ok: true, me: pub(me),
      divisi: rows('Divisi').map(pub),
      peg: rows('Pegawai').filter(function (p) { return adm || p.divisi === me.kode; }).map(parsePeg),
      cuti: rows('Cuti').filter(function (c) { return adm || c.divisi === me.kode; }).map(parseCuti),
      libur: rows('Libur').map(clean),
      set: rows('Pengaturan').map(clean)
    };
  }
  if (q.a === 'batch') {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { (q.ops || []).forEach(function (o) { apply(me, adm, o); }); }
    finally { lock.releaseLock(); }
    return { ok: true };
  }
  return { ok: false, err: 'Perintah tidak dikenal.' };
}

function apply(me, adm, o) {
  const n = o.ent;
  if (!SHEETS[n]) throw new Error('Data tidak dikenal: ' + n);
  const key = o.op === 'put' ? String(o.rec[SHEETS[n][0]]) : String(o.key);
  if (!key) throw new Error('Kunci data kosong.');
  const old = find(n, key);
  if (n === 'Libur' || n === 'Pengaturan') {
    if (!adm) throw new Error('Hanya Admin Utama yang dapat mengubah kalender libur dan pengaturan sekolah.');
  } else if (n === 'Divisi') {
    if (!adm && key !== me.kode) throw new Error('Tidak boleh mengubah divisi lain.');
    if (o.op === 'del' && (!adm || key === me.kode || key === 'ADMIN')) throw new Error('Divisi/akun ini tidak dapat dihapus.');
  } else if (!adm) {
    if (old && old.divisi !== me.kode) throw new Error('Data milik divisi lain.');
    if (o.op === 'put' && String(o.rec.divisi) !== me.kode) throw new Error('Data harus milik divisi Anda.');
  }
  if (o.op === 'del') { if (old) sheet(n).deleteRow(old._row); return; }
  const r = Object.assign({}, o.rec);
  if (n === 'Divisi') {
    if (!r.pin) r.pin = old ? old.pin : '';
    if (!r.pin) throw new Error('PIN divisi wajib diisi.');
    if (!adm) r.admin = old ? old.admin : 'FALSE';
    r.admin = String(r.admin).toUpperCase() === 'TRUE' ? 'TRUE' : 'FALSE';
    if (old && old.kode === me.kode && adm) r.admin = 'TRUE';
    if (key === 'ADMIN' && me.kode !== 'ADMIN') { r.admin = 'TRUE'; r.pin = old ? old.pin : r.pin; }
  }
  if (n === 'Pegawai') { r.saldo = JSON.stringify(r.saldo || {}); r.komp = JSON.stringify(r.komp || {}); }
  if (n === 'Pegawai' || n === 'Cuti') r.diubah = new Date().toISOString();
  if (n === 'Cuti') {
    r.oleh = old && old.oleh ? old.oleh : me.kode;
    r.verif = adm ? (typeof r.verif === 'string' ? r.verif : JSON.stringify(r.verif || {})) : (old ? old.verif : '{}');
  }
  const h = SHEETS[n];
  const sh = sheet(n);
  const row = old ? old._row : sh.getLastRow() + 1;
  const rg = sh.getRange(row, 1, 1, h.length);
  rg.setNumberFormat('@');
  rg.setValues([h.map(function (k) { return r[k] === undefined || r[k] === null ? '' : String(r[k]); })]);
}

function sheet(n) {
  const sh = SpreadsheetApp.getActive().getSheetByName(n);
  if (!sh) throw new Error('Sheet "' + n + '" belum ada. Jalankan setup() dulu.');
  return sh;
}
function str(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}
function rows(n) {
  const sh = sheet(n), h = SHEETS[n], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, h.length).getValues().map(function (v, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = str(v[j]); });
    return o;
  }).filter(function (o) { return o[h[0]] !== ''; });
}
function find(n, key) { return rows(n).filter(function (o) { return o[SHEETS[n][0]] === key; })[0]; }
function parseCuti(c) { const o = clean(c); try { o.verif = JSON.parse(o.verif || '{}'); } catch (e) { o.verif = {}; } return o; }
function clean(o) { const r = Object.assign({}, o); delete r._row; return r; }
function pub(d) { return { kode: d.kode, nama: d.nama, admin: String(d.admin).toUpperCase() === 'TRUE', atasan_nama: d.atasan_nama, atasan_nip: d.atasan_nip, atasan_jab: d.atasan_jab }; }
function parsePeg(p) {
  const o = Object.assign({}, p); delete o._row;
  ['saldo', 'komp'].forEach(function (k) { try { o[k] = JSON.parse(o[k] || '{}'); } catch (e) { o[k] = {}; } });
  return o;
}
