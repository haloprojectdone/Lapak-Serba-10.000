const TZ = 'Asia/Makassar';
const UANG = ['ID','Tanggal','Supplier','Item','Produk','Jumlah','Harga','Total','Catatan','Status'];
const KOLOM = {
  Produk: ['ID','Supplier','Item','Produk','Harga Jual','Modal','Aktif'],
  Stock: ['ID','Tanggal','Jenis','ID Produk','Supplier','Item','Produk','Jumlah','Catatan','Status'],
  Pengeluaran: ['ID','Tanggal','Keterangan','Nominal','Status'],
  Omzet: UANG, Modal: UANG, Profit: UANG
};

/** Jalankan sekali. Hanya mengisi sheet yang masih kosong. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(KOLOM).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n), k = KOLOM[n];
    if (s.getLastRow() === 0) { s.appendRow(k); s.setFrozenRows(1); }
    else if (s.getRange(1, 1, 1, k.length).getValues()[0].join('|') !== k.join('|'))
      throw new Error('Sheet "' + n + '" berisi data dengan kolom berbeda. Ganti namanya (mis. "' + n + ' Lama") lalu jalankan lagi.');
    if (k[1] === 'Tanggal') s.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  });
}

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action === 'stok') out = stokPublik();
    else if (q.action === 'login') out = login(q.data.sandi);
    else {
      if (q.token !== token()) throw new Error('Sesi berakhir, masuk lagi');
      const aksi = { data: semua, catat, masuk, ubah, batal, kembalikan, produk: simpanProduk, keluar: simpanKeluar, batalKeluar }[q.action];
      if (q.action === 'data') out = aksi();
      else {
        const lock = LockService.getScriptLock();
        lock.waitLock(20000);
        try { out = aksi(q.data); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
      }
    }
    out = { ok: true, data: out };
  } catch (err) { out = { ok: false, error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sandiAsli() { return PropertiesService.getScriptProperties().getProperty('SANDI'); }
function token() {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sandiAsli() + ScriptApp.getScriptId()));
}
function login(sandi) {
  const c = CacheService.getScriptCache(), gagal = Number(c.get('gagal') || 0);
  if (gagal >= 10) throw new Error('Terlalu banyak percobaan. Tunggu 10 menit');
  if (!sandiAsli() || sandi !== sandiAsli()) { c.put('gagal', String(gagal + 1), 600); throw new Error('Sandi salah'); }
  return token();
}

const sheet = n => SpreadsheetApp.getActive().getSheetByName(n);
const baca = n => sheet(n).getDataRange().getValues().slice(1);
const tgl = v => v instanceof Date ? Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(v);
const hariIni = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const teks = v => String(v || '').trim().replace(/^[=+\-@]+/, '');
function angka(v, nol) {
  const n = Number(v);
  if (v === '' || v === null || !Number.isInteger(n) || n < (nol ? 0 : 1)) throw new Error('Angka tidak boleh kosong atau negatif');
  return n;
}
function produkSemua() {
  return baca('Produk').map(r => ({ id: r[0], supplier: r[1], item: r[2], produk: r[3], jual: r[4], modal: r[5], aktif: r[6] !== 'Tidak' }));
}
function mutasi() {
  return baca('Stock').map(r => ({ id: r[0], tanggal: tgl(r[1]), jenis: r[2], pid: r[3], supplier: r[4], item: r[5], produk: r[6], jumlah: Number(r[7]), catatan: r[8], batal: r[9] === 'Dibatalkan' }));
}
function sisa(rows, pid, t) {
  return rows.filter(r => !r.batal && r.pid === pid && r.tanggal === t)
    .reduce((s, r) => s + (r.jenis === 'Masuk' ? r.jumlah : -r.jumlah), 0);
}
function stokPublik() {
  const rows = mutasi(), t = hariIni();
  return produkSemua().filter(p => rows.some(r => !r.batal && r.pid === p.id && r.tanggal === t))
    .map(p => ({ supplier: p.supplier, item: p.item, produk: p.produk, sisa: sisa(rows, p.id, t) }));
}
function semua() {
  const total = n => new Map(baca(n).map(r => [r[0], Number(r[7])]));
  const o = total('Omzet'), m = total('Modal'), p = total('Profit');
  return { hariIni: hariIni(), produk: produkSemua(),
    keluar: baca('Pengeluaran').map(r => ({ id: r[0], tanggal: tgl(r[1]), ket: r[2], nominal: Number(r[3]), batal: r[4] === 'Dibatalkan' })),
    rows: mutasi().map(r => Object.assign(r, { omzet: o.get(r.id) || 0, modal: m.get(r.id) || 0, profit: p.get(r.id) || 0 })) };
}

function catat(d) {
  const p = produkSemua().find(x => x.id === d.pid), n = angka(d.jumlah);
  if (!p) throw new Error('Produk tidak ditemukan');
  if (!['Masuk', 'Terjual', 'Kembali'].includes(d.jenis)) throw new Error('Jenis tidak dikenal');
  if (!/^\d{4}-\d\d-\d\d$/.test(d.tanggal)) throw new Error('Tanggal kosong');
  if (d.jenis !== 'Masuk' && n > sisa(mutasi(), p.id, d.tanggal)) throw new Error('Stok tidak cukup');
  const id = Utilities.getUuid(), c = teks(d.catatan);
  sheet('Stock').appendRow([id, d.tanggal, d.jenis, p.id, p.supplier, p.item, p.produk, n, c, 'Aktif']);
  if (d.jenis === 'Terjual')
    [['Omzet', p.jual], ['Modal', p.modal], ['Profit', p.jual - p.modal]].forEach(([s, h]) =>
      sheet(s).appendRow([id, d.tanggal, p.supplier, p.item, p.produk, n, h, h * n, c, 'Aktif']));
}
function masuk(d) {
  d.daftar.forEach(x => angka(x.jumlah));
  d.daftar.forEach(x => catat({ pid: x.pid, jumlah: x.jumlah, jenis: 'Masuk', tanggal: d.tanggal }));
}
function baris(n, id) { return baca(n).findIndex(r => r[0] === id) + 2; }
function cekStok(rows, r) {
  if (sisa(rows, r.pid, r.tanggal) < 0) throw new Error('Stok akan menjadi minus. Koreksi penjualannya dulu');
}
function ubah(d) {
  const rows = mutasi(), r = rows.find(x => x.id === d.id && !x.batal), n = angka(d.jumlah), c = teks(d.catatan);
  if (!r) throw new Error('Transaksi tidak ditemukan');
  r.jumlah = n; cekStok(rows, r);
  sheet('Stock').getRange(baris('Stock', d.id), 8, 1, 2).setValues([[n, c]]);
  if (r.jenis === 'Terjual') ['Omzet', 'Modal', 'Profit'].forEach(s => {
    const i = baris(s, d.id), harga = sheet(s).getRange(i, 7).getValue();
    sheet(s).getRange(i, 6, 1, 4).setValues([[n, harga, harga * n, c]]);
  });
}
function batal(d) {
  const rows = mutasi(), r = rows.find(x => x.id === d.id);
  if (!r) throw new Error('Transaksi tidak ditemukan');
  r.batal = true; cekStok(rows, r);
  ['Stock', 'Omzet', 'Modal', 'Profit'].forEach(s => {
    const i = baris(s, d.id);
    if (i > 1) sheet(s).getRange(i, KOLOM[s].length).setValue('Dibatalkan');
  });
}
function kembalikan(d) {
  const t = hariIni();
  produkSemua().filter(p => p.supplier === d.supplier).forEach(p => {
    const n = sisa(mutasi(), p.id, t);
    if (n > 0) catat({ pid: p.id, jenis: 'Kembali', tanggal: t, jumlah: n });
  });
}
function simpanProduk(d) {
  const jual = angka(d.jual, true), modal = angka(d.modal, true);
  const teksWajib = [d.supplier, d.item, d.produk].map(teks);
  if (teksWajib.some(x => !x)) throw new Error('Supplier, item, dan produk wajib diisi');
  if (modal > jual) throw new Error('Modal melebihi harga jual');
  const i = d.id ? baris('Produk', d.id) : 0;
  if (d.id && i < 2) throw new Error('Produk tidak ditemukan');
  const row = [d.id || Utilities.getUuid(), ...teksWajib, jual, modal, d.aktif === false ? 'Tidak' : 'Ya'];
  if (i) sheet('Produk').getRange(i, 1, 1, 7).setValues([row]); else sheet('Produk').appendRow(row);
}
function simpanKeluar(d) {
  const ket = teks(d.ket), n = angka(d.nominal);
  if (!ket || !/^\d{4}-\d\d-\d\d$/.test(d.tanggal)) throw new Error('Keterangan dan tanggal wajib diisi');
  const i = d.id ? baris('Pengeluaran', d.id) : 0;
  if (d.id && i < 2) throw new Error('Pengeluaran tidak ditemukan');
  if (i) sheet('Pengeluaran').getRange(i, 2, 1, 3).setValues([[d.tanggal, ket, n]]);
  else sheet('Pengeluaran').appendRow([Utilities.getUuid(), d.tanggal, ket, n, 'Aktif']);
}
function batalKeluar(d) {
  const i = baris('Pengeluaran', d.id);
  if (i < 2) throw new Error('Pengeluaran tidak ditemukan');
  sheet('Pengeluaran').getRange(i, 5).setValue('Dibatalkan');
}
