const APP_NAME = 'SISTEM INVENTARIS GUDANG';
const SHEET_ITEMS = 'Barang';
const SHEET_TX = 'Transaksi';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Buka Apps Script dari Google Sheets terlebih dahulu.');
  let items = ss.getSheetByName(SHEET_ITEMS);
  if (!items) items = ss.insertSheet(SHEET_ITEMS);
  let tx = ss.getSheetByName(SHEET_TX);
  if (!tx) tx = ss.insertSheet(SHEET_TX);

  if (items.getLastRow() === 0) {
    items.appendRow(['Kode Barang', 'Nama Barang', 'Kategori', 'Satuan', 'Stok Awal', 'Stok Saat Ini', 'Stok Minimum', 'Lokasi', 'Dibuat']);
  }
  if (tx.getLastRow() === 0) {
    tx.appendRow(['ID Transaksi', 'Tanggal', 'Jenis', 'Kode Barang', 'Nama Barang', 'Jumlah', 'Satuan', 'Asal/Penerima', 'Keterangan', 'Petugas']);
  }
  [items, tx].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#173b65').setFontColor('#ffffff');
    sh.autoResizeColumns(1, sh.getLastColumn());
  });
  return 'Database siap digunakan.';
}

function getDb_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Database tidak ditemukan. Jalankan setupDatabase terlebih dahulu.');
  const items = ss.getSheetByName(SHEET_ITEMS);
  const tx = ss.getSheetByName(SHEET_TX);
  if (!items || !tx) throw new Error('Sheet database belum tersedia. Jalankan setupDatabase terlebih dahulu.');
  return {ss, items, tx};
}

function getData() {
  const db = getDb_();
  const itemRows = db.items.getDataRange().getValues();
  const txRows = db.tx.getDataRange().getValues();
  const items = itemRows.slice(1).filter(r => r[0]).map(r => ({
    code: String(r[0]), name: String(r[1] || ''), category: String(r[2] || ''),
    unit: String(r[3] || 'pcs'), opening: Number(r[4]) || 0, stock: Number(r[5]) || 0,
    minimum: Number(r[6]) || 0, location: String(r[7] || '')
  }));
  const transactions = txRows.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), date: formatDate_(r[1]), type: String(r[2]), code: String(r[3]),
    name: String(r[4]), qty: Number(r[5]) || 0, unit: String(r[6] || ''),
    party: String(r[7] || ''), note: String(r[8] || ''), staff: String(r[9] || '')
  })).reverse();
  const totalStock = items.reduce((a, x) => a + x.stock, 0);
  return {
    items, transactions,
    summary: {
      itemCount: items.length, totalStock,
      lowStock: items.filter(x => x.stock <= x.minimum).length,
      incoming: transactions.filter(x => x.type === 'MASUK').reduce((a, x) => a + x.qty, 0),
      outgoing: transactions.filter(x => x.type === 'KELUAR').reduce((a, x) => a + x.qty, 0)
    }
  };
}

function saveItem(data) {
  validateText_(data.code, 'Kode barang');
  validateText_(data.name, 'Nama barang');
  validateText_(data.unit, 'Satuan');
  const opening = Math.max(0, Number(data.opening) || 0);
  const minimum = Math.max(0, Number(data.minimum) || 0);
  const db = getDb_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const values = db.items.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).toLowerCase() === String(data.code).trim().toLowerCase()) { row = i + 1; break; }
    }
    if (row > 0) {
      const old = values[row - 1];
      const oldOpening = Number(old[4]) || 0;
      const oldStock = Number(old[5]) || 0;
      const delta = opening - oldOpening;
      db.items.getRange(row, 2, 1, 8).setValues([[
        String(data.name).trim(), String(data.category || '').trim(), String(data.unit).trim(),
        opening, Math.max(0, oldStock + delta), minimum, String(data.location || '').trim(), old[8] || new Date()
      ]]);
    } else {
      db.items.appendRow([String(data.code).trim(), String(data.name).trim(), String(data.category || '').trim(),
        String(data.unit).trim(), opening, opening, minimum, String(data.location || '').trim(), new Date()]);
    }
    return getData();
  } finally { lock.releaseLock(); }
}

function recordMovement(data) {
  const type = String(data.type || '').toUpperCase();
  if (!['MASUK', 'KELUAR'].includes(type)) throw new Error('Jenis transaksi tidak valid.');
  const qty = Number(data.qty);
  if (!Number.isFinite(qty) || qty <= 0) throw new Error('Jumlah harus lebih dari 0.');
  validateText_(data.code, 'Barang');
  const db = getDb_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const rows = db.items.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === String(data.code)) { row = i + 1; break; }
    if (row < 0) throw new Error('Barang tidak ditemukan.');
    const current = Number(rows[row - 1][5]) || 0;
    const next = type === 'MASUK' ? current + qty : current - qty;
    if (next < 0) throw new Error('Stok tidak cukup. Stok tersedia: ' + current);
    db.items.getRange(row, 6).setValue(next);
    const id = 'TRX-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const date = data.date ? new Date(data.date + 'T12:00:00') : new Date();
    if (isNaN(date.getTime())) throw new Error('Tanggal transaksi tidak valid.');
    db.tx.appendRow([id, date, type, rows[row - 1][0], rows[row - 1][1], qty, rows[row - 1][3],
      String(data.party || '').trim(), String(data.note || '').trim(), String(data.staff || '').trim()]);
    return getData();
  } finally { lock.releaseLock(); }
}

function deleteItem(code) {
  const db = getDb_();
  const tx = db.tx.getDataRange().getValues();
  if (tx.slice(1).some(r => String(r[3]) === String(code))) {
    throw new Error('Barang memiliki riwayat transaksi. Data tidak dapat dihapus agar histori tetap aman.');
  }
  const rows = db.items.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(code)) { db.items.deleteRow(i + 1); return getData(); }
  }
  throw new Error('Barang tidak ditemukan.');
}

function formatDate_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (!value) return '';
  const d = new Date(value);
  return isNaN(d.getTime()) ? String(value) : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function validateText_(value, label) {
  if (!String(value || '').trim()) throw new Error(label + ' wajib diisi.');
}
