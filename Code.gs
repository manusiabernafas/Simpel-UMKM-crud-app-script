/**
 * Backend Google Apps Script (Code.gs)
 * Landing Page UMKM + CRUD Multiplatform (Ringan & Tanpa Setup Rumit)
 * Otomatis membuat & menghubungkan ke Google Sheets saat pertama kali dijalankan.
 */

const SHEET_NAME = 'Katalog_UMKM';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Katalog UMKM — Pastel Store')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5');
}

/**
 * Mengambil atau otomatis membuat Spreadsheet database UMKM
 */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('UMKM_SS_ID');
  let ss;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    ss = SpreadsheetApp.create('Database_UMKM_Katalog');
    props.setProperty('UMKM_SS_ID', ss.getId());
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Nama', 'Kategori', 'Harga', 'Stok', 'Deskripsi', 'Badge']);
    sheet.getRange('A1:G1').setFontWeight('bold').setBackground('#FCE4EC');
    
    // Isi data contoh awal agar landing page langsung tampil menarik
    const sampleData = [
      ['PRD-101', 'Bolu Susu Lembang Pastel', 'Makanan', 35000, 24, 'Tekstur lembut dengan krim susu vanilla dan stroberi pilihan.', 'Terlaris'],
      ['PRD-102', 'Es Kopi Susu Gula Aren', 'Minuman', 18000, 40, 'Perpaduan espresso house blend, susu segar, dan gula aren organik.', 'Favorit'],
      ['PRD-103', 'Tote Bag Kanvas Lukis', 'Kerajinan', 55000, 12, 'Bahan kanvas tebal premium dengan motif pastel lukis tangan.', 'Handmade'],
      ['PRD-104', 'Keripik Pisang Lumer', 'Makanan', 22000, 30, 'Pisang kepok renyah balut cokelat stroberi dan matcha.', 'Baru']
    ];
    sheet.getRange(2, 1, sampleData.length, 7).setValues(sampleData);
  }

  return sheet;
}

/**
 * READ: Mengambil seluruh daftar produk
 */
function getProduk() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  return values
    .filter(row => row[0] !== '')
    .map(row => ({
      id: String(row[0]),
      nama: String(row[1]),
      kategori: String(row[2]),
      harga: Number(row[3]) || 0,
      stok: Number(row[4]) || 0,
      deskripsi: String(row[5]),
      badge: String(row[6] || '')
    }));
}

/**
 * CREATE: Menambah produk baru
 */
function tambahProduk(item) {
  const sheet = getSheet_();
  const id = 'PRD-' + Math.floor(100 + Math.random() * 900) + String(Date.now()).slice(-2);
  const rowData = [
    id,
    item.nama.trim(),
    item.kategori,
    Number(item.harga) || 0,
    Number(item.stok) || 0,
    item.deskripsi.trim(),
    item.badge ? item.badge.trim() : ''
  ];
  sheet.appendRow(rowData);
  return { status: 'ok', message: 'Produk berhasil ditambahkan!', data: getProduk() };
}

/**
 * UPDATE: Memperbarui produk berdasarkan ID
 */
function ubahProduk(item) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Data kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(item.id)) {
      const rowIndex = i + 2;
      sheet.getRange(rowIndex, 2, 1, 6).setValues([[
        item.nama.trim(),
        item.kategori,
        Number(item.harga) || 0,
        Number(item.stok) || 0,
        item.deskripsi.trim(),
        item.badge ? item.badge.trim() : ''
      ]]);
      return { status: 'ok', message: 'Perubahan produk disimpan!', data: getProduk() };
    }
  }
  return { status: 'error', message: 'ID produk tidak ditemukan.' };
}

/**
 * DELETE: Menghapus produk berdasarkan ID
 */
function hapusProduk(id) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { status: 'error', message: 'Data kosong.' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return { status: 'ok', message: 'Produk berhasil dihapus.', data: getProduk() };
    }
  }
  return { status: 'error', message: 'ID produk tidak ditemukan.' };
}
