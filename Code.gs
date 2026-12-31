/**
 * Backend Google Apps Script untuk Kios Tani App — Kelompok Tani Rukun Jaya
 * Cara pakai:
 * 1. Buka Google Sheets baru -> Ekstensi -> Apps Script
 * 2. Hapus kode lama, paste seluruh kode ini, lalu Simpan (Ctrl+S)
 * 3. Klik Deploy -> New deployment -> pilih jenis "Web app"
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Salin URL Web App yang muncul, lalu tempel di menu Profil -> Google Sheets di aplikasi
 */

const SHEETS = {
  CONFIG: 'CONFIG',
  UANG: 'UANG',
  STOK: 'STOK',
  BON: 'BON',
  REKAP: 'REKAP',
  LABA_MT: 'LABA_MT'
};

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheet(name, headers) {
  const ss = getSS();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
  }
  return sh;
}

function readObjects(sheetName) {
  const sh = getSS().getSheetByName(sheetName);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

function writeObjects(sheetName, headers, arr) {
  const sh = ensureSheet(sheetName, headers);
  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  if (arr && arr.length > 0) {
    const rows = arr.map(obj => headers.map(h => (obj[h] !== undefined && obj[h] !== null) ? obj[h] : ''));
    sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'pull';
  if (action === 'pull') {
    const cfgRows = readObjects(SHEETS.CONFIG);
    const config = {};
    cfgRows.forEach(r => {
      if (r.key) {
        config[r.key] = isNaN(r.value) || r.value === '' ? r.value : Number(r.value);
      }
    });
    const result = {
      status: 'ok',
      data: {
        config: config,
        uang: readObjects(SHEETS.UANG),
        stok: readObjects(SHEETS.STOK),
        bon: readObjects(SHEETS.BON),
        rekap: readObjects(SHEETS.REKAP)
      }
    };
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok', message: 'Kios Tani API Aktif' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.action === 'push' && payload.data) {
      const d = payload.data;

      // Simpan CONFIG (key-value)
      const cfgArr = Object.keys(d.config || {}).map(k => ({ key: k, value: d.config[k] }));
      writeObjects(SHEETS.CONFIG, ['key', 'value'], cfgArr);

      // Simpan UANG, STOK, BON, REKAP, LABA_MT
      writeObjects(SHEETS.UANG, ['id', 'tanggal', 'jenis', 'asal', 'tujuan', 'nominal', 'ket', 'refId', 'status'], d.uang || []);
      writeObjects(SHEETS.STOK, ['id', 'tanggal', 'jenis', 'urea', 'phonska', 'organik', 'ket', 'metode', 'snapJual', 'snapBeli', 'snapPoktan', 'snapOps', 'refId', 'bagi', 'status'], d.stok || []);
      writeObjects(SHEETS.BON, ['id', 'tanggal', 'jenis', 'nama', 'nominal', 'ket', 'refId', 'status'], d.bon || []);
      writeObjects(SHEETS.REKAP, ['tanggal', 'kasOperasional', 'modal', 'hppStok'], d.rekap || []);
      writeObjects(SHEETS.LABA_MT, ['periode', 'penjualan', 'kulakanHPP', 'feePoktan', 'biayaOps', 'labaBersih', 'sakUrea', 'sakPhonska', 'sakOrganik'], d.labaMT || []);

      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', message: 'Data berhasil disimpan ke Google Sheets' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Action tidak dikenal' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
