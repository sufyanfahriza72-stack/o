/**
 * MUSAFA MOBILE - Sistem Manajemen Agenda dan Tugas
 * Backend Google Apps Script (Web App + API REST JSON)
 * Terhubung ke Spreadsheet ID: 177PCcDP638NfZCodr79eETVR5QcmsHbDDsWu0qEyM8s
 */

const SPREADSHEET_ID = '177PCcDP638NfZCodr79eETVR5QcmsHbDDsWu0qEyM8s';
const FOLDER_UNDANGAN_NAME = 'MUSAFA_Undangan_PDF';

// Struktur Header Resmi per Sheet (sesuai struktur MUSAFA)
const SCHEMA = {
  Agenda: ['ID', 'Judul', 'Lokasi', 'JatuhTempo', 'Durasi', 'Prioritas', 'Status', 'DisposisiKepada', 'TamuKhusus', 'Notulensi', 'CreatedAt', 'TanggalMasuk', 'UndanganPDF'],
  Pelajaran: ['ID', 'NamaMapel', 'NamaGuru', 'Hari', 'WaktuMulai', 'WaktuSelesai'],
  Ujian: ['ID', 'Hari', 'Jam', 'NamaMapel', 'StatusAktif'],
  Tugas: ['ID', 'Deadline', 'NamaMapel', 'NamaGuru', 'DetailTugas', 'Selesai'],
  Notulensi: ['ID', 'AgendaID', 'Judul', 'Isi', 'TokenTTE', 'Penandatangan', 'Jabatan', 'Tanggal', 'NomorSurat'],
  Surat: ['ID', 'NomorSurat', 'Perihal', 'TanggalSurat', 'TokenTTE'],
  LogNotifikasi: ['KeyNotif', 'WaktuKirim']
};

/**
 * Entry point Web App (jika di-deploy langsung di Google Apps Script)
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleApiRequest(e.parameter.action, e.parameter, null);
  }
  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('MUSAFA Mobile — Sistem Manajemen Agenda dan Tugas')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

/**
 * Entry point POST (untuk Frontend eksternal seperti Netlify / PWA / Localhost)
 */
function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = body.action || (e.parameter && e.parameter.action) || '';
    return handleApiRequest(action, e.parameter || {}, body);
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Inisialisasi & Validasi Sheet
 */
function getSpreadsheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Object.keys(SCHEMA).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(SCHEMA[sheetName]);
    } else if (sheet.getLastRow() === 0) {
      sheet.appendRow(SCHEMA[sheetName]);
    }
  });
  return ss;
}

/**
 * Router Utama API (Dipanggil oleh google.script.run maupun fetch POST)
 */
function processClientRequest(payload) {
  const action = payload.action;
  const ss = getSpreadsheet();
  const now = new Date();

  try {
    // 1. AMBIL SEMUA DATA & AUTO-UPDATE STATUS AGENDA LEWAT JATUH TEMPO
    if (action === 'getAllData') {
      autoUpdateExpiredAgenda(ss, now);
      return {
        status: 'success',
        serverTime: now.toISOString(),
        data: {
          agenda: readSheetAsObjects(ss, 'Agenda'),
          pelajaran: readSheetAsObjects(ss, 'Pelajaran'),
          ujian: readSheetAsObjects(ss, 'Ujian'),
          tugas: readSheetAsObjects(ss, 'Tugas'),
          notulensi: readSheetAsObjects(ss, 'Notulensi'),
          surat: readSheetAsObjects(ss, 'Surat'),
          logNotifikasi: readSheetAsObjects(ss, 'LogNotifikasi')
        }
      };
    }

    // 2. VALIDASI PIN ADMIN ("FT" - disimpan di server agar aman)
    if (action === 'verifyPin') {
      const isValid = String(payload.pin || '').trim() === 'FT';
      return { status: isValid ? 'success' : 'error', valid: isValid };
    }

    // 3. GENERATE TOKEN TTE DINAMIS PER MENIT (Sinkron Waktu Server)
    if (action === 'getDynamicToken') {
      const tokenInfo = generateMinuteToken(now);
      return { status: 'success', ...tokenInfo };
    }

    // 4. VERIFIKASI TOKEN TTE
    if (action === 'verifyToken') {
      const current = generateMinuteToken(now);
      const prev = generateMinuteToken(new Date(now.getTime() - 60000));
      const input = String(payload.token || '').trim().toUpperCase();
      const valid = (input === current.token || input === prev.token);
      return { status: valid ? 'success' : 'error', valid: valid };
    }

    // 5. UPLOAD UNDANGAN PDF KE GOOGLE DRIVE
    if (action === 'uploadUndanganPdf') {
      const fileUrl = savePdfToDrive(payload.fileName, payload.base64Data);
      return { status: 'success', url: fileUrl };
    }

    // 6. CRUD GENERIK UNTUK SEMUA TABEL
    if (action === 'saveRecord') {
      const table = payload.table;
      const record = payload.record || {};
      if (!SCHEMA[table]) throw new Error('Tabel tidak ditemukan: ' + table);

      // Verifikasi PIN untuk operasi tulis pada tabel sensitif
      const protectedTables = ['Agenda', 'Pelajaran', 'Ujian', 'Tugas', 'Surat'];
      if (protectedTables.includes(table) && String(payload.pin || '').trim() !== 'FT') {
        throw new Error('PIN Otorisasi tidak valid!');
      }

      const sheet = ss.getSheetByName(table);
      const headers = SCHEMA[table];
      const isEdit = Boolean(record.ID);

      if (!isEdit) {
        record.ID = generateId(table);
        if (table === 'Agenda' && !record.CreatedAt) {
          record.CreatedAt = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
        }
        if (table === 'Notulensi' && !record.NomorSurat) {
          record.NomorSurat = generateNomorNotulensi(sheet, now);
        }
        const rowValues = headers.map(h => record[h] !== undefined ? record[h] : '');
        sheet.appendRow(rowValues);
      } else {
        const data = sheet.getDataRange().getValues();
        let updated = false;
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][0]) === String(record.ID)) {
            const updatedRow = headers.map((h, idx) => record[h] !== undefined ? record[h] : data[i][idx]);
            sheet.getRange(i + 1, 1, 1, headers.length).setValues([updatedRow]);
            updated = true;
            break;
          }
        }
        if (!updated) throw new Error('Data dengan ID ' + record.ID + ' tidak ditemukan.');
      }

      return { status: 'success', record: record };
    }

    if (action === 'deleteRecord') {
      const table = payload.table;
      const id = String(payload.id || '');
      if (!SCHEMA[table]) throw new Error('Tabel tidak ditemukan: ' + table);

      const protectedTables = ['Agenda', 'Pelajaran', 'Ujian', 'Tugas', 'Surat'];
      if (protectedTables.includes(table) && String(payload.pin || '').trim() !== 'FT') {
        throw new Error('PIN Otorisasi tidak valid!');
      }

      const sheet = ss.getSheetByName(table);
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === id) {
          sheet.deleteRow(i + 1);
          return { status: 'success', deletedId: id };
        }
      }
      throw new Error('Data tidak ditemukan untuk dihapus.');
    }

    if (action === 'logNotification') {
      const sheet = ss.getSheetByName('LogNotifikasi');
      sheet.appendRow([payload.keyNotif, Utilities.formatDate(now, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss')]);
      return { status: 'success' };
    }

    throw new Error('Aksi tidak dikenali: ' + action);
  } catch (err) {
    return { status: 'error', message: err.message || String(err) };
  }
}

function handleApiRequest(action, params, body) {
  const payload = Object.assign({}, params, body || {}, { action: action });
  const result = processClientRequest(payload);
  return jsonResponse(result);
}

/**
 * Membaca Sheet menjadi Array of Objects
 */
function readSheetAsObjects(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0];
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i].join('').trim() === '') continue;
    const obj = {};
    headers.forEach((h, idx) => {
      let val = values[i][idx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
      }
      obj[h] = val !== undefined && val !== null ? String(val) : '';
    });
    rows.push(obj);
  }
  return rows;
}

/**
 * Otomatis mengubah status Agenda menjadi "Selesai" jika telah melewati JatuhTempo (termasuk durasi Full Day)
 */
function autoUpdateExpiredAgenda(ss, now) {
  const sheet = ss.getSheetByName('Agenda');
  if (!sheet || sheet.getLastRow() <= 1) return;
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxJatuhTempo = headers.indexOf('JatuhTempo');
  const idxDurasi = headers.indexOf('Durasi');
  const idxStatus = headers.indexOf('Status');

  if (idxJatuhTempo === -1 || idxStatus === -1) return;

  for (let i = 1; i < values.length; i++) {
    const status = String(values[i][idxStatus] || '').trim();
    if (status === 'Selesai') continue;
    const jtRaw = values[i][idxJatuhTempo];
    if (!jtRaw) continue;

    const startDt = new Date(jtRaw);
    if (isNaN(startDt.getTime())) continue;

    let endDt = new Date(startDt.getTime());
    const durasi = String(values[i][idxDurasi] || '');
    if (durasi.includes('1 Hari')) {
      endDt.setHours(23, 59, 59, 999);
    } else if (durasi.includes('2 Hari')) {
      endDt.setDate(endDt.getDate() + 1);
      endDt.setHours(23, 59, 59, 999);
    } else if (durasi.includes('3 Hari')) {
      endDt.setDate(endDt.getDate() + 2);
      endDt.setHours(23, 59, 59, 999);
    } else if (durasi.includes('1 Pekan')) {
      endDt.setDate(endDt.getDate() + 6);
      endDt.setHours(23, 59, 59, 999);
    }

    if (now.getTime() > endDt.getTime()) {
      sheet.getRange(i + 1, idxStatus + 1).setValue('Selesai');
    }
  }
}

/**
 * Generator Token TTE Dinamis per Menit (Deterministik berbasis Waktu Server + Salt Rahasia)
 */
function generateMinuteToken(dateObj) {
  const minuteBucket = Math.floor(dateObj.getTime() / 60000);
  const secondsLeft = 60 - dateObj.getSeconds();
  const rawSeed = 'MUSAFA-TTE-SECRET-2026-' + minuteBucket;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, rawSeed);
  let hex = '';
  for (let i = 0; i < 4; i++) {
    const byte = (digest[i] + 256) % 256;
    hex += ('0' + byte.toString(16)).slice(-2);
  }
  return {
    token: hex.toUpperCase(),
    secondsLeft: secondsLeft,
    minuteBucket: minuteBucket
  };
}

/**
 * Simpan Undangan PDF Base64 ke Google Drive & kembalikan URL Publik
 */
function savePdfToDrive(fileName, base64Data) {
  const folders = DriveApp.getFoldersByName(FOLDER_UNDANGAN_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_UNDANGAN_NAME);
  const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
  const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), 'application/pdf', fileName || ('Undangan_' + Date.now() + '.pdf'));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function generateId(prefixTable) {
  const prefix = prefixTable.substring(0, 3).toUpperCase();
  return prefix + '-' + Date.now() + '-' + Math.floor(100 + Math.random() * 900);
}

function generateNomorNotulensi(sheet, now) {
  const count = Math.max(1, sheet.getLastRow());
  const numStr = ('000' + count).slice(-3);
  const romanMonths = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
  const monthRoman = romanMonths[now.getMonth()];
  return numStr + '/NOT/MUSAFA/' + monthRoman + '/' + now.getFullYear();
}
