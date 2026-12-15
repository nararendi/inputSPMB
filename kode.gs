/**
 * Google Apps Script Backend untuk Aplikasi Input Data SPMB
 * Disesuaikan dengan struktur sheet:
 * - Siswa (40 kolom: id s/d status_berkas)
 * - Users (5 kolom: id s/d password)
 */

const SHEET_SISWA = 'Siswa';
const SHEET_USERS = 'Users';

const SISWA_HEADERS = [
  'id', 'nisn', 'nik', 'nama', 'no_hp_siswa', 'gender', 'tempat_lahir', 'tgl_lahir',
  'agama', 'asal_sekolah', 'alamat', 'provinsi', 'kab_kota', 'kecamatan', 'kelurahan',
  'rt', 'rw', 'no_kk', 'berat_badan', 'tinggi_badan', 'anak_ke', 'jml_saudara',
  'ukuran_seragam', 'nama_ayah', 'nik_ayah', 'thn_lahir_ayah', 'pendidikan_ayah',
  'pekerjaan_ayah', 'penghasilan_ayah', 'no_hp_ayah', 'nama_ibu', 'nik_ibu',
  'thn_lahir_ibu', 'pendidikan_ibu', 'pekerjaan_ibu', 'penghasilan_ibu', 'no_hp_ibu',
  'kelas', 'jurusan', 'status_berkas'
];

const USERS_HEADERS = [
  'id', 'username', 'fullname', 'role', 'password'
];

/**
 * Entry point untuk Web App (GET)
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleApiRequest(e.parameter.action, e.parameter);
  }
  try {
    return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Input Data SPMB')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return jsonResponse({
      success: true,
      message: 'API SPMB aktif. Gunakan parameter ?action=... atau POST JSON (atau tambahkan file index.html di Apps Script).'
    });
  }
}

/**
 * Entry point untuk API eksternal (POST)
 */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    return handleApiRequest(action, payload.data || payload);
  } catch (err) {
    return jsonResponse({ success: false, message: 'Invalid JSON payload: ' + err.message });
  }
}

function handleApiRequest(action, data) {
  switch (action) {
    case 'login':
      return jsonResponse(loginUser(data.username, data.password));
    case 'getSiswa':
      return jsonResponse({ success: true, data: getSiswaList() });
    case 'saveSiswa':
      return jsonResponse(saveSiswa(data));
    case 'deleteSiswa':
      return jsonResponse(deleteSiswa(data.id));
    case 'getUsers':
      return jsonResponse({ success: true, data: getUsersList() });
    case 'saveUser':
      return jsonResponse(saveUser(data));
    case 'deleteUser':
      return jsonResponse(deleteUser(data.id));
    case 'cekNisn':
      return jsonResponse(cekNisn(data.nisn));
    default:
      return jsonResponse({ success: false, message: 'Action tidak dikenal: ' + action });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Mendapatkan atau membuat sheet jika belum ada
 */
function getOrCreateSheet(sheetName, headers, headerColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground(headerColor || '#2563EB')
               .setFontColor('#FFFFFF')
               .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Generate ID unik 13 digit (sesuai format timestamp di Excel)
 */
function generateId() {
  return String(Date.now());
}

/**
 * Format nilai tanggal ke YYYY-MM-DD
 */
function formatDateValue(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val).trim();
}

/**
 * Membaca seluruh data dari sheet menjadi array of objects
 */
function readSheetAsObjects(sheetName, defaultHeaders, headerColor) {
  const sheet = getOrCreateSheet(sheetName, defaultHeaders, headerColor);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map(h => String(h).trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(cell => cell === '' || cell === null)) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      const key = headers[j];
      const val = row[j];
      obj[key] = val === null || val === undefined ? '' : String(val).trim();
    }
    rows.push(obj);
  }
  return rows;
}

// ============================================================================
// AUTH / USERS
// ============================================================================

function loginUser(username, password) {
  if (!username || !password) {
    return { success: false, message: 'Username dan password wajib diisi.' };
  }
  const users = readSheetAsObjects(SHEET_USERS, USERS_HEADERS, '#1E293B');
  const found = users.find(
    u => u.username.toLowerCase() === String(username).trim().toLowerCase() &&
         u.password === String(password)
  );
  if (!found) {
    return { success: false, message: 'Username atau password salah.' };
  }
  return {
    success: true,
    user: {
      id: found.id,
      username: found.username,
      fullname: found.fullname,
      role: found.role
    }
  };
}

function getUsersList() {
  const users = readSheetAsObjects(SHEET_USERS, USERS_HEADERS, '#1E293B');
  return users.map(u => ({
    id: u.id,
    username: u.username,
    fullname: u.fullname,
    role: u.role
  }));
}

function saveUser(data) {
  const sheet = getOrCreateSheet(SHEET_USERS, USERS_HEADERS, '#1E293B');
  const lastRow = sheet.getLastRow();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());

  const isUpdate = Boolean(data.id);
  const recordId = isUpdate ? String(data.id) : generateId();

  const rowValues = headers.map(h => {
    if (h === 'id') return recordId;
    return data[h] !== undefined && data[h] !== null ? String(data[h]) : '';
  });

  if (isUpdate && lastRow > 1) {
    const idColIndex = headers.indexOf('id') + 1;
    const ids = sheet.getRange(2, idColIndex, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(recordId);
    if (rowIndex !== -1) {
      // Pertahankan password lama jika kosong saat update
      const passIndex = headers.indexOf('password');
      if (passIndex !== -1 && !data.password) {
        rowValues[passIndex] = sheet.getRange(rowIndex + 2, passIndex + 1).getValue();
      }
      sheet.getRange(rowIndex + 2, 1, 1, headers.length).setValues([rowValues]);
      return { success: true, message: 'Data user berhasil diperbarui.', id: recordId };
    }
  }

  sheet.appendRow(rowValues);
  return { success: true, message: 'User baru berhasil ditambahkan.', id: recordId };
}

function deleteUser(id) {
  if (!id) return { success: false, message: 'ID user tidak valid.' };
  const sheet = getOrCreateSheet(SHEET_USERS, USERS_HEADERS, '#1E293B');
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, message: 'Data kosong.' };

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const idColIndex = headers.indexOf('id') + 1;
  const ids = sheet.getRange(2, idColIndex, lastRow - 1, 1).getValues().flat().map(String);
  const rowIndex = ids.indexOf(String(id));

  if (rowIndex === -1) return { success: false, message: 'User tidak ditemukan.' };
  sheet.deleteRow(rowIndex + 2);
  return { success: true, message: 'User berhasil dihapus.' };
}

// ============================================================================
// DATA SISWA SPMB
// ============================================================================

function getSiswaList() {
  return readSheetAsObjects(SHEET_SISWA, SISWA_HEADERS, '#2563EB');
}

function saveSiswa(data) {
  if (!data || !data.nama) {
    return { success: false, message: 'Nama siswa wajib diisi.' };
  }

  const sheet = getOrCreateSheet(SHEET_SISWA, SISWA_HEADERS, '#2563EB');
  const lastRow = sheet.getLastRow();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());

  const isUpdate = Boolean(data.id);
  const recordId = isUpdate ? String(data.id) : generateId();

  const rowValues = headers.map(h => {
    if (h === 'id') return recordId;
    const val = data[h];
    if (val === undefined || val === null || val === '') return '-';
    return String(val).trim();
  });

  if (isUpdate && lastRow > 1) {
    const idColIndex = headers.indexOf('id') + 1;
    const ids = sheet.getRange(2, idColIndex, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(recordId);
    if (rowIndex !== -1) {
      const targetRange = sheet.getRange(rowIndex + 2, 1, 1, headers.length);
      targetRange.setNumberFormat('@');
      targetRange.setValues([rowValues]);
      return { success: true, message: 'Data siswa berhasil diperbarui.', id: recordId };
    }
  }

  const newRow = sheet.getLastRow() + 1;
  const newRange = sheet.getRange(newRow, 1, 1, headers.length);
  newRange.setNumberFormat('@');
  newRange.setValues([rowValues]);
  return { success: true, message: 'Data siswa berhasil disimpan.', id: recordId };
}

function deleteSiswa(id) {
  if (!id) return { success: false, message: 'ID siswa tidak valid.' };
  const sheet = getOrCreateSheet(SHEET_SISWA, SISWA_HEADERS, '#2563EB');
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, message: 'Data kosong.' };

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const idColIndex = headers.indexOf('id') + 1;
  const ids = sheet.getRange(2, idColIndex, lastRow - 1, 1).getValues().flat().map(String);
  const rowIndex = ids.indexOf(String(id));

  if (rowIndex === -1) return { success: true, message: 'Data siswa berhasil dihapus.' };
  sheet.deleteRow(rowIndex + 2);
  return { success: true, message: 'Data siswa berhasil dihapus.' };
}

// ============================================================================
// VALIDASI NISN KEMENDIKDASMEN
// ============================================================================

function cekNisn(nisn) {
  const clean = String(nisn || '').trim();
  if (!/^\d{10}$/.test(clean)) {
    return { success: false, message: 'NISN harus terdiri dari 10 digit angka.' };
  }
  return {
    success: false,
    needCaptcha: true,
    url: 'https://nisn.data.kemendikdasmen.go.id/',
    message: 'Format NISN valid (10 digit). Portal Kemendikdasmen memerlukan verifikasi CAPTCHA manual.'
  };
}
