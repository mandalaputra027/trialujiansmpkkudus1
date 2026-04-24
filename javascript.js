// ==========================================
// BACKEND ANTI-CURANG - VERSI FINAL NETLIFY
// ==========================================

const SHEET_ID = '1vQ-3xshmEULIu7DeF9H8uP5HO6g2sgWVVZJ9krSnGcs'; // BUKAN LINK FORM!
const SHEET_NAME_LOG = 'Log_Aktivitas';
const SHEET_NAME_STATUS = 'Status_Siswa';
const MAX_WARNINGS = 5;

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    let result = {};

    if (action === 'init') result = handleInit(data);
    else if (action === 'log') result = handleLog(data);
    else if (action === 'checkStatus') result = handleCheckStatus(data);
    else if (action === 'submit') result = handleSubmit(data);
    else result = { status: 'error', message: 'Action tidak dikenal' };

    // HAPUS SEMUA.setHeader - NGGAK SUPPORT
    return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  if (e.parameter.action === 'reset' && e.parameter.email) {
    return resetStudent(e.parameter.email);
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    message: 'Backend Ujian Anti-Curang Aktif ✅',
    timestamp: new Date()
  })).setMimeType(ContentService.MimeType.JSON);
}

// HAPUS doOptions - NGGAK PERLU

// FUNGSI handleInit, handleLog, dll TETAP SAMA KAYA KEMARIN
// COPAS AJA DARI KODE SEBELUMNYA
function handleInit(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetStatus = getOrCreateSheet(ss, SHEET_NAME_STATUS,
    ['Timestamp', 'Nama', 'Email', 'Jumlah_Peringatan', 'Status', 'Waktu_Mulai']);

  const email = data.email.toLowerCase();
  const name = data.name;
  const timestamp = new Date();

  const dataRange = sheetStatus.getDataRange().getValues();
  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][2].toLowerCase() === email) {
      const status = dataRange[i][4];
      const warnings = dataRange[i][3];

      if (status === 'BLOCKED' || warnings >= MAX_WARNINGS) {
        sheetStatus.getRange(i + 1, 5).setValue('BLOCKED');
        return { status: 'blocked', blocked: true, message: 'Akun diblokir karena kecurangan' };
      } else {
        sheetStatus.getRange(i + 1, 1).setValue(timestamp);
        sheetStatus.getRange(i + 1, 6).setValue(timestamp);
        return { status: 'success', blocked: false, switchCount: warnings };
      }
    }
  }

  sheetStatus.appendRow([timestamp, name, email, 0, 'ACTIVE', timestamp]);
  return { status: 'success', blocked: false, switchCount: 0 };
}

function handleLog(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetLog = getOrCreateSheet(ss, SHEET_NAME_LOG,
    ['Timestamp', 'Nama', 'Email', 'Event', 'Details', 'IP_Address']);
  const sheetStatus = getOrCreateSheet(ss, SHEET_NAME_STATUS,
    ['Timestamp', 'Nama', 'Email', 'Jumlah_Peringatan', 'Status', 'Waktu_Mulai']);

  const email = data.email.toLowerCase();
  const timestamp = new Date();

  sheetLog.appendRow([timestamp, data.name, email, data.event, data.details, '']);

  const dataRange = sheetStatus.getDataRange().getValues();
  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][2].toLowerCase() === email) {
      let warnings = Number(dataRange[i][3]) + 1;
      sheetStatus.getRange(i + 1, 4).setValue(warnings);

      if (warnings >= MAX_WARNINGS) {
        sheetStatus.getRange(i + 1, 5).setValue('BLOCKED');
        sheetStatus.getRange(i + 1, 1).setValue(new Date());
        return { status: 'blocked', blocked: true, switchCount: warnings };
      }

      return { status: 'success', blocked: false, switchCount: warnings };
    }
  }

  return { status: 'error', message: 'Email tidak ditemukan di database' };
}

function handleCheckStatus(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetStatus = getOrCreateSheet(ss, SHEET_NAME_STATUS,
    ['Timestamp', 'Nama', 'Email', 'Jumlah_Peringatan', 'Status', 'Waktu_Mulai']);

  const email = data.email.toLowerCase();
  const dataRange = sheetStatus.getDataRange().getValues();

  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][2].toLowerCase() === email) {
      const status = dataRange[i][4];
      const warnings = dataRange[i][3];

      if (status === 'BLOCKED' || warnings >= MAX_WARNINGS) {
        return { status: 'blocked', blocked: true };
      } else {
        return { status: 'success', blocked: false, switchCount: warnings };
      }
    }
  }

  return { status: 'notfound', blocked: false };
}

function handleSubmit(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetStatus = getOrCreateSheet(ss, SHEET_NAME_STATUS,
    ['Timestamp', 'Nama', 'Email', 'Jumlah_Peringatan', 'Status', 'Waktu_Mulai']);

  const email = data.email.toLowerCase();
  const dataRange = sheetStatus.getDataRange().getValues();

  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][2].toLowerCase() === email) {
      sheetStatus.getRange(i + 1, 5).setValue('FINISHED');
      sheetStatus.getRange(i + 1, 1).setValue(new Date());
      return { status: 'success', message: 'Ujian selesai' };
    }
  }

  return { status: 'error', message: 'Email tidak ditemukan' };
}

function getOrCreateSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function resetStudent(email) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetStatus = getOrCreateSheet(ss, SHEET_NAME_STATUS,
    ['Timestamp', 'Nama', 'Email', 'Jumlah_Peringatan', 'Status', 'Waktu_Mulai']);

  const emailLower = email.toLowerCase();
  const dataRange = sheetStatus.getDataRange().getValues();

  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][2].toLowerCase() === emailLower) {
      sheetStatus.getRange(i + 1, 4).setValue(0);
      sheetStatus.getRange(i + 1, 5).setValue('ACTIVE');
      sheetStatus.getRange(i + 1, 1).setValue(new Date());

      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        message: `Siswa ${email} berhasil di-reset. Status: ACTIVE, Peringatan: 0`
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: 'error',
    message: `Email ${email} tidak ditemukan`
  })).setMimeType(ContentService.MimeType.JSON);
}