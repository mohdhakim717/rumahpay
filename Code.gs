/**
 * RumahPay — Google Apps Script Backend
 * Shared household bill tracker supporting any number of household members.
 *
 * Google Sheets Structure (Sheet Name: "Bil"):
 * A: ID | B: NamaBil | C: Kategori | D: Jumlah | E: TarikhAkhir | F: Status | G: Pembayar | H: ResitURL | I: Recurrence | J: SplitDetails
 *
 * Setup Instructions:
 * 1. Open Google Sheets > Extensions > Apps Script.
 * 2. Copy & paste this entire code into Code.gs.
 * 3. Click Deploy > New deployment > Web app.
 * 4. Execute as: "Me", Who has access: "Anyone".
 * 5. Copy the Web App URL and paste it in RumahPay Settings.
 */

const SHEET_NAME = 'Bil';
const SETTINGS_SHEET_NAME = 'Settings';
const SETTINGS_HEADERS = ['Key', 'Value'];
const HEADERS = [
  'ID',
  'NamaBil',
  'Kategori',
  'Jumlah',
  'TarikhAkhir',
  'Status',
  'Pembayar',
  'ResitURL',
  'Recurrence',
  'SplitDetails'
];
const DRIVE_FOLDER_ID = '1wmMUOFEEwNXDaSoEYBwUEu7LUidwIVLA';

/**
 * Returns a standard JSON response.
 */
function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Gets or creates the "Bil" sheet with the header row.
 */
function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('This script must be bound to a Google Sheets file.');
  }
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // Backward-compatible upgrade for existing 8-column sheets
    const existingCols = sheet.getLastColumn();
    for (let c = existingCols; c < HEADERS.length; c++) {
      sheet.getRange(1, c + 1).setValue(HEADERS[c]).setFontWeight('bold');
    }
  }
  return sheet;
}

/**
 * Gets or creates the "Settings" tab (Key | Value) for cross-device profile sync.
 */
function getOrCreateSettingsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('This script must be bound to a Google Sheets file.');
  }
  let sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SETTINGS_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SETTINGS_HEADERS);
    sheet.getRange(1, 1, 1, SETTINGS_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Reads household profile settings (members, address) from the Settings sheet.
 */
function getSettings_() {
  const sheet = getOrCreateSettingsSheet_();
  const lastRow = sheet.getLastRow();
  const result = {};
  if (lastRow <= 1) return result;

  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = 0; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    const rawVal = values[i][1];
    if (!key) continue;
    if (key === 'members') {
      try {
        const parsed = JSON.parse(String(rawVal || '[]'));
        if (Array.isArray(parsed)) {
          result.members = parsed.map(function (m) { return String(m).trim(); }).filter(Boolean);
        }
      } catch (err) {
        // Ignore malformed JSON
      }
    } else if (key === 'address') {
      result.address = String(rawVal || '').trim();
    } else if (key === 'customCategories') {
      try {
        const parsedCats = JSON.parse(String(rawVal || '[]'));
        if (Array.isArray(parsedCats)) {
          result.customCategories = parsedCats.filter(function (c) { return c && c.name; });
        }
      } catch (err) {
        // Ignore malformed JSON
      }
    }
  }
  return result;
}

/**
 * Upserts a single Key/Value pair into the Settings sheet.
 */
function upsertSetting_(sheet, key, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        sheet.getRange(i + 2, 2).setValue(value);
        return;
      }
    }
  }
  sheet.appendRow([key, value]);
}

/**
 * Saves household profile settings (members, address).
 */
function handleSaveSettings_(data) {
  const sheet = getOrCreateSettingsSheet_();
  if (Array.isArray(data.members)) {
    const cleanMembers = data.members.map(function (m) { return String(m).trim(); }).filter(Boolean);
    upsertSetting_(sheet, 'members', JSON.stringify(cleanMembers));
  }
  if (data.address !== undefined) {
    upsertSetting_(sheet, 'address', String(data.address || '').trim());
  }
  if (Array.isArray(data.customCategories)) {
    const cleanCats = data.customCategories
      .filter(function (c) { return c && c.name; })
      .map(function (c) {
        return {
          name: String(c.name).trim(),
          icon: String(c.icon || '🏷️'),
          bg: String(c.bg || '#E2E8F0'),
          custom: true
        };
      });
    upsertSetting_(sheet, 'customCategories', JSON.stringify(cleanCats));
  }
  return {
    status: 'ok',
    message: 'Settings saved successfully.',
    settings: getSettings_()
  };
}

/**
 * Converts a Sheet date value into YYYY-MM-DD format.
 */
function formatDateValue_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    const tz = Session.getScriptTimeZone() || 'Asia/Kuala_Lumpur';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

/**
 * Serializes SplitDetails (object or JSON string) into a clean JSON string or ''.
 */
function serializeSplitDetails_(val) {
  if (!val) return '';
  if (typeof val === 'object') {
    try {
      return JSON.stringify(val);
    } catch (err) {
      return '';
    }
  }
  const s = String(val).trim();
  if (!s) return '';
  try {
    const parsed = JSON.parse(s);
    return (parsed && typeof parsed === 'object') ? JSON.stringify(parsed) : '';
  } catch (err) {
    return '';
  }
}

/**
 * Reads all bill rows as an array of objects.
 */
function listBills_() {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const bills = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const id = String(row[0] || '').trim();
    if (!id) continue;

    bills.push({
      ID: id,
      NamaBil: String(row[1] || ''),
      Kategori: String(row[2] || 'Others'),
      Jumlah: Number(row[3]) || 0,
      TarikhAkhir: formatDateValue_(row[4]),
      Status: String(row[5] || 'Unpaid'),
      Pembayar: String(row[6] || 'Shared'),
      ResitURL: String(row[7] || ''),
      Recurrence: String(row[8] || 'None'),
      SplitDetails: serializeSplitDetails_(row[9])
    });
  }

  return bills;
}

/**
 * Finds the 1-based row index for a bill ID.
 */
function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const target = String(id).trim();
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === target) {
      return i + 2;
    }
  }
  return -1;
}

/**
 * HTTP GET — Lists all bills or checks connection (?action=ping).
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'listBills';
    if (action === 'ping') {
      return jsonResponse_({
        status: 'ok',
        message: 'RumahPay connection successful.',
        timestamp: new Date().toISOString()
      });
    }

    const bills = listBills_();
    const settings = getSettings_();
    return jsonResponse_({
      status: 'ok',
      bills: bills,
      settings: settings,
      count: bills.length,
      timestamp: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * HTTP POST — Supports actions: saveBill, updateBill, deleteBill, uploadReceipt.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ status: 'error', message: 'No payload received.' });
    }

    const body = JSON.parse(e.postData.contents);
    const action = String(body.action || '').trim();

    if (action === 'uploadReceipt') {
      const result = handleUploadReceipt_(body);
      return jsonResponse_(result);
    }

    locked = lock.tryLock(15000);
    if (!locked) {
      return jsonResponse_({
        status: 'error',
        message: 'Server is busy, please try again shortly.'
      });
    }

    if (action === 'saveBill') {
      return jsonResponse_(handleSaveBill_(body.bill || body));
    }
    if (action === 'updateBill') {
      return jsonResponse_(handleUpdateBill_(body.bill || body));
    }
    if (action === 'deleteBill') {
      return jsonResponse_(handleDeleteBill_(body.ID || body.id));
    }
    if (action === 'saveSettings') {
      return jsonResponse_(handleSaveSettings_(body.settings || body));
    }

    return jsonResponse_({
      status: 'error',
      message: 'Unknown action: ' + action
    });
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    if (locked) {
      lock.releaseLock();
    }
  }
}

/**
 * Saves a new bill row to Google Sheets (idempotent by ID).
 */
function handleSaveBill_(data) {
  const sheet = getOrCreateSheet_();
  const id = String(data.ID || Utilities.getUuid()).trim();

  const existingRow = findRowById_(sheet, id);
  if (existingRow !== -1) {
    return handleUpdateBill_(data);
  }

  const bill = {
    ID: id,
    NamaBil: String(data.NamaBil || '').trim(),
    Kategori: String(data.Kategori || 'Others').trim(),
    Jumlah: Number(data.Jumlah) || 0,
    TarikhAkhir: formatDateValue_(data.TarikhAkhir),
    Status: String(data.Status || 'Unpaid').trim(),
    Pembayar: String(data.Pembayar || 'Shared').trim(),
    ResitURL: String(data.ResitURL || '').trim(),
    Recurrence: String(data.Recurrence || 'None').trim(),
    SplitDetails: serializeSplitDetails_(data.SplitDetails)
  };

  if (!bill.NamaBil) {
    return { status: 'error', message: 'Bill name is required.' };
  }

  sheet.appendRow([
    bill.ID,
    bill.NamaBil,
    bill.Kategori,
    bill.Jumlah,
    bill.TarikhAkhir,
    bill.Status,
    bill.Pembayar,
    bill.ResitURL,
    bill.Recurrence,
    bill.SplitDetails
  ]);

  return {
    status: 'ok',
    message: 'Bill saved successfully.',
    bill: bill
  };
}

/**
 * Updates an existing bill row by ID (supports partial updates).
 */
function handleUpdateBill_(data) {
  const sheet = getOrCreateSheet_();
  const id = String(data.ID || data.id || '').trim();
  if (!id) {
    return { status: 'error', message: 'Bill ID is required for update.' };
  }

  const rowNum = findRowById_(sheet, id);
  if (rowNum === -1) {
    return { status: 'error', message: 'Bill not found (ID: ' + id + ').' };
  }

  const current = sheet.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0];
  const updated = {
    ID: id,
    NamaBil: data.NamaBil !== undefined ? String(data.NamaBil).trim() : String(current[1] || ''),
    Kategori: data.Kategori !== undefined ? String(data.Kategori).trim() : String(current[2] || 'Others'),
    Jumlah: data.Jumlah !== undefined ? (Number(data.Jumlah) || 0) : (Number(current[3]) || 0),
    TarikhAkhir: data.TarikhAkhir !== undefined ? formatDateValue_(data.TarikhAkhir) : formatDateValue_(current[4]),
    Status: data.Status !== undefined ? String(data.Status).trim() : String(current[5] || 'Unpaid'),
    Pembayar: data.Pembayar !== undefined ? String(data.Pembayar).trim() : String(current[6] || 'Shared'),
    ResitURL: data.ResitURL !== undefined ? String(data.ResitURL).trim() : String(current[7] || ''),
    Recurrence: data.Recurrence !== undefined ? String(data.Recurrence).trim() : String(current[8] || 'None'),
    SplitDetails: data.SplitDetails !== undefined ? serializeSplitDetails_(data.SplitDetails) : serializeSplitDetails_(current[9])
  };

  sheet.getRange(rowNum, 1, 1, HEADERS.length).setValues([[
    updated.ID,
    updated.NamaBil,
    updated.Kategori,
    updated.Jumlah,
    updated.TarikhAkhir,
    updated.Status,
    updated.Pembayar,
    updated.ResitURL,
    updated.Recurrence,
    updated.SplitDetails
  ]]);

  return {
    status: 'ok',
    message: 'Bill updated successfully.',
    bill: updated
  };
}

/**
 * Deletes a bill row by ID.
 */
function handleDeleteBill_(rawId) {
  const sheet = getOrCreateSheet_();
  const id = String(rawId || '').trim();
  if (!id) {
    return { status: 'error', message: 'Bill ID is required for deletion.' };
  }

  const rowNum = findRowById_(sheet, id);
  if (rowNum === -1) {
    return { status: 'error', message: 'Bill not found.' };
  }

  sheet.deleteRow(rowNum);
  return {
    status: 'ok',
    message: 'Bill deleted successfully.',
    ID: id
  };
}

/**
 * Uploads a Base64 receipt image to Google Drive, sets access to
 * "Anyone with link can view", and returns the thumbnail URL.
 */
function handleUploadReceipt_(data) {
  const rawBase64 = String(data.base64 || data.image || '');
  if (!rawBase64) {
    return { status: 'error', message: 'Receipt image data is empty.' };
  }

  let mimeType = String(data.mimeType || 'image/jpeg').trim();
  let cleanBase64 = rawBase64;

  // Support data URI format (e.g., data:image/jpeg;base64,XXXX)
  const dataUriMatch = rawBase64.match(/^data:([^;]+);base64,(.+)$/);
  if (dataUriMatch) {
    mimeType = dataUriMatch[1];
    cleanBase64 = dataUriMatch[2];
  }

  const ext = mimeType.indexOf('png') !== -1 ? 'png'
    : mimeType.indexOf('webp') !== -1 ? 'webp'
    : 'jpg';
  const safeName = String(data.fileName || ('receipt_' + new Date().getTime() + '.' + ext))
    .replace(/[^a-zA-Z0-9._-]/g, '_');

  const bytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(bytes, mimeType, safeName);

  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  const thumbnailUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200';
  const viewUrl = 'https://drive.google.com/file/d/' + fileId + '/view';

  return {
    status: 'ok',
    message: 'Receipt uploaded successfully.',
    fileId: fileId,
    fileName: safeName,
    thumbnailUrl: thumbnailUrl,
    url: thumbnailUrl,
    viewUrl: viewUrl
  };
}
