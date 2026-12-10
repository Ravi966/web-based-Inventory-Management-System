/**
 * ============================================================================
 * Fast Web-Based Inventory Management System
 * Backend: Google Apps Script  (Code.gs)
 * ============================================================================
 * Sheets used:
 *   Master_Data : A Item Name | B Manufacture Date | C Design Image |
 *                 D Current QTY | E Live Stock | F MRP
 *   Drop Down   : A Item Name
 *   InWard      : A TimeStamp | B Item Name | C Manufacture Date | D QTY |
 *                 E Product Type | F Image | G MRP
 *   OutWard     : A TimeStamp | B Item Name | C QTY | D Product Type | E MRP
 * ============================================================================
 */

var CONFIG = {
  MASTER_SHEET:      'Master_Data',
  DROPDOWN_SHEET:    'Drop Down',
  INWARD_SHEET:      'InWard',
  OUTWARD_SHEET:     'OutWard',

  IMAGE_FOLDER_NAME: 'Inventory_Design_Images',
  IMAGE_FOLDER_ID:   '',

  UPDATE_LIVE_STOCK: true,

  TZ: Session.getScriptTimeZone()
};

var STAMP_FORMAT = 'dd/MM/yyyy HH:mm:ss';
var DATE_FORMAT  = 'dd/MM/yyyy';


/* ============================================================================
 * 1. WEB APP ENTRY POINT
 * ========================================================================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Inventory Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/* ============================================================================
 * 2. BATCHED INITIAL LOAD
 * ========================================================================== */

function getInitialData() {
  try {
    return {
      ok: true,
      serverTime: formatStamp_(new Date()),
      master: readMasterData_(),
      dropDown: readDropDown_(),
      inWard: readInWard_(),
      outWard: readOutWard_()
    };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  }
}


/* ============================================================================
 * 3. READ HELPERS
 * ========================================================================== */

function readMasterData_() {
  var sh = getSheet_(CONFIG.MASTER_SHEET);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  var numCols = Math.min(6, sh.getMaxColumns());
  var values = sh.getRange(2, 1, lastRow - 1, numCols).getValues();
  var out = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var name = String(row[0] === null || row[0] === undefined ? '' : row[0]).trim();
    if (!name) continue;

    out.push({
      itemName:   name,
      mfgDate:    normalizeDate_(row[1]),
      image:      String(row[2] === null || row[2] === undefined ? '' : row[2]).trim(),
      currentQty: toNumber_(row[3]),
      liveStock:  toNumber_(row[4]),
      mrp:        numCols >= 6 ? normalizeMrp_(row[5]) : ''
    });
  }
  return out;
}

function readDropDown_() {
  var sh = getSheet_(CONFIG.DROPDOWN_SHEET);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  var values = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  var seen = {};
  var out = [];

  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] === null || values[i][0] === undefined ? '' : values[i][0]).trim();
    if (!name) continue;
    var key = name.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    out.push(name);
  }
  return out;
}

function readInWard_() {
  var sh = getSheet_(CONFIG.INWARD_SHEET);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  var numCols = Math.min(7, sh.getMaxColumns());
  var values = sh.getRange(2, 1, lastRow - 1, numCols).getValues();
  var out = [];

  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var itemName = String(r[1] === null || r[1] === undefined ? '' : r[1]).trim();
    if (!itemName) continue;

    out.push({
      timestamp:   normalizeStamp_(r[0]),
      itemName:    itemName,
      mfgDate:     normalizeDate_(r[2]),
      qty:         toNumber_(r[3]),
      productType: String(r[4] === null || r[4] === undefined ? '' : r[4]).trim(),
      image:       String(r[5] === null || r[5] === undefined ? '' : r[5]).trim(),
      mrp:         numCols >= 7 ? normalizeMrp_(r[6]) : ''
    });
  }
  return out;
}

function readOutWard_() {
  var sh = getSheet_(CONFIG.OUTWARD_SHEET);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  var numCols = Math.min(5, sh.getMaxColumns());
  var values = sh.getRange(2, 1, lastRow - 1, numCols).getValues();
  var out = [];

  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var itemName = String(r[1] === null || r[1] === undefined ? '' : r[1]).trim();
    if (!itemName) continue;

    out.push({
      timestamp:   normalizeStamp_(r[0]),
      itemName:    itemName,
      qty:         toNumber_(r[2]),
      productType: String(r[3] === null || r[3] === undefined ? '' : r[3]).trim(),
      mrp:         numCols >= 5 ? normalizeMrp_(r[4]) : ''
    });
  }
  return out;
}


/* ============================================================================
 * 4. MASTER DATA: EDITABLE MANUFACTURE DATE (label or date)
 * ========================================================================== */

function updateManufactureDate(itemName, value) {
  try {
    var name = String(itemName || '').trim();
    if (!name) throw new Error('Item name is required.');

    var sh = getSheet_(CONFIG.MASTER_SHEET);
    var rowIndex = findMasterRow_(sh, name);
    if (rowIndex < 1) throw new Error('Item not found in Master_Data: ' + name);

    var cell = sh.getRange(rowIndex, 2);
    var raw = String(value || '').trim();

    if (!raw) {
      cell.clearContent();
      return { ok: true, itemName: name, mfgDate: '' };
    }

    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) {
      var parts = raw.split('-');
      var d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
      if (isNaN(d.getTime())) throw new Error('Invalid date supplied.');
      cell.setValue(d);
      cell.setNumberFormat(DATE_FORMAT);
      return { ok: true, itemName: name, mfgDate: formatDate_(d) };
    }

    cell.setValue(raw);
    return { ok: true, itemName: name, mfgDate: raw };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  }
}


/* ============================================================================
 * 5. MASTER DATA: EDITABLE MRP
 * ========================================================================== */

function updateMRP(itemName, mrpValue) {
  try {
    var name = String(itemName || '').trim();
    if (!name) throw new Error('Item name is required.');

    var sh = getSheet_(CONFIG.MASTER_SHEET);
    var rowIndex = findMasterRow_(sh, name);
    if (rowIndex < 1) throw new Error('Item not found in Master_Data: ' + name);

    ensureColumns_(sh, 6);
    var cell = sh.getRange(rowIndex, 6);

    var raw = String(mrpValue === null || mrpValue === undefined ? '' : mrpValue).trim();

    if (!raw) {
      cell.clearContent();
      return { ok: true, itemName: name, mrp: '' };
    }

    var s = raw.replace(/,/g, '');
    if (!/^\d+(\.\d{1,2})?$/.test(s)) throw new Error('Invalid MRP value.');
    var n = Number(s);
    if (!isFinite(n) || n < 0) throw new Error('Invalid MRP value.');

    cell.setValue(n);
    return { ok: true, itemName: name, mrp: n };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  }
}


/* ============================================================================
 * 6. IMAGE UPLOAD
 * ========================================================================== */

function uploadImage(payload) {
  try {
    payload = payload || {};

    var itemName = String(payload.itemName || '').trim();
    var fileName = String(payload.fileName || 'upload').trim() || 'upload';
    var mimeType = String(payload.mimeType || 'application/octet-stream').trim();
    var base64   = String(payload.base64 || '');

    if (!itemName) throw new Error('Item name is required.');
    if (!base64)   throw new Error('No file data was received.');

    var bytes = Utilities.base64Decode(base64);
    var blob  = Utilities.newBlob(bytes, mimeType, fileName);

    var folder = getImageFolder_();
    var file   = folder.createFile(blob);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (sharingErr) {
      /* Workspace domain may forbid link sharing. */
    }

    var fileId = file.getId();
    var url = 'https://drive.google.com/file/d/' + fileId + '/view';

    var sh = getSheet_(CONFIG.MASTER_SHEET);
    var rowIndex = findMasterRow_(sh, itemName);
    if (rowIndex > 0) sh.getRange(rowIndex, 3).setValue(url);

    return {
      ok: true,
      itemName: itemName,
      fileId: fileId,
      url: url,
      fileName: fileName,
      mimeType: mimeType
    };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  }
}

function getImageFolder_() {
  if (CONFIG.IMAGE_FOLDER_ID) return DriveApp.getFolderById(CONFIG.IMAGE_FOLDER_ID);
  var it = DriveApp.getFoldersByName(CONFIG.IMAGE_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(CONFIG.IMAGE_FOLDER_NAME);
}


/* ============================================================================
 * 7. INWARD SUBMISSION
 * ========================================================================== */

function submitInWard(payload) {
  var lock = null;
  try {
    payload = payload || {};

    var itemName    = String(payload.itemName || '').trim();
    var qty         = parseQty_(payload.qty);
    var productType = String(payload.productType || '').trim().toUpperCase();
    var mfgRaw      = String(payload.mfgDate || '').trim();
    var imageUrl    = String(payload.imageUrl || '').trim();

    if (!itemName) throw new Error('Item Name is required.');
    if (!(qty > 0)) throw new Error('QTY must be a whole number greater than zero.');
    if (productType !== 'FG' && productType !== 'SAMPLE') {
      throw new Error('Product Type must be FG or SAMPLE.');
    }

    /* MRP — only valid for FG */
    var mrp = '';
    if (productType === 'FG') {
      var mrpParsed = parseMrpInput_(payload.mrp);
      if (isNaN(mrpParsed)) throw new Error('Invalid MRP value.');
      mrp = mrpParsed;   /* number or '' */
    }

    /* Manufacture Date — either an ISO date or a label like "1+", "0-6", "6-12" */
    var mfgDisplay = '';
    if (mfgRaw) {
      if (/^\d{4}-\d{2}-\d{2}$/.test(mfgRaw)) {
        var p = mfgRaw.split('-');
        var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
        if (!isNaN(d.getTime())) mfgDisplay = formatDate_(d);
      } else {
        mfgDisplay = mfgRaw;
      }
    }

    lock = LockService.getScriptLock();
    lock.waitLock(20000);

    var stamp = formatStamp_(new Date());
    var sh = getSheet_(CONFIG.INWARD_SHEET);
    ensureColumns_(sh, 7);
    sh.appendRow([stamp, itemName, mfgDisplay, qty, productType, imageUrl, mrp]);

    if (mrp !== '') {
      updateMrpInMaster_(itemName, mrp);
    }

    var liveStock = adjustLiveStock_(itemName, qty);

    return {
      ok: true,
      liveStock: liveStock,
      record: {
        timestamp: stamp,
        itemName: itemName,
        mfgDate: mfgDisplay,
        qty: qty,
        productType: productType,
        image: imageUrl,
        mrp: mrp
      }
    };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}


/* ============================================================================
 * 8. OUTWARD SUBMISSION
 * ========================================================================== */

function submitOutWard(payload) {
  var lock = null;
  try {
    payload = payload || {};

    var itemName    = String(payload.itemName || '').trim();
    var qty         = parseQty_(payload.qty);
    var productType = String(payload.productType || '').trim().toUpperCase();

    if (!itemName) throw new Error('Item Name is required.');
    if (!(qty > 0)) throw new Error('QTY must be a whole number greater than zero.');
    if (productType !== 'FG' && productType !== 'SAMPLE') {
      throw new Error('Product Type must be FG or SAMPLE.');
    }

    /* MRP — only valid for FG */
    var mrp = '';
    if (productType === 'FG') {
      var mrpParsed = parseMrpInput_(payload.mrp);
      if (isNaN(mrpParsed)) throw new Error('Invalid MRP value.');
      mrp = mrpParsed;
    }

    lock = LockService.getScriptLock();
    lock.waitLock(20000);

    var stamp = formatStamp_(new Date());
    var sh = getSheet_(CONFIG.OUTWARD_SHEET);
    ensureColumns_(sh, 5);
    sh.appendRow([stamp, itemName, qty, productType, mrp]);

    if (mrp !== '') {
      updateMrpInMaster_(itemName, mrp);
    }

    var liveStock = adjustLiveStock_(itemName, -qty);

    return {
      ok: true,
      liveStock: liveStock,
      record: {
        timestamp: stamp,
        itemName: itemName,
        qty: qty,
        productType: productType,
        mrp: mrp
      }
    };
  } catch (err) {
    return { ok: false, error: errMessage_(err) };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}


/* ============================================================================
 * 9. LIVE STOCK ADJUSTMENT
 * ========================================================================== */

function adjustLiveStock_(itemName, delta) {
  if (!CONFIG.UPDATE_LIVE_STOCK) return null;

  var sh = getSheet_(CONFIG.MASTER_SHEET);
  var rowIndex = findMasterRow_(sh, itemName);
  if (rowIndex < 1) return null;

  var cell = sh.getRange(rowIndex, 5);

  if (cell.getFormula()) return null;

  var current = Number(cell.getValue());
  if (!isFinite(current)) current = 0;

  var next = current + delta;
  cell.setValue(next);
  return next;
}


/* ============================================================================
 * 10. MRP SYNC INTO MASTER_DATA!F
 * ========================================================================== */

function updateMrpInMaster_(itemName, mrp) {
  if (mrp === '' || mrp === null || mrp === undefined) return;

  var num = Number(mrp);
  if (!isFinite(num) || num < 0) return;

  var sh = getSheet_(CONFIG.MASTER_SHEET);
  var rowIndex = findMasterRow_(sh, itemName);
  if (rowIndex < 1) return;

  ensureColumns_(sh, 6);
  sh.getRange(rowIndex, 6).setValue(num);
}


/* ============================================================================
 * 11. LOW-LEVEL UTILITIES
 * ========================================================================== */

function getSheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" was not found in this spreadsheet.');
  return sh;
}

function ensureColumns_(sh, count) {
  var current = sh.getMaxColumns();
  if (current < count) {
    sh.insertColumnsAfter(current, count - current);
  }
}

function findMasterRow_(sh, itemName) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return -1;

  var values = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  var target = String(itemName).trim().toLowerCase();

  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] === null || values[i][0] === undefined ? '' : values[i][0]).trim().toLowerCase();
    if (name === target) return i + 2;
  }
  return -1;
}

function parseQty_(value) {
  if (value === null || value === undefined) return NaN;
  var s = String(value).trim();
  if (!/^\d+$/.test(s)) return NaN;
  return parseInt(s, 10);
}

function parseMrpInput_(raw) {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number') {
    return isFinite(raw) && raw >= 0 ? raw : NaN;
  }
  var s = String(raw).trim().replace(/,/g, '');
  if (!s) return '';
  if (!/^\d+(\.\d{1,2})?$/.test(s)) return NaN;
  var n = Number(s);
  return isFinite(n) && n >= 0 ? n : NaN;
}

function normalizeMrp_(value) {
  if (value === null || value === undefined || value === '') return '';
  var n = Number(value);
  return isFinite(n) && n >= 0 ? n : '';
}

function toNumber_(value) {
  if (value === null || value === undefined || value === '') return 0;
  var n = Number(value);
  return isFinite(n) ? n : 0;
}

function normalizeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return formatDate_(value);
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

function normalizeStamp_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return formatStamp_(value);
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

function formatDate_(date) {
  return Utilities.formatDate(date, CONFIG.TZ, DATE_FORMAT);
}

function formatStamp_(date) {
  return Utilities.formatDate(date, CONFIG.TZ, STAMP_FORMAT);
}

function errMessage_(err) {
  if (!err) return 'Unknown error.';
  if (err.message) return err.message;
  return String(err);
}
