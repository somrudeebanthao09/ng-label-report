// ============================================================
// Google Apps Script สำหรับระบบ NG Label Report
// วิธีติดตั้ง:
// 1. เปิด Google Sheet: NG Report System
// 2. ไปที่เมนู Extensions (ส่วนขยาย) > Apps Script
// 3. ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดนี้ลงไป กด Save
// 4. กด Deploy > New deployment > เลือก Type: Web app
//    - Execute as: Me
//    - Who has access: Anyone
// 5. กด Deploy แล้วคัดลอก Web App URL ไปวางในหน้าตั้งค่าของเว็บ
// ============================================================

const SHEET_REPORTS = 'NG_Reports';
const SHEET_PART_MASTER = 'Part_Master';
const SHEET_RECORDERS = 'Recorders';

// External Kingdee Inventory Google Sheet
const INVENTORY_SPREADSHEET_ID = '1at35N5AItBVGiwRmgF74JAB2u6w4ZQ5MZJX1ExgNJHg';
const INVENTORY_SHEET_NAME = 'Inventory';

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const reportSheet = getOrCreateSheet(ss, SHEET_REPORTS, [
      'Date', 'Part', 'Description', 'QTY', 'Lot Number', 'Problem', 'Remark', 'Recorded By', 'Recorded At'
    ]);
    const masterSheet = getOrCreateSheet(ss, SHEET_PART_MASTER, [
      'Part', 'Description', 'Specification'
    ]);
    const recorderSheet = getOrCreateSheet(ss, SHEET_RECORDERS, ['Name']);

    const reports = readReports(reportSheet);
    const localMaster = readPartMaster(masterSheet);
    const inventoryMaster = readInventoryMaster();
    const partMaster = Object.assign({}, inventoryMaster, localMaster);
    const recorders = readRecorders(recorderSheet);

    return jsonResponse({
      status: 'ok',
      reports: reports,
      partMaster: partMaster,
      recorders: recorders
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const raw = e.postData && e.postData.contents ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const reportSheet = getOrCreateSheet(ss, SHEET_REPORTS, [
      'Date', 'Part', 'Description', 'QTY', 'Lot Number', 'Problem', 'Remark', 'Recorded By', 'Recorded At'
    ]);
    const masterSheet = getOrCreateSheet(ss, SHEET_PART_MASTER, [
      'Part', 'Description', 'Specification'
    ]);
    const recorderSheet = getOrCreateSheet(ss, SHEET_RECORDERS, ['Name']);

    if (data.action === 'addRecorder') {
      const newName = String(data.name || '').trim();
      if (!newName) {
        return jsonResponse({ status: 'error', message: 'Missing recorder name' });
      }
      addRecorderName(recorderSheet, newName);
      return jsonResponse({
        status: 'ok',
        recorders: readRecorders(recorderSheet),
        message: 'Added recorder successfully'
      });
    }

    if (data.action === 'importPartMaster' && Array.isArray(data.items)) {
      const added = bulkUpsertPartMaster(masterSheet, data.items);
      return jsonResponse({
        status: 'ok',
        added: added,
        message: 'Imported Part Master successfully'
      });
    }

    const dateVal = data.date || '';
    const partVal = String(data.part || '').trim();
    const descVal = String(data.description || '').trim();
    const qtyVal = Number(data.qty) || 0;
    const lotVal = String(data.lotNumber || '').trim();
    const problemVal = String(data.problem || '').trim();
    const remarkVal = String(data.remark || '').trim();
    const recordedByVal = String(data.recordedBy || '').trim();
    const recordedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    if (!partVal || !lotVal || !problemVal || qtyVal <= 0) {
      return jsonResponse({ status: 'error', message: 'Missing required fields' });
    }

    reportSheet.appendRow([
      dateVal,
      partVal,
      descVal,
      qtyVal,
      lotVal,
      problemVal,
      remarkVal,
      recordedByVal,
      recordedAt
    ]);

    // Auto-save new Part -> Description into Part_Master for future auto-fill
    if (partVal && descVal) {
      upsertPartMaster(masterSheet, partVal, descVal);
    }
    if (recordedByVal) {
      addRecorderName(recorderSheet, recordedByVal);
    }

    return jsonResponse({
      status: 'ok',
      message: 'Saved successfully',
      row: {
        date: dateVal,
        part: partVal,
        description: descVal,
        qty: qtyVal,
        lotNumber: lotVal,
        problem: problemVal,
        remark: remarkVal,
        recordedBy: recordedByVal,
        recordedAt: recordedAt
      }
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function readReports(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 9).getDisplayValues();
  return values
    .filter(r => r[1] || r[4]) // has Part or Lot Number
    .map(r => ({
      date: r[0],
      part: r[1],
      description: r[2],
      qty: Number(r[3]) || 0,
      lotNumber: r[4],
      problem: r[5],
      remark: r[6],
      recordedBy: r[7],
      recordedAt: r[8]
    }))
    .reverse(); // newest first
}

function readPartMaster(sheet) {
  const lastRow = sheet.getLastRow();
  const map = {};
  if (lastRow <= 1) return map;
  const values = sheet.getRange(2, 1, lastRow - 1, 3).getDisplayValues();
  values.forEach(r => {
    const part = String(r[0] || '').trim();
    const desc = String(r[1] || '').trim();
    if (part) {
      map[part] = desc;
    }
  });
  return map;
}

function readInventoryMaster() {
  const map = {};
  try {
    const invSs = SpreadsheetApp.openById(INVENTORY_SPREADSHEET_ID);
    const invSheet = invSs.getSheetByName(INVENTORY_SHEET_NAME);
    if (!invSheet) return map;
    const lastRow = invSheet.getLastRow();
    if (lastRow <= 1) return map;
    const values = invSheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    values.forEach(r => {
      const code = String(r[0] || '').trim();
      const name = String(r[1] || '').trim();
      if (code && name && !map[code]) {
        map[code] = name;
      }
    });
  } catch (err) {
    // Fallback gracefully if external sheet access is not yet authorized
    Logger.log('Inventory read error: ' + err);
  }
  return map;
}

function readRecorders(sheet) {
  const list = ['นิตยา'];
  const seen = { 'นิตยา': true };
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    sheet.appendRow(['นิตยา']);
    return list;
  }
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  values.forEach(r => {
    const name = String(r[0] || '').trim();
    if (name && !seen[name]) {
      seen[name] = true;
      list.push(name);
    }
  });
  return list;
}

function addRecorderName(sheet, name) {
  const clean = String(name || '').trim();
  if (!clean) return;
  const current = readRecorders(sheet);
  if (current.indexOf(clean) === -1) {
    sheet.appendRow([clean]);
  }
}

function upsertPartMaster(sheet, part, desc) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const parts = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < parts.length; i++) {
      if (String(parts[i][0]).trim() === part) {
        return; // already exists
      }
    }
  }
  sheet.appendRow([part, desc, '']);
}

function bulkUpsertPartMaster(sheet, items) {
  const existing = {};
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const parts = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    parts.forEach(r => {
      const p = String(r[0] || '').trim();
      if (p) existing[p] = true;
    });
  }

  const rowsToAdd = [];
  items.forEach(item => {
    const part = String(item.part || '').trim();
    const desc = String(item.description || '').trim();
    const spec = String(item.specification || '').trim();
    if (part && desc && !existing[part]) {
      existing[part] = true;
      rowsToAdd.push([part, desc, spec]);
    }
  });

  if (rowsToAdd.length > 0) {
    sheet.getRange(lastRow + 1, 1, rowsToAdd.length, 3).setValues(rowsToAdd);
  }
  return rowsToAdd.length;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
