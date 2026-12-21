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
const SHEET_OUT = 'NG_Out';
const SHEET_PART_MASTER = 'Part_Master';
const SHEET_PART = 'Part';
const SHEET_RECORDERS = 'Recorders';

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const headers = [
      'Date', 'Part', 'Specification', 'Description', 'QTY', 'Lot Number', 'Problem', 'Remark', 'Recorded By', 'Recorded At', 'Type', 'Status', 'Location', 'Photo URL'
    ];
    const reportSheet = getOrCreateSheet(ss, SHEET_REPORTS, headers);
    const outSheet = getOrCreateSheet(ss, SHEET_OUT, headers);
    const masterSheet = getOrCreateSheet(ss, SHEET_PART_MASTER, [
      'Part', 'Description', 'Specification'
    ]);
    const recorderSheet = getOrCreateSheet(ss, SHEET_RECORDERS, ['Name']);

    const inReports = readReports(reportSheet, 'IN');
    const outReports = readReports(outSheet, 'OUT');
    const reports = outReports.concat(inReports).sort((a, b) => {
      return String(b.recordedAt || b.date || '').localeCompare(String(a.recordedAt || a.date || ''));
    });
    const skipMaster = e && e.parameter && e.parameter.skipMaster === '1';
    const partMaster = skipMaster ? null : mergePartMasters(readPartSheet(ss), readPartMaster(masterSheet));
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
    const headers = [
      'Date', 'Part', 'Specification', 'Description', 'QTY', 'Lot Number', 'Problem', 'Remark', 'Recorded By', 'Recorded At', 'Type', 'Status', 'Location', 'Photo URL'
    ];
    const reportSheet = getOrCreateSheet(ss, SHEET_REPORTS, headers);
    const outSheet = getOrCreateSheet(ss, SHEET_OUT, headers);
    const masterSheet = getOrCreateSheet(ss, SHEET_PART_MASTER, [
      'Part', 'Description', 'Specification'
    ]);
    const recorderSheet = getOrCreateSheet(ss, SHEET_RECORDERS, ['Name']);

    if (data.action === 'qaConfirm') {
      const targetPart = String(data.part || '').trim().toUpperCase();
      const targetLot = String(data.lotNumber || '').trim().toUpperCase();
      const targetDate = String(data.date || '').trim();
      const newProblem = String(data.problem || '').trim();
      const qaBy = String(data.recordedBy || '').trim();
      const qaRemark = String(data.remark || '').trim();
      if (!targetPart || (newProblem !== 'Rework' && newProblem !== 'Scrap')) {
        return jsonResponse({ status: 'error', message: 'Invalid QA Confirm data' });
      }
      const updated = confirmQaInSheet(reportSheet, targetPart, targetLot, targetDate, newProblem, qaBy, qaRemark);
      return jsonResponse({
        status: updated ? 'ok' : 'error',
        message: updated ? 'QA Confirmed successfully' : 'ไม่พบรายการรอ QA Confirm ที่ตรงกัน',
        problem: newProblem,
        statusText: deriveStatus('IN', newProblem)
      });
    }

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
    const specVal = String(data.specification || '').trim();
    const descVal = String(data.description || '').trim();
    const qtyVal = Number(data.qty) || 0;
    const lotVal = String(data.lotNumber || '').trim();
    const problemVal = String(data.problem || '').trim();
    const remarkVal = String(data.remark || '').trim();
    const recordedByVal = String(data.recordedBy || '').trim();
    const typeVal = String(data.type || 'IN').trim().toUpperCase() === 'OUT' ? 'OUT' : 'IN';
    const statusVal = String(data.status || '').trim() || deriveStatus(typeVal, problemVal);
    const locationVal = String(data.location || '').trim();
    const photosArr = Array.isArray(data.photos) ? data.photos : [];
    const recordedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    if (!partVal || !lotVal || !problemVal || qtyVal <= 0) {
      return jsonResponse({ status: 'error', message: 'Missing required fields' });
    }

    let photoUrlVal = '';
    if (photosArr.length > 0) {
      photoUrlVal = savePhotosToDrive(ss.getName(), dateVal, problemVal, locationVal, photosArr, typeVal);
    }

    const rowValues = [
      dateVal,
      partVal,
      specVal,
      descVal,
      qtyVal,
      lotVal,
      problemVal,
      remarkVal,
      recordedByVal,
      recordedAt,
      typeVal,
      statusVal,
      locationVal,
      photoUrlVal
    ];

    if (typeVal === 'OUT') {
      outSheet.appendRow(rowValues);
      syncStatusBetweenSheets(reportSheet, outSheet, partVal, lotVal, problemVal);
    } else {
      reportSheet.appendRow(rowValues);
    }

    // Auto-save only truly new Part -> Description & Specification into Part_Master
    if (data.isNewPart && partVal && (descVal || specVal)) {
      upsertPartMaster(masterSheet, partVal, descVal, specVal);
    }

    return jsonResponse({
      status: 'ok',
      message: 'Saved successfully',
      row: {
        date: dateVal,
        part: partVal,
        specification: specVal,
        description: descVal,
        qty: qtyVal,
        lotNumber: lotVal,
        problem: problemVal,
        remark: remarkVal,
        recordedBy: recordedByVal,
        recordedAt: recordedAt,
        type: typeVal,
        status: statusVal,
        location: locationVal,
        photoUrl: photoUrlVal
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

function deriveStatus(type, problem) {
  if (type === 'OUT') {
    if (problem === 'Rework') return 'เอาออกไป Rework';
    if (problem === 'Scrap') return 'ขาย/ทิ้ง';
    return 'จ่ายออก';
  }
  if (problem === 'รอ QA Confirm') return 'รอ QA Confirm';
  if (problem === 'Rework') return 'รอ Rework';
  if (problem === 'Scrap') return 'รอขาย/ทิ้ง';
  return 'รอ QA Confirm';
}

function confirmQaInSheet(reportSheet, targetPart, targetLot, targetDate, newProblem, qaBy, qaRemark) {
  const lastRow = reportSheet.getLastRow();
  if (lastRow <= 1) return false;
  const rows = reportSheet.getRange(2, 1, lastRow - 1, 12).getDisplayValues();
  // Search from newest to oldest for a matching row (preferring 'รอ QA Confirm')
  let fallbackRow = -1;
  for (let i = rows.length - 1; i >= 0; i--) {
    const rDate = String(rows[i][0] || '').trim();
    const rPart = String(rows[i][1] || '').trim().toUpperCase();
    const rLot = String(rows[i][5] || '').trim().toUpperCase();
    const rProb = String(rows[i][6] || '').trim();
    const rStatus = String(rows[i][11] || '').trim();
    const matchPart = rPart === targetPart;
    const matchLot = !targetLot || !rLot || rLot === targetLot;
    const matchDate = !targetDate || !rDate || rDate === targetDate;
    if (matchPart && matchLot && matchDate) {
      if (rProb === 'รอ QA Confirm' || rStatus === 'รอ QA Confirm' || !rProb) {
        const rowNum = i + 2;
        reportSheet.getRange(rowNum, 7).setValue(newProblem);
        reportSheet.getRange(rowNum, 12).setValue(deriveStatus('IN', newProblem));
        if (qaRemark || qaBy) {
          const oldRem = String(rows[i][7] || '').trim();
          const note = '[QA: ' + (qaBy || 'QA') + (qaRemark ? ' - ' + qaRemark : '') + ']';
          reportSheet.getRange(rowNum, 8).setValue(oldRem ? oldRem + ' ' + note : note);
        }
        return true;
      }
      if (fallbackRow === -1) fallbackRow = i + 2;
    }
  }
  if (fallbackRow !== -1) {
    reportSheet.getRange(fallbackRow, 7).setValue(newProblem);
    reportSheet.getRange(fallbackRow, 12).setValue(deriveStatus('IN', newProblem));
    return true;
  }
  return false;
}

function syncStatusBetweenSheets(reportSheet, outSheet, partVal, lotVal, problemVal) {
  const targetPart = String(partVal || '').trim().toUpperCase();
  const targetLot = String(lotVal || '').trim().toUpperCase();
  if (!targetPart) return;

  const inLast = reportSheet.getLastRow();
  if (inLast <= 1) return;
  const inRows = reportSheet.getRange(2, 1, inLast - 1, 12).getDisplayValues();

  let totalIn = 0;
  const matchedRowIndices = [];
  for (let i = 0; i < inRows.length; i++) {
    const rPart = String(inRows[i][1] || '').trim().toUpperCase();
    const rLot = String(inRows[i][5] || '').trim().toUpperCase();
    if (rPart === targetPart && (!targetLot || !rLot || rLot === targetLot)) {
      totalIn += Number(inRows[i][4]) || 0;
      matchedRowIndices.push(i + 2); // 1-based sheet row
    }
  }
  if (matchedRowIndices.length === 0) return;

  let totalOut = 0;
  const outLast = outSheet.getLastRow();
  if (outLast > 1) {
    const outRows = outSheet.getRange(2, 1, outLast - 1, 12).getDisplayValues();
    for (let j = 0; j < outRows.length; j++) {
      const oPart = String(outRows[j][1] || '').trim().toUpperCase();
      const oLot = String(outRows[j][5] || '').trim().toUpperCase();
      if (oPart === targetPart && (!targetLot || !oLot || oLot === targetLot)) {
        totalOut += Number(outRows[j][4]) || 0;
      }
    }
  }

  let syncedStatus = deriveStatus('OUT', problemVal);
  if (totalIn > 0 && totalOut < totalIn) {
    const remaining = totalIn - totalOut;
    syncedStatus = 'ออกบางส่วน (เหลือ ' + remaining + ')';
  }

  matchedRowIndices.forEach(rowNum => {
    reportSheet.getRange(rowNum, 12).setValue(syncedStatus);
  });
}

function getOrCreateFolder(parent, name, sharePublic) {
  const safeName = String(name || 'Unknown').replace(/[\\/:*?"<>|]/g, '-').trim() || 'Unknown';
  const it = parent.getFoldersByName(safeName);
  if (it.hasNext()) return it.next();
  const folder = parent.createFolder(safeName);
  if (sharePublic) {
    try {
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      Logger.log('Folder share skipped: ' + e);
    }
  }
  return folder;
}

// Save photos to Drive: <SheetName> / <Date> / <Rework|Scrap|รอ QA Confirm> / <Date>_<Location>[_OUT].jpg
function savePhotosToDrive(sheetName, dateVal, problemVal, locationVal, photosArr, typeVal) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'fld_' + [sheetName, dateVal, problemVal].join('_').replace(/[^a-zA-Z0-9_\u0E00-\u0E7F-]/g, '').slice(0, 120);
  let probFolder = null;
  const cachedId = cache.get(cacheKey);
  if (cachedId) {
    try {
      probFolder = DriveApp.getFolderById(cachedId);
    } catch (e) {
      probFolder = null;
    }
  }
  if (!probFolder) {
    const rootFolder = getOrCreateFolder(DriveApp.getRootFolder(), sheetName || 'NG Report System', false);
    const dateFolder = getOrCreateFolder(rootFolder, dateVal || 'NoDate', false);
    probFolder = getOrCreateFolder(dateFolder, problemVal || 'รอ QA Confirm', true);
    try {
      cache.put(cacheKey, probFolder.getId(), 21600); // 6 hours
    } catch (e) {}
  }

  const safeDate = String(dateVal || 'NoDate').replace(/[\\/:*?"<>|]/g, '-').trim();
  const safeLoc = String(locationVal || 'NoLocation').replace(/[\\/:*?"<>|]/g, '-').trim() || 'NoLocation';
  const typeTag = typeVal === 'OUT' ? '_OUT' : '';
  const urls = [];

  photosArr.forEach((b64, idx) => {
    const raw = String(b64 || '');
    const match = raw.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    const mime = match ? match[1] : 'image/jpeg';
    const dataPart = match ? match[2] : raw;
    if (!dataPart) return;

    const suffix = photosArr.length > 1 ? '_' + (idx + 1) : '';
    const fileName = safeDate + '_' + safeLoc + typeTag + suffix + '.jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(dataPart), mime, fileName);
    const file = probFolder.createFile(blob);
    urls.push(file.getUrl());
  });

  // Return comma-separated file URLs so both Sheet and in-app gallery can view every photo
  return urls.join(', ');
}

function readReports(sheet, defaultType) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const numCols = Math.max(12, Math.min(14, sheet.getLastColumn()));
  const values = sheet.getRange(2, 1, lastRow - 1, numCols).getDisplayValues();
  return values
    .filter(r => r[1] || r[5]) // has Part or Lot Number
    .map(r => {
      const fallbackType = defaultType || 'IN';
      const type = String(r[10] || fallbackType).trim().toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const problem = r[6];
      const status = String(r[11] || '').trim() || deriveStatus(type, problem);
      return {
        date: r[0],
        part: r[1],
        specification: r[2],
        description: r[3],
        qty: Number(r[4]) || 0,
        lotNumber: r[5],
        problem: problem,
        remark: r[7],
        recordedBy: r[8],
        recordedAt: r[9],
        type: type,
        status: status,
        location: r[12] || '',
        photoUrl: r[13] || ''
      };
    })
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
    const spec = String(r[2] || '').trim();
    if (part) {
      map[part] = { d: desc, s: spec };
    }
  });
  return map;
}

function mergePartMasters(primaryMap, secondaryMap) {
  const out = {};
  Object.keys(secondaryMap || {}).forEach(k => {
    out[k] = { d: secondaryMap[k].d || '', s: secondaryMap[k].s || '' };
  });
  Object.keys(primaryMap || {}).forEach(k => {
    const p = primaryMap[k] || {};
    const prev = out[k] || {};
    out[k] = {
      d: p.d || prev.d || '',
      s: p.s || prev.s || ''
    };
  });
  return out;
}

function readPartSheet(ss) {
  const map = {};
  const partSheet = ss.getSheetByName(SHEET_PART);
  if (!partSheet || partSheet.getLastRow() <= 1) return map;
  // Col A (1) = *Code, Col B (2) = *Name.English, Col AE (31) = *Specification.English
  const values = partSheet.getRange(2, 1, partSheet.getLastRow() - 1, 31).getDisplayValues();
  values.forEach(r => {
    const code = String(r[0] || '').trim();
    const name = String(r[1] || '').trim();
    const spec = String(r[30] || '').trim();
    if (code && (name || spec) && !map[code]) {
      map[code] = { d: name, s: spec };
    }
  });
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

function upsertPartMaster(sheet, part, desc, spec) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const parts = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < parts.length; i++) {
      if (String(parts[i][0]).trim() === part) {
        return; // already exists
      }
    }
  }
  sheet.appendRow([part, desc || '', spec || '']);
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
