// =========================================================================
// WEDDING GIFT REGISTER & LEDGER — PRO MULTI-USER EDITION
// Features:
//   - Auto-creates each user's private Google Sheet ("Data" tab only)
//   - Full CRUD sync: Add, Edit, Delete, and Bulk Replace in Google Sheets
//   - Collision-safe WR-### ID generation
//   - Clean mobile viewport & iframe setup for Web App deployment
// =========================================================================

const USER_SHEET_KEY = 'USER_WEDDING_LEDGER_SHEET_ID';
const DATA_SHEET_NAME = 'Data';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Wedding Gift Register & Ledger — Salami / Neota')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function checkUserConnection() {
  const userProps = PropertiesService.getUserProperties();
  const sheetId = userProps.getProperty(USER_SHEET_KEY);

  if (!sheetId) {
    return { connected: false };
  }

  try {
    const ss = SpreadsheetApp.openById(sheetId);
    if (!ss.getSheetByName(DATA_SHEET_NAME)) {
      setupDataSheet_(ss);
    }
    return {
      connected: true,
      url: ss.getUrl(),
      name: ss.getName(),
      entries: readEntriesFromSheet_(ss)
    };
  } catch (e) {
    userProps.deleteProperty(USER_SHEET_KEY);
    return { connected: false, reason: 'previous_sheet_missing' };
  }
}

function setupUserLedger(customTitle) {
  const userProps = PropertiesService.getUserProperties();
  const title = (customTitle && String(customTitle).trim())
    ? String(customTitle).trim()
    : 'My Wedding Gift Register & Ledger';

  const ss = SpreadsheetApp.create(title);
  setupDataSheet_(ss);

  userProps.setProperty(USER_SHEET_KEY, ss.getId());

  return {
    connected: true,
    id: ss.getId(),
    url: ss.getUrl(),
    name: ss.getName(),
    entries: []
  };
}

function disconnectUserLedger() {
  PropertiesService.getUserProperties().deleteProperty(USER_SHEET_KEY);
  return { success: true };
}

function setupDataSheet_(ss) {
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(DATA_SHEET_NAME);
  }

  sheet.clear();

  // Row 1: Title Banner
  sheet.getRange('A1:M1').merge();
  sheet.getRange('A1').setValue(
    'WEDDING GIFT REGISTER — DATA LEDGER | Managed automatically by the Web App. Columns J–L use live formulas.'
  );
  sheet.getRange('A1')
    .setBackground('#064e3b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);

  // Row 2: Live Summary Row
  sheet.getRange('A2').setValue('SUMMARY').setFontWeight('bold');
  sheet.getRange('C2').setFormula('=COUNTA(C4:C1000)&" Entries"').setFontWeight('bold');
  sheet.getRange('H2').setFormula('=SUM(H4:H1000)').setNumberFormat('#,##0').setFontWeight('bold');
  sheet.getRange('I2').setFormula('=SUM(I4:I1000)').setNumberFormat('#,##0').setFontWeight('bold');
  sheet.getRange('J2').setFormula('=SUM(J4:J1000)').setNumberFormat('#,##0').setFontWeight('bold');
  sheet.getRange('A2:M2').setBackground('#ecfdf5').setFontColor('#065f46');

  // Row 3: Column Headers
  const headers = [[
    'Entry ID',
    'Date',
    'Head Name',
    'Groom Name',
    'Direction / Type',
    'Relation / Category',
    'Payment Method',
    'Amount Given (Out)',
    'Amount Taken (In)',
    'Net Balance (In - Out)',
    'Cumulative Family Balance',
    'Status',
    'Notes'
  ]];
  sheet.getRange('A3:M3').setValues(headers)
    .setBackground('#059669')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  const widths = [95, 110, 175, 165, 130, 145, 125, 135, 135, 145, 165, 130, 220];
  widths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));

  sheet.getRange('H4:K1000').setNumberFormat('#,##0');
  sheet.setFrozenRows(3);
  sheet.getRange('A3:M1000').createFilter();
}

function getUserSpreadsheet_() {
  const sheetId = PropertiesService.getUserProperties().getProperty(USER_SHEET_KEY);
  if (!sheetId) {
    throw new Error('No Google Sheet connected yet. Please click "Connect & Create My Ledger" first.');
  }
  const ss = SpreadsheetApp.openById(sheetId);
  const data = ss.getSheetByName(DATA_SHEET_NAME);
  if (!data) {
    throw new Error('Sheet "Data" not found in your connected ledger.');
  }
  return { ss, data };
}

function getSheetData() {
  const { ss } = getUserSpreadsheet_();
  return readEntriesFromSheet_(ss);
}

function readEntriesFromSheet_(ss) {
  const data = ss.getSheetByName(DATA_SHEET_NAME);
  if (!data) return [];

  const lastRow = data.getLastRow();
  if (lastRow < 4) return [];

  const values = data.getRange(4, 1, lastRow - 3, 13).getDisplayValues();
  const entries = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[2] || String(r[2]).trim() === '') continue;

    const given = Number(String(r[7]).replace(/[^0-9.-]+/g, '')) || 0;
    const taken = Number(String(r[8]).replace(/[^0-9.-]+/g, '')) || 0;

    entries.push({
      id: r[0] || ('WR-' + String(i + 1).padStart(3, '0')),
      date: r[1] || '',
      headName: r[2],
      groomName: r[3] || '',
      direction: r[4] || (taken > 0 ? 'Received (In)' : 'Given (Out)'),
      category: r[5] || 'Other',
      method: r[6] || 'Cash',
      given: given,
      taken: taken,
      notes: r[12] || ''
    });
  }
  return entries;
}

function getNextEntryId_(data) {
  const lastRow = data.getLastRow();
  let maxNum = 0;
  if (lastRow >= 4) {
    const ids = data.getRange(4, 1, lastRow - 3, 1).getDisplayValues();
    for (let i = 0; i < ids.length; i++) {
      const match = String(ids[i][0] || '').match(/WR-(\d+)/i);
      if (match) {
        const n = parseInt(match[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  return 'WR-' + String(maxNum + 1).padStart(3, '0');
}

function saveEntryToSheet(entry) {
  const { data } = getUserSpreadsheet_();

  if (!entry || !entry.headName || String(entry.headName).trim() === '') {
    throw new Error('Head Name is required.');
  }

  const colC = data.getRange('C4:C1000').getValues();
  let nextRow = -1;
  for (let i = 0; i < colC.length; i++) {
    if (String(colC[i][0]).trim() === '') {
      nextRow = i + 4;
      break;
    }
  }
  if (nextRow === -1) {
    nextRow = Math.max(4, data.getLastRow() + 1);
  }

  const entryId = getNextEntryId_(data);
  writeRow_(data, nextRow, entryId, entry);

  return { success: true, id: entryId, row: nextRow };
}

function updateEntryInSheet(entry) {
  const { data } = getUserSpreadsheet_();
  const targetId = String(entry && entry.id || '').trim();
  if (!targetId) throw new Error('Entry ID is required to update.');

  const lastRow = data.getLastRow();
  if (lastRow < 4) throw new Error('No entries found in sheet.');

  const ids = data.getRange(4, 1, lastRow - 3, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === targetId) {
      const rowNum = i + 4;
      writeRow_(data, rowNum, targetId, entry);
      return { success: true, id: targetId, row: rowNum };
    }
  }
  throw new Error('Entry ' + targetId + ' not found in Google Sheet.');
}

function deleteEntryFromSheet(entryId) {
  const { data } = getUserSpreadsheet_();
  const targetId = String(entryId || '').trim();
  if (!targetId) throw new Error('Entry ID is required to delete.');

  const lastRow = data.getLastRow();
  if (lastRow < 4) throw new Error('No entries found in sheet.');

  const ids = data.getRange(4, 1, lastRow - 3, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === targetId) {
      const rowNum = i + 4;
      data.deleteRow(rowNum);
      return { success: true, id: targetId };
    }
  }
  throw new Error('Entry ' + targetId + ' not found in Google Sheet.');
}

function replaceAllEntriesInSheet(newEntries) {
  const { ss, data } = getUserSpreadsheet_();
  const list = Array.isArray(newEntries) ? newEntries : [];

  const maxRows = Math.max(data.getMaxRows(), 1000);
  if (maxRows >= 4) {
    data.getRange(4, 1, maxRows - 3, 13).clearContent();
  }

  let maxNum = 0;
  list.forEach((entry, idx) => {
    const rowNum = idx + 4;
    const rawId = String(entry && entry.id || '').trim();
    const match = rawId.match(/WR-(\d+)/i);
    let entryId = rawId;
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    } else {
      maxNum += 1;
      entryId = 'WR-' + String(maxNum).padStart(3, '0');
    }
    writeRow_(data, rowNum, entryId, entry || {});
  });

  return { success: true, count: list.length, entries: readEntriesFromSheet_(ss) };
}

function writeRow_(data, rowNum, entryId, entry) {
  const given = Number(entry.given) || 0;
  const taken = Number(entry.taken) || 0;

  data.getRange(rowNum, 1, 1, 9).setValues([[
    entryId,
    entry.date || '',
    String(entry.headName || '').trim(),
    String(entry.groomName || '').trim(),
    entry.direction || (taken > 0 ? 'Received (In)' : 'Given (Out)'),
    entry.category || 'Other',
    entry.method || 'Cash',
    given,
    taken
  ]]);
  data.getRange(rowNum, 13).setValue(entry.notes || '');

  data.getRange(rowNum, 10).setFormula(`=I${rowNum}-H${rowNum}`);
  data.getRange(rowNum, 11).setFormula(`=SUMIF($C$4:$C$1000, C${rowNum}, $J$4:$J$1000)`);
  data.getRange(rowNum, 12).setFormula(`=IF(K${rowNum}>0,"We Owe Them",IF(K${rowNum}<0,"They Owe Us","Settled"))`);
}
