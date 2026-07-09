const COLUMN_MAP = {
  SNO: 1,
  District: 2,
  Block: 3,
  'Gram Panchayat': 4,
  Village: 5,
  'Head of Family': 6,
  'Member Name': 7,
  Mobile: 8,
  Gender: 9,
  Age: 10,
  'Aadhaar Number': 11,
  'Enrollment Number': 12,
  Remark: 13,
  'Updated At': 14
};

const EXPECTED_HEADERS = [
  'SNO',
  'District',
  'Block',
  'Gram Panchayat',
  'Village',
  'Head of Family',
  'Member Name',
  'Mobile',
  'Gender',
  'Age',
  'Aadhaar Number',
  'Enrollment Number',
  'Remark',
  'Updated At'
];

/**
 * Open the target spreadsheet.
 * Prefers an explicit SPREADSHEET_ID when the script is deployed standalone.
 */
function getSpreadsheet() {
  if (typeof SPREADSHEET_ID !== 'undefined' && SPREADSHEET_ID && SPREADSHEET_ID !== 'PASTE_YOUR_SPREADSHEET_ID_HERE') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }

  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSpreadsheet) {
    return activeSpreadsheet;
  }

  throw new Error('Spreadsheet not configured. Set SPREADSHEET_ID in Code.gs, or bind the Apps Script to the Google Sheet.');
}

/**
 * Returns the active sheet used by the app.
 */
function getDataSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, EXPECTED_HEADERS.length).setValues([EXPECTED_HEADERS]);
  }

  return sheet;
}

/**
 * Read all records from the sheet and return as JSON.
 */
function getAllData() {
  const sheet = getDataSheet();
  const values = sheet.getDataRange().getValues();

  if (values.length <= 1) {
    return [];
  }

  const headers = values[0];
  return values.slice(1).map(row => buildRecordFromRow(headers, row));
}

/**
 * Retrieve a single record by SNO.
 */
function getRecordById(sno) {
  if (!sno) {
    throw new Error('SNO is required');
  }

  const sheet = getDataSheet();
  const values = sheet.getDataRange().getValues();
  const header = values[0];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row[COLUMN_MAP.SNO - 1].toString() === sno.toString()) {
      return buildRecordFromRow(header, row);
    }
  }

  throw new Error(`Record not found for SNO: ${sno}`);
}

/**
 * Update a record in the sheet. Only Aadhaar, Enrollment, Remark are allowed.
 */
function updateRecord(data) {
  if (!data || !data.sno) {
    throw new Error('Record payload must include sno');
  }

  const sheet = getDataSheet();
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const targetSno = data.sno.toString();

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row[COLUMN_MAP.SNO - 1].toString() === targetSno) {
      const aadhaarValue = (data.aadhaar || '').toString().trim();
      const enrollmentValue = (data.enrollment || '').toString().trim();
      const remarkValue = (data.remark || '').toString().trim();

      sheet.getRange(i + 1, COLUMN_MAP['Aadhaar Number']).setValue(aadhaarValue);
      sheet.getRange(i + 1, COLUMN_MAP['Enrollment Number']).setValue(enrollmentValue);
      sheet.getRange(i + 1, COLUMN_MAP['Remark']).setValue(remarkValue);
      sheet.getRange(i + 1, COLUMN_MAP['Updated At']).setValue(new Date());

      return buildRecordFromRow(headers, sheet.getRange(i + 1, 1, 1, headers.length).getValues()[0]);
    }
  }

  throw new Error(`Record not found for SNO: ${data.sno}`);
}

/**
 * Search records by SNO, Block, or Village.
 */
function searchRecords(filters) {
  const sheet = getDataSheet();
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) {
    return [];
  }

  const header = values[0];
  const searchSno = filters.sno ? filters.sno.toString().trim() : null;
  const searchBlock = filters.block ? filters.block.toString().trim().toLowerCase() : null;
  const searchVillage = filters.village ? filters.village.toString().trim().toLowerCase() : null;

  const results = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const record = buildRecordFromRow(header, row);

    if (searchSno && record.sno.toString() === searchSno) {
      results.push(record);
      continue;
    }

    if (searchBlock && record.block.toLowerCase().includes(searchBlock)) {
      results.push(record);
      continue;
    }

    if (searchVillage && record.village.toLowerCase().includes(searchVillage)) {
      results.push(record);
      continue;
    }
  }

  return results;
}

/**
 * Convert a sheet row into a JSON record object.
 */
function buildRecordFromRow(headers, row) {
  const record = {};
  for (let i = 0; i < headers.length; i++) {
    const key = headers[i].toString().trim();
    record[normalizeKey(key)] = row[i];
  }
  return record;
}

/**
 * Normalize header keys for consistent JSON fields.
 */
function normalizeKey(key) {
  const lookup = {
    'SNO': 'sno',
    'District': 'district',
    'Block': 'block',
    'Gram Panchayat': 'gp',
    'Village': 'village',
    'Head of Family': 'hof',
    'Member Name': 'member',
    'Mobile': 'mobile',
    'Gender': 'gender',
    'Age': 'age',
    'Aadhaar Number': 'aadhaar',
    'Enrollment Number': 'enrollment',
    'Remark': 'remark',
    'Updated At': 'updatedAt'
  };
  return lookup[key] || key;
}

/**
 * Create a new record in the sheet. If `sno` not provided, auto-increment.
 */
function createRecord(data) {
  const sheet = getDataSheet();
  const values = sheet.getDataRange().getValues();
  const headers = values.length ? values[0].map(cell => cell.toString().trim()) : EXPECTED_HEADERS.slice();

  // Determine SNO
  let sno = data && data.sno ? data.sno.toString() : null;
  if (!sno) {
    // find max existing SNO
    let max = 0;
    for (let i = 1; i < values.length; i++) {
      const v = parseInt(values[i][COLUMN_MAP.SNO - 1], 10);
      if (!isNaN(v) && v > max) max = v;
    }
    sno = (max + 1).toString();
  }

  const row = [];
  for (let i = 0; i < headers.length; i++) {
    const hdr = headers[i].toString().trim();
    switch (hdr) {
      case 'SNO': row.push(sno); break;
      case 'District': row.push(data.district || ''); break;
      case 'Block': row.push(data.block || ''); break;
      case 'Gram Panchayat': row.push(data.gp || ''); break;
      case 'Village': row.push(data.village || ''); break;
      case 'Head of Family': row.push(data.hof || ''); break;
      case 'Member Name': row.push(data.member || ''); break;
      case 'Mobile': row.push(data.mobile || ''); break;
      case 'Gender': row.push(data.gender || ''); break;
      case 'Age': row.push(data.age || ''); break;
      case 'Aadhaar Number': row.push(data.aadhaar || ''); break;
      case 'Enrollment Number': row.push(data.enrollment || ''); break;
      case 'Remark': row.push(data.remark || ''); break;
      case 'Updated At': row.push(new Date()); break;
      default: row.push('');
    }
  }

  sheet.appendRow(row);
  const lastRow = sheet.getRange(sheet.getLastRow(), 1, 1, headers.length).getValues()[0];
  return buildRecordFromRow(headers, lastRow);
}
