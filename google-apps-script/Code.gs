const SHEET_NAME = 'BuyBackBatches';
const HEADERS = [
  'id', 'inputDate', 'farmerName', 'batchNumber', 'brand', 'inputChicks',
  'catchingDate', 'catchingBirds', 'mortalityBird', 'fcr', 'netWeight',
  'averageWeight', 'feedBagsPer1000', 'totalFeedBagQuantity', 'mortalityRate', 'farm',
];
const KPI_STANDARD_HEADERS = ['metricKey', 'standard', 'standardRate', 'updatedAt', 'status'];
const VERIFIED_SHEET_NAME = 'VerifiedCatching';
const VERIFIED_HEADERS = ['Verified At', 'Date', 'Farmer Name', 'Batch No', 'Customer Name', 'Bill No', 'Total NOB', 'Total Weight', 'Total Price', 'Total Amount', 'Input Date', 'Copy No', 'Edited', 'Source Key'];
const KPI_METRIC_KEYS = ['fcr', 'averageWeight', 'mortalityRate', 'pefPassRate'];

function setup() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!spreadsheetId) throw new Error('Set SPREADSHEET_ID in Project Settings > Script properties first.');
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  else {
    ensureMortalityRateHeader(sheet);
    ensureFarmHeader(sheet);
  }
  ensureKpiStandardsSheet(spreadsheet);
}

/**
 * One-time maintenance helper for BuyBackBatches. Run manually from the Apps
 * Script editor only when you want to compact completely empty rows between
 * saved records. It keeps rows with any value or formula in columns A:O.
 */
function removeEmptyBuyBackRows() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!spreadsheetId) throw new Error('Set SPREADSHEET_ID in Project Settings > Script properties first.');
  const sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('The BuyBackBatches tab was not found.');

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const dataRange = sheet.getRange(2, 1, lastRow - 1, HEADERS.length);
  const values = dataRange.getValues();
  const formulas = dataRange.getFormulas();
  const emptyRows = [];

  values.forEach((row, index) => {
    const hasValue = row.some((value) => value !== '' && value !== null);
    const hasFormula = formulas[index].some((formula) => formula !== '');
    if (!hasValue && !hasFormula) emptyRows.push(index + 2);
  });

  // Delete bottom-up in contiguous groups so earlier row numbers stay valid.
  let removed = 0;
  for (let index = emptyRows.length - 1; index >= 0;) {
    const endRow = emptyRows[index];
    let startRow = endRow;
    index -= 1;
    while (index >= 0 && emptyRows[index] === startRow - 1) {
      startRow = emptyRows[index];
      index -= 1;
    }
    const count = endRow - startRow + 1;
    sheet.deleteRows(startRow, count);
    removed += count;
  }
  console.log('Removed ' + removed + ' completely empty BuyBackBatches rows.');
  return removed;
}

function doPost(event) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(event.postData.contents || '{}');
    const expectedKey = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!expectedKey || body.key !== expectedKey) return json({ ok: false, error: 'Unauthorized.' });
    const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!spreadsheetId) throw new Error('SPREADSHEET_ID is not configured.');
    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Run setup() before using the app.');

    if (body.action === 'breakdownList') {
      const breakdownSheet = spreadsheet.getSheetByName('CatchingBreakdown');
      if (!breakdownSheet) throw new Error('The CatchingBreakdown tab was not found in the database.');
      return json({ ok: true, breakdownRows: readCatchingBreakdown(breakdownSheet) });
    }

    if (body.action === 'catchingVerifyList') {
      const source = spreadsheet.getSheetByName('CatchingBreakdown');
      if (!source) throw new Error('The CatchingBreakdown tab was not found in the database.');
      ensureFarmHeader(sheet);
      return json({ ok: true, verifyRows: readCatchingVerifyRows(source, sheet), verifiedKeys: readVerifiedKeys(spreadsheet) });
    }

    if (body.action === 'verifiedList') {
      return json({ ok: true, verifyRows: readVerifiedRows(spreadsheet) });
    }

    if (body.action === 'catchingVerifySave') {
      lock.waitLock(10000);
      const source = spreadsheet.getSheetByName('CatchingBreakdown');
      if (!source) throw new Error('The CatchingBreakdown tab was not found in the database.');
      const result = saveVerifiedCatching(spreadsheet, source, body.keys, body.edits);
      return json({ ok: true, saved: result.saved, skipped: result.skipped, verifiedKeys: result.verifiedKeys });
    }

    if (body.action === 'kpiSummaryList') {
      const kpiSheet = spreadsheet.getSheetByName('KPI-Summary');
      if (!kpiSheet) throw new Error('The KPI-Summary tab was not found in the database.');
      return json({ ok: true, kpiSummaryRows: readKpiSummary(kpiSheet) });
    }

    if (body.action === 'kpiDashboard') {
      ensureMortalityRateHeader(sheet);
      const month = String(body.month ?? '').trim();
      return json({ ok: true, ...readKpiDashboard(spreadsheet, sheet, month) });
    }

    if (body.action === 'kpiStandardsGet') {
      const standardsSheet = ensureKpiStandardsSheet(spreadsheet);
      return json({ ok: true, kpiStandards: readKpiStandards(standardsSheet) });
    }

    if (body.action === 'kpiBatchPassSummaryList') {
      const standardsSheet = ensureKpiStandardsSheet(spreadsheet);
      const standards = readKpiStandards(standardsSheet);
      const month = String(body.month ?? '').trim();
      if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Provide a valid KPI month in YYYY-MM format.');
      const breakdownSheet = standards.pefPassRate.standard === null ? null : spreadsheet.getSheetByName('CatchingBreakdown');
      if (standards.pefPassRate.standard !== null && !breakdownSheet) throw new Error('The CatchingBreakdown tab was not found in the database.');
      return json({
        ok: true,
        kpiBatchPassSummaries: readKpiBatchPassSummaries(sheet, standards, breakdownSheet, month),
      });
    }

    if (body.action === 'kpiResultsSave') {
      lock.waitLock(30000);
      saveKpiResults(spreadsheet, body.rows);
      return json({ ok: true });
    }

    if (body.action === 'kpiStatusSave') {
      lock.waitLock(10000);
      const standards = saveKpiStatus(spreadsheet, body.metricKey, body.active);
      return json({ ok: true, kpiStandards: standards });
    }

    if (body.action === 'kpiStandardSave') {
      lock.waitLock(10000);
      const standards = saveKpiStandard(spreadsheet, body.metricKey, body.standard);
      return json({ ok: true, kpiStandards: standards });
    }

    if (body.action === 'list') {
      ensureMortalityRateHeader(sheet);
      ensureFarmHeader(sheet);
      const lastRow = sheet.getLastRow();
      const rows = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      // Drop blank and incomplete spreadsheet rows before serializing the
      // response. This keeps manually inserted empty rows out of the app and
      // avoids sending hundreds of empty records over the network.
      const batches = rows
        .filter(isCompleteBatchRow)
        .map(rowToBatch)
        .sort((a, b) => b.inputDate.localeCompare(a.inputDate));
      return json({ ok: true, batches });
    }

    lock.waitLock(10000);
    if (body.action === 'create') {
      ensureMortalityRateHeader(sheet);
      ensureFarmHeader(sheet);
      const batch = body.batch;
      const lastRow = sheet.getLastRow();
      const existing = lastRow < 2 ? [] : sheet.getRange(2, 2, lastRow - 1, 3).getValues();
      const duplicate = existing.some((row) => asIsoDate(row[0]) === String(batch.inputDate)
        && String(row[2]).trim().toLocaleUpperCase() === String(batch.batchNumber).trim().toLocaleUpperCase());
      if (duplicate) return json({ ok: false, code: 'duplicate', error: 'A batch with this input date and batch number already exists.' });
      const id = Utilities.getUuid();
      const saved = Object.assign({}, batch, { id });
      sheet.appendRow(batchToRow(saved));
      return json({ ok: true, batch: saved });
    }
    if (body.action === 'update') {
      ensureMortalityRateHeader(sheet);
      const batch = body.batch;
      const ids = sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues().flat();
      const index = ids.indexOf(String(batch.id));
      if (index < 0) return json({ ok: true });
      const rowNumber = index + 2;
      const current = rowToBatch(sheet.getRange(rowNumber, 1, 1, HEADERS.length).getValues()[0]);
      const catchingBirds = Number(batch.catchingBirds);
      const mortalityBird = Number(batch.mortalityBird);
      const totalInputBirds = catchingBirds + mortalityBird;
      const saved = Object.assign({}, current, batch, {
        // Stored as a fraction: the column is percent-formatted (0.017 shows as 1.70%).
        mortalityRate: totalInputBirds > 0 ? mortalityBird / totalInputBirds : 0,
      });
      sheet.getRange(rowNumber, 1, 1, HEADERS.length).setValues([batchToRow(saved)]);
      sheet.getRange(rowNumber, HEADERS.indexOf('mortalityRate') + 1).setNumberFormat('0.00%');
      return json({ ok: true, batch: saved });
    }
    return json({ ok: false, error: 'Unknown action.' });
  } catch (error) {
    return json({ ok: false, error: String(error) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// Identical rows (same date, batch and bill) get copy numbers 0, 1, ... in sheet order,
// so each of them can be verified on its own.
function verifyKey(date, batchNumber, billNo, copy) {
  return [date, String(batchNumber).trim(), String(billNo).trim(), copy || 0].join('|');
}

function withCopyNumbers(rows) {
  const seen = {};
  return rows.map((row) => {
    const base = verifyKey(row.date, row.batchNumber, row.billNo, 0);
    const copy = seen[base] || 0;
    seen[base] = copy + 1;
    return Object.assign({}, row, { copy: copy, key: verifyKey(row.date, row.batchNumber, row.billNo, copy) });
  });
}

// Reads the CatchingBreakdown tab for the verification page. Columns are found by header name,
// so hidden or reordered columns do not matter.
function readCatchingVerifyRows(sheet, batchSheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const values = lastRow < 2 || lastColumn < 1 ? [] : sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(normalizeHeader);
  const column = (...names) => headers.findIndex((header) => names.map(normalizeHeader).includes(header));
  const c = {
    date: column('Date'), farmerName: column('Farmer Name', 'Farmer'), batchNumber: column('Batch No', 'Batch Number'),
    customerName: column('Customer Name', 'Customer'), billNo: column('Bill No', 'Bill Number'), totalNob: column('Total NOB'),
    totalWeight: column('Total Weight'), totalPrice: column('Total Price'), totalAmount: column('Total Amount'),
    inputDate: column('InputDate', 'Input Date'),
  };
  const farmByBatchDate = {};
  const farmsByBatchFarmer = {};
  const farmsByBatch = {};
  if (batchSheet && batchSheet.getLastRow() > 1) {
    batchSheet.getRange(2, 1, batchSheet.getLastRow() - 1, HEADERS.length).getValues().forEach((batchRow) => {
      const batch = rowToBatch(batchRow);
      const batchKey = normalizeBatchNumber(batch.batchNumber);
      const farm = String(batch.farm ?? '').trim();
      if (!batchKey || !farm) return;
      farmByBatchDate[batchKey + '|' + batch.inputDate] = farm;
      const farmerKey = batchKey + '|' + String(batch.farmerName ?? '').trim().toLocaleUpperCase();
      (farmsByBatchFarmer[farmerKey] || (farmsByBatchFarmer[farmerKey] = new Set())).add(farm);
      (farmsByBatch[batchKey] || (farmsByBatch[batchKey] = new Set())).add(farm);
    });
  }
  if (c.date < 0 || c.batchNumber < 0 || c.billNo < 0 || c.totalNob < 0 || c.totalWeight < 0 || c.totalPrice < 0 || c.totalAmount < 0) {
    throw new Error('CatchingBreakdown needs Date, Batch No, Bill No, Total NOB, Total Weight, Total Price and Total Amount columns in row 1.');
  }
  return withCopyNumbers(values.slice(1)
    .filter((row) => String(row[c.batchNumber] ?? '').trim() !== '')
    .map((row) => {
      const dateValue = row[c.date];
      const date = dateValue instanceof Date ? asIsoDate(dateValue) : String(dateValue ?? '').slice(0, 10);
      const inputValue = c.inputDate < 0 ? '' : row[c.inputDate];
      const inputDate = inputValue instanceof Date ? asIsoDate(inputValue) : String(inputValue ?? '').slice(0, 10);
      const batchNumber = stringCell(row, c.batchNumber).trim();
      const batchKey = normalizeBatchNumber(batchNumber);
      const farmerName = stringCell(row, c.farmerName);
      const farmerKey = batchKey + '|' + farmerName.trim().toLocaleUpperCase();
      const matchingFarmsByFarmer = farmsByBatchFarmer[farmerKey];
      const matchingFarms = farmsByBatch[batchKey];
      return {
        date: date,
        inputDate: inputDate,
        farmerName: farmerName,
        farm: farmByBatchDate[batchKey + '|' + inputDate] || (matchingFarmsByFarmer && matchingFarmsByFarmer.size === 1 ? Array.from(matchingFarmsByFarmer)[0] : '') || (matchingFarms && matchingFarms.size === 1 ? Array.from(matchingFarms)[0] : ''),
        batchNumber: batchNumber,
        customerName: stringCell(row, c.customerName),
        billNo: stringCell(row, c.billNo).trim(),
        totalNob: numericCell(row, c.totalNob),
        totalWeight: numericCell(row, c.totalWeight),
        totalPrice: numericCell(row, c.totalPrice),
        totalAmount: numericCell(row, c.totalAmount),
      };
    }));
}

function readVerifiedKeys(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(VERIFIED_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const seen = {};
  return sheet.getRange(2, 2, sheet.getLastRow() - 1, 13).getValues().map((row) => {
    // Rows saved with a Source Key use it (it stays valid even if the bill was edited before saving).
    if (String(row[12] ?? '') !== '') return String(row[12]);
    const date = row[0] instanceof Date ? asIsoDate(row[0]) : String(row[0]).slice(0, 10);
    const base = verifyKey(date, row[2], row[4], 0);
    // Rows saved before copy numbers existed have no value: count them in order.
    const copy = row[10] === '' || row[10] === null ? (seen[base] || 0) : Number(row[10]);
    seen[base] = Math.max(seen[base] || 0, copy + 1);
    return verifyKey(date, row[2], row[4], copy);
  });
}

// The saved (verified, possibly corrected) rows, used by the Input vs Catching Breakdown report.
function readVerifiedRows(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(VERIFIED_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const asDate = (value) => value instanceof Date ? asIsoDate(value) : String(value ?? '').slice(0, 10);
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, VERIFIED_HEADERS.length).getValues()
    .filter((row) => String(row[3] ?? '').trim() !== '')
    .map((row) => ({
      date: asDate(row[1]),
      inputDate: asDate(row[10]),
      farmerName: String(row[2] ?? ''),
      batchNumber: String(row[3] ?? '').trim(),
      customerName: String(row[4] ?? ''),
      billNo: String(row[5] ?? '').trim(),
      totalNob: Number(row[6]) || 0,
      totalWeight: Number(row[7]) || 0,
      totalPrice: Number(row[8]) || 0,
      totalAmount: Number(row[9]) || 0,
      key: '',
    }));
}

// Copies the chosen CatchingBreakdown rows (by date|batch|bill key) into the VerifiedCatching tab.
// Values are re-read from the source tab here, so what is saved is exactly what is in the sheet.
function saveVerifiedCatching(spreadsheet, source, keys, edits) {
  if (!Array.isArray(keys) || keys.length === 0) throw new Error('Choose at least one batch to verify.');
  let target = spreadsheet.getSheetByName(VERIFIED_SHEET_NAME);
  if (!target) target = spreadsheet.insertSheet(VERIFIED_SHEET_NAME);
  if (target.getLastRow() === 0) target.appendRow(VERIFIED_HEADERS);
  const wanted = {};
  keys.forEach((key) => { wanted[String(key)] = true; });
  const done = {};
  readVerifiedKeys(spreadsheet).forEach((key) => { done[key] = true; });
  const changes = edits && typeof edits === 'object' ? edits : {};
  const now = new Date();
  const rows = [];
  let skipped = 0;
  readCatchingVerifyRows(source).forEach((row) => {
    const key = row.key;
    if (!wanted[key]) return;
    if (done[key]) { skipped += 1; return; }
    done[key] = true;
    const change = changes[key];
    const edited = change && typeof change === 'object';
    const value = Object.assign({}, row);
    if (edited) {
      // Only these fields can be corrected, and numbers must be valid.
      if (typeof change.date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(change.date)) value.date = change.date;
      if (typeof change.billNo === 'string') value.billNo = change.billNo.trim();
      if (typeof change.customerName === 'string') value.customerName = change.customerName.trim();
      ['totalNob', 'totalWeight', 'totalPrice', 'totalAmount'].forEach((field) => {
        if (change[field] === undefined || change[field] === null || change[field] === '') return;
        const number = Number(change[field]);
        if (!isFinite(number) || number < 0) throw new Error('Edited values must be valid numbers.');
        value[field] = number;
      });
    }
    rows.push([now, value.date, row.farmerName, row.batchNumber, value.customerName, value.billNo, value.totalNob, value.totalWeight, value.totalPrice, value.totalAmount, row.inputDate, row.copy, edited ? 'Yes' : '', key]);
  });
  if (rows.length) target.getRange(target.getLastRow() + 1, 1, rows.length, VERIFIED_HEADERS.length).setValues(rows);
  return { saved: rows.length, skipped: skipped, verifiedKeys: readVerifiedKeys(spreadsheet) };
}

function readCatchingBreakdown(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const values = lastRow < 1 || lastColumn < 1 ? [] : sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(normalizeHeader);
  const column = (name, ...aliases) => {
    const candidates = [name, ...aliases].map(normalizeHeader);
    return headers.findIndex((header) => candidates.includes(header));
  };
  const columns = {
    date: column('Date'),
    type: column('Type'),
    farmerName: column('Farmer Name', 'Farmer'),
    batchNumber: column('Batch No', 'Batch Number'),
    customerName: column('Customer Name', 'Customer'),
    billNo: column('Bill No', 'Bill Number'),
    disableNob: column('Disable NOB', 'Disabled NOB'),
    disableWeight: column('Disable Weight', 'Disabled Weight'),
    disablePrice: column('Disable Price', 'Disabled Price'),
    healthyNob: column('Healthy NOB'),
    healthyWeight: column('Healthy Weight'),
    healthyAverageWeight: column('Healthy Avg Weight', 'Healthy Average Weight'),
    healthyPrice: column('Healthy Price'),
    healthyAmount: column('Healthy Amount'),
    totalNob: column('Total NOB'),
    age: column('Age'),
    ageTotalNob: column('Age*Total NOB', 'Age Total NOB'),
  };
  if (columns.batchNumber < 0 || columns.healthyNob < 0 || columns.disableNob < 0 || columns.totalNob < 0 || columns.age < 0 || columns.ageTotalNob < 0) {
    throw new Error('CatchingBreakdown needs Batch No, Healthy NOB, Disable NOB, Total NOB, Age and Age*Total NOB columns in row 1.');
  }

  return values.slice(1)
    .filter((row) => String(row[columns.batchNumber] ?? '').trim() !== '')
    .map((row) => {
      const healthyNob = numericCell(row, columns.healthyNob);
      const disableNob = numericCell(row, columns.disableNob);
      const totalValue = columns.totalNob < 0 ? '' : row[columns.totalNob];
      const totalNob = totalValue === '' || totalValue === null ? healthyNob + disableNob : numericCell(row, columns.totalNob);
      const dateValue = columns.date < 0 ? '' : row[columns.date];
      return {
        date: dateValue instanceof Date ? asIsoDate(dateValue) : String(dateValue ?? '').slice(0, 10),
        type: stringCell(row, columns.type),
        farmerName: stringCell(row, columns.farmerName),
        batchNumber: stringCell(row, columns.batchNumber).trim(),
        customerName: stringCell(row, columns.customerName),
        billNo: stringCell(row, columns.billNo),
        disableNob,
        disableWeight: numericCell(row, columns.disableWeight),
        disablePrice: numericCell(row, columns.disablePrice),
        healthyNob,
        healthyWeight: numericCell(row, columns.healthyWeight),
        healthyAverageWeight: numericCell(row, columns.healthyAverageWeight),
        healthyPrice: numericCell(row, columns.healthyPrice),
        healthyAmount: numericCell(row, columns.healthyAmount),
        totalNob,
        age: columns.age < 0 ? null : numericCell(row, columns.age),
        ageTotalNob: columns.ageTotalNob < 0 ? null : numericCell(row, columns.ageTotalNob),
      };
    });
}

function readKpiSummary(sheet) {
  const lastRow = sheet.getLastRow();
  // KPI fields are defined in A:I. Ignore stray data or formatting to the
  // right of the summary columns so a distant cell cannot inflate this read.
  const values = lastRow < 1 ? [] : sheet.getRange(1, 1, lastRow, 9).getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(normalizeHeader);
  const column = (...names) => headers.findIndex((header) => names.map(normalizeHeader).includes(header));
  const monthColumn = column('Month', 'Date', 'Period');
  const percentColumns = {
    averageWeight: 6,
    fcr: 7,
    mortalityRate: 8,
  };
  const expectedPercentHeaders = [
    [percentColumns.averageWeight, 'averageWeight %'],
    [percentColumns.fcr, 'fcr %'],
    [percentColumns.mortalityRate, 'mortalityRate %'],
  ];
  if (expectedPercentHeaders.some(([index, name]) => headers[index] !== normalizeHeader(name))) {
    throw new Error('KPI-Summary needs G: averageWeight %, H: fcr %, and I: mortalityRate % columns.');
  }
  const columns = {
    month: monthColumn < 0 ? 0 : monthColumn,
    // Read the pass-rate fields from percentage columns G:I, not raw columns B:D.
    fcr: percentColumns.fcr,
    averageWeight: percentColumns.averageWeight,
    mortalityRate: percentColumns.mortalityRate,
    pefPassRate: 5,
  };
  return values.slice(1)
    .map((row) => ({
      month: monthCell(row[columns.month]),
      fcr: nullableNumericCell(row[columns.fcr]),
      averageWeight: nullableNumericCell(row[columns.averageWeight]),
      mortalityRate: nullableNumericCell(row[columns.mortalityRate]),
      pefPassRate: nullableNumericCell(row[columns.pefPassRate]),
    }))
    .filter((row) => /^\d{4}-\d{2}$/.test(row.month));
}

function ensureKpiStandardsSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName('KPI-Standards');
  if (!sheet) sheet = spreadsheet.insertSheet('KPI-Standards');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(KPI_STANDARD_HEADERS);
  } else {
    const width = Math.max(4, sheet.getLastColumn());
    const headers = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(normalizeHeader);
    if (headers[0] !== normalizeHeader('metricKey') || headers[1] !== normalizeHeader('standard')) {
      throw new Error('KPI-Standards needs metricKey, standard, standardRate and updatedAt columns in row 1.');
    }
    if (headers[2] === normalizeHeader('updatedAt')) sheet.insertColumnBefore(3);
    else if (headers[2] && headers[2] !== normalizeHeader('standardRate')) throw new Error('KPI-Standards column C must be standardRate.');
    // Only write headers that are not already correct; unconditional writes slow down every read.
    if (sheet.getRange(1, 3).getDisplayValue() !== 'standardRate') sheet.getRange(1, 3).setValue('standardRate');
    if (sheet.getRange(1, 4).getDisplayValue() !== 'updatedAt') sheet.getRange(1, 4).setValue('updatedAt');
    // Column E holds the card's Active / Inactive status.
    if (!String(sheet.getRange(1, 5).getDisplayValue() || '').trim()) sheet.getRange(1, 5).setValue('status');
  }
  return sheet;
}

function readKpiStandards(sheet) {
  const standards = {
    fcr: { standard: null, active: true },
    averageWeight: { standard: null, active: true },
    mortalityRate: { standard: null, active: true },
    pefPassRate: { standard: null, active: true },
  };
  if (sheet.getLastRow() < 2) return standards;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  rows.forEach((row) => {
    const metricKey = String(row[0] ?? '').trim();
    if (KPI_METRIC_KEYS.includes(metricKey)) {
      standards[metricKey] = {
        standard: nullableNumericCell(row[1]),
        // A blank status means Active so existing sheets keep working.
        active: String(row[4] ?? '').trim().toLowerCase() !== 'inactive',
      };
    }
  });
  return standards;
}

function saveKpiStandard(spreadsheet, metricKey, standard) {
  const key = String(metricKey ?? '').trim();
  const value = Number(standard);
  if (!KPI_METRIC_KEYS.includes(key)
    || !Number.isFinite(value) || value < 0) {
    throw new Error('Provide a valid KPI metric and standard.');
  }
  const sheet = ensureKpiStandardsSheet(spreadsheet);
  const lastRow = sheet.getLastRow();
  const keys = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
  const existingIndex = keys.indexOf(key);
  const updatedAt = new Date();
  if (existingIndex < 0) sheet.appendRow([key, value, '', updatedAt, 'Active']);
  else {
    sheet.getRange(existingIndex + 2, 2).setValue(value);
    sheet.getRange(existingIndex + 2, 4).setValue(updatedAt);
  }
  return readKpiStandards(sheet);
}

// Monthly KPI results go to the 'KPI-Results' tab of the spreadsheet named by the optional
// KPI_RESULTS_SPREADSHEET_ID script property (a shared, all-department sheet); without it the
// tab is created in the main database spreadsheet. One row per department + month + KPI.
const KPI_RESULTS_SHEET_NAME = 'KPI-Results';
const KPI_RESULTS_HEADERS = ['Department Name', 'Month', 'KPI No', 'KPI Name', 'Value', 'Standard', 'Status', 'Days (data)', 'Computed At'];

function saveKpiResults(spreadsheet, rows) {
  if (!Array.isArray(rows) || !rows.length) throw new Error('No KPI results to save.');
  const targetId = PropertiesService.getScriptProperties().getProperty('KPI_RESULTS_SPREADSHEET_ID');
  const target = targetId ? SpreadsheetApp.openById(targetId) : spreadsheet;
  let sheet = target.getSheetByName(KPI_RESULTS_SHEET_NAME);
  if (!sheet) sheet = target.insertSheet(KPI_RESULTS_SHEET_NAME);
  if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, KPI_RESULTS_HEADERS.length).setValues([KPI_RESULTS_HEADERS])
      .setBackground('#002060').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }
  // Month and Standard are text ("December 2026", "≥ 95%"); keep Sheets from turning them into dates.
  sheet.getRange('B:B').setNumberFormat('@');
  sheet.getRange('F:F').setNumberFormat('@');
  const lastRow = sheet.getLastRow();
  const keys = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 3).getDisplayValues()
    .map(function (r) { return [r[0], r[1], r[2]].join('|'); });
  const computedAt = new Date();
  rows.forEach(function (row) {
    const values = [
      String(row.department || ''), String(row.month || ''), String(row.kpiNo || ''), String(row.kpiName || ''),
      row.value === null || row.value === undefined || row.value === '' ? '' : Number(row.value),
      String(row.standard || ''), row.status === 'Inactive' ? 'Inactive' : 'Active',
      '', computedAt, // Days (data) is intentionally left empty
    ];
    const index = keys.indexOf([values[0], values[1], values[2]].join('|'));
    let rowNumber;
    if (index < 0) { rowNumber = sheet.getLastRow() + 1; keys.push([values[0], values[1], values[2]].join('|')); }
    else rowNumber = index + 2;
    sheet.getRange(rowNumber, 1, 1, values.length).setValues([values]);
    sheet.getRange(rowNumber, 5).setNumberFormat('0.00##');
    sheet.getRange(rowNumber, 9).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  });
}

function saveKpiStatus(spreadsheet, metricKey, active) {
  const key = String(metricKey ?? '').trim();
  if (!KPI_METRIC_KEYS.includes(key) || typeof active !== 'boolean') {
    throw new Error('Provide a valid KPI metric and an Active/Inactive status.');
  }
  const sheet = ensureKpiStandardsSheet(spreadsheet);
  const lastRow = sheet.getLastRow();
  const keys = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
  const existingIndex = keys.indexOf(key);
  const status = active ? 'Active' : 'Inactive';
  const updatedAt = new Date();
  if (existingIndex < 0) sheet.appendRow([key, '', '', updatedAt, status]);
  else sheet.getRange(existingIndex + 2, 4, 1, 2).setValues([[updatedAt, status]]);
  return readKpiStandards(sheet);
}

function readKpiDashboard(spreadsheet, batchSheet, requestedMonth) {
  const summarySheet = spreadsheet.getSheetByName('KPI-Summary');
  if (!summarySheet) throw new Error('The KPI-Summary tab was not found in the database.');
  const standardsSheet = ensureKpiStandardsSheet(spreadsheet);
  const kpiSummaryRows = readKpiSummary(summarySheet).sort((a, b) => b.month.localeCompare(a.month));
  const kpiStandards = readKpiStandards(standardsSheet);
  const month = /^\d{4}-(0[1-9]|1[0-2])$/.test(requestedMonth)
    ? requestedMonth
    : (kpiSummaryRows[0]?.month ?? '');
  let kpiBatchPassSummaries = emptyKpiBatchPassSummaries();
  const hasStandards = Object.keys(kpiStandards).some((key) => kpiStandards[key].standard !== null);
  if (month && hasStandards) {
    const breakdownSheet = kpiStandards.pefPassRate.standard === null ? null : spreadsheet.getSheetByName('CatchingBreakdown');
    if (kpiStandards.pefPassRate.standard !== null && !breakdownSheet) throw new Error('The CatchingBreakdown tab was not found in the database.');
    kpiBatchPassSummaries = readKpiBatchPassSummaries(batchSheet, kpiStandards, breakdownSheet, month);
  }
  return { month, kpiSummaryRows, kpiStandards, kpiBatchPassSummaries };
}

function readKpiBatchPassSummaries(batchSheet, standards, breakdownSheet, selectedMonth) {
  const lastRow = batchSheet.getLastRow();
  // BuyBackBatches metrics used by this calculation end in column O.
  const values = lastRow < 1 ? [] : batchSheet.getRange(1, 1, lastRow, 15).getValues();
  const headers = (values[0] || []).map(normalizeHeader);
  const expectedHeaders = [
    [1, 'inputDate'],
    [3, 'batchNumber'],
    [5, 'inputChicks'],
    [6, 'catchingDate'],
    [7, 'catchingBirds'],
    [9, 'fcr'],
    [11, 'averageWeight'],
    [14, 'mortalityRate'],
  ];
  if (expectedHeaders.some(([index, name]) => headers[index] !== normalizeHeader(name))) {
    throw new Error('BuyBackBatches needs inputDate in B, batchNumber in D, inputChicks in F, catchingDate in G, catchingBirds in H, fcr in J, averageWeight in L and mortalityRate in O.');
  }

  const batchMetrics = breakdownSheet ? buildBatchMetricsByNumber(readCatchingBreakdown(breakdownSheet)) : {};
  const summaries = {
    fcr: emptyBatchPassSummary(),
    averageWeight: emptyBatchPassSummary(),
    mortalityRate: emptyBatchPassSummary(),
    pefPassRate: emptyBatchPassSummary(),
  };
  const metrics = [
    { key: 'fcr', column: 9, direction: 'lower' },
    { key: 'averageWeight', column: 11, direction: 'higher' },
    { key: 'mortalityRate', column: 14, direction: 'lower' },
  ];

  values.slice(1).forEach((row) => {
    if (String(row[3] ?? '').trim() === '') return;
    if (monthCell(row[6]) !== selectedMonth) return;
    metrics.forEach((metric) => {
      const summary = summaries[metric.key];
      const standard = standards[metric.key].standard;
      // Compare in the sheet's stored units. Percentage-formatted cells are
      // stored as fractions (for example 4% is 0.04), so the standard must use
      // the same value entered in the KPI-Standards sheet.
      const actual = nullableNumericCell(row[metric.column]);

      // Exclude batches that cannot be evaluated; the chart shows pass/fail only.
      if (standard === null || actual === null) return;
      summary.total += 1;
      if (metric.direction === 'lower' ? actual <= standard : actual >= standard) {
        summary.passed += 1;
      } else {
        summary.failed += 1;
      }
    });

    const pefStandard = standards.pefPassRate.standard;
    const calculatedPef = calculateBatchPef(row, batchMetrics[normalizeBatchNumber(row[3])]);
    if (pefStandard !== null && calculatedPef !== null) {
      const summary = summaries.pefPassRate;
      summary.total += 1;
      if (calculatedPef >= pefStandard) summary.passed += 1;
      else summary.failed += 1;
    }
  });

  return summaries;
}

function buildBatchMetricsByNumber(breakdownRows) {
  const totals = {};
  breakdownRows.forEach((row) => {
    const key = normalizeBatchNumber(row.batchNumber);
    const age = nullableNumericCell(row.age);
    const totalNob = nullableNumericCell(row.totalNob);
    if (!key || totalNob === null || totalNob <= 0) return;
    const entry = totals[key] || { ageNob: 0, ageWeight: 0, totalNob: 0 };
    entry.totalNob += totalNob;
    if (age === null || age < 0) {
      totals[key] = entry;
      return;
    }
    const ageTotal = nullableNumericCell(row.ageTotalNob);
    entry.ageNob += ageTotal !== null && ageTotal > 0 ? ageTotal : age * totalNob;
    entry.ageWeight += totalNob;
    totals[key] = entry;
  });
  const metrics = {};
  Object.keys(totals).forEach((key) => {
    metrics[key] = {
      averageAge: totals[key].ageWeight > 0 ? totals[key].ageNob / totals[key].ageWeight : null,
      catchingBirds: totals[key].totalNob,
    };
  });
  return metrics;
}

function normalizeBatchNumber(value) {
  return String(value ?? '').trim().toLocaleUpperCase().replace(/\s+/g, '');
}

function calculateBatchPef(row, batchMetrics) {
  const inputChicks = nullableNumericCell(row[5]);
  const catchingBirds = nullableNumericCell(row[7]) ?? batchMetrics?.catchingBirds ?? null;
  const fcr = nullableNumericCell(row[9]);
  const averageWeight = nullableNumericCell(row[11]);
  const ageDays = batchMetrics?.averageAge;
  if (ageDays === null || ageDays === undefined || ageDays <= 0
    || inputChicks === null || inputChicks <= 0 || catchingBirds === null
    || fcr === null || fcr <= 0 || averageWeight === null || averageWeight <= 0) return null;
  const livability = catchingBirds / inputChicks * 100;
  const pef = livability * averageWeight * 100 / (ageDays * fcr);
  return Number.isFinite(pef) ? pef : null;
}

function emptyBatchPassSummary() {
  return { passed: 0, failed: 0, total: 0 };
}

function emptyKpiBatchPassSummaries() {
  return {
    fcr: emptyBatchPassSummary(),
    averageWeight: emptyBatchPassSummary(),
    mortalityRate: emptyBatchPassSummary(),
    pefPassRate: emptyBatchPassSummary(),
  };
}

function monthCell(value) {
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM');
  const text = String(value ?? '').trim();
  const isoMonth = text.match(/^(\d{4}-\d{2})/);
  if (isoMonth) return isoMonth[1];
  const date = new Date(text);
  return Number.isNaN(date.getTime()) ? '' : Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM');
}

function nullableNumericCell(value) {
  if (value === '' || value === null || value === undefined) return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  const parsed = Number(String(value).replace(/,/g, '').replace(/%/g, '').trim());
  return Number.isFinite(parsed) ? parsed : null;
}

function normalizeHeader(value) {
  return String(value ?? '').toLocaleUpperCase().replace(/[^A-Z0-9]/g, '');
}

function numericCell(row, index) {
  if (index < 0) return 0;
  const value = row[index];
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
  const parsed = Number(String(value ?? '').replace(/,/g, '').trim());
  return Number.isFinite(parsed) ? parsed : 0;
}

function stringCell(row, index) {
  return index < 0 ? '' : String(row[index] ?? '').trim();
}

function ensureMortalityRateHeader(sheet) {
  const column = HEADERS.indexOf('mortalityRate') + 1;
  const header = String(sheet.getRange(1, column).getDisplayValue() || '').trim();
  if (!header) {
    sheet.getRange(1, column).setValue('mortalityRate');
    return;
  }
  if (normalizeHeader(header) !== normalizeHeader('mortalityRate')) {
    throw new Error('The BuyBackBatches sheet needs a mortalityRate header in column O.');
  }
}

function ensureFarmHeader(sheet) {
  const column = HEADERS.indexOf('farm') + 1;
  const header = String(sheet.getRange(1, column).getDisplayValue() || '').trim();
  if (!header) {
    sheet.getRange(1, column).setValue('farm');
    return;
  }
  if (normalizeHeader(header) !== normalizeHeader('farm')) {
    throw new Error('The BuyBackBatches sheet needs a farm header in column P.');
  }
}

function batchToRow(batch) {
  return HEADERS.map((key) => batch[key] === undefined || batch[key] === null ? '' : batch[key]);
}

function rowToBatch(row) {
  const value = {};
  HEADERS.forEach((key, index) => value[key] = row[index] === '' ? null : row[index]);
  value.id = String(value.id);
  value.inputDate = asIsoDate(value.inputDate);
  value.catchingDate = value.catchingDate ? asIsoDate(value.catchingDate) : undefined;
  ['inputChicks', 'catchingBirds', 'mortalityBird'].forEach((key) => { if (value[key] !== null) value[key] = Number(value[key]); });
  ['fcr', 'netWeight', 'averageWeight', 'feedBagsPer1000', 'totalFeedBagQuantity', 'mortalityRate'].forEach((key) => { if (value[key] !== null) value[key] = Number(value[key]); });
  return value;
}

function isCompleteBatchRow(row) {
  const inputChicks = Number(row[5]);
  return Boolean(
    String(row[1] ?? '').trim()
    && String(row[2] ?? '').trim()
    && String(row[3] ?? '').trim()
    && String(row[4] ?? '').trim()
    && row[5] !== ''
    && Number.isFinite(inputChicks)
    && inputChicks > 0
  );
}

function asIsoDate(value) {
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(value).slice(0, 10);
}

function json(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
