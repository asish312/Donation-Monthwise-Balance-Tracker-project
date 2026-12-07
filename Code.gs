/**
 * Donation & Monthwise Balance Tracker — Google Apps Script Backend
 * Production-hardened with Script Properties config, LockService concurrency,
 * optimistic Sl No guards, formula-injection sanitization, and PDF statement export.
 */

const MAX_DONOR_NAME_LEN = 200;
const MAX_REMARKS_LEN = 500;
const LOCK_TIMEOUT_MS = 15000;

/**
 * Reads all application configuration from Project Settings (Script Properties).
 * @returns {Object} Validated configuration object.
 * @private
 */
function getConfig_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const required = [
    'SPREADSHEET_ID',
    'SHEET_ENTRIES',
    'DATA_START_ROW',
    'DONOR_TYPES'
  ];

  const missing = required.filter(function (key) {
    return !props[key] || !String(props[key]).trim();
  });

  if (missing.length > 0) {
    throw new Error(
      'Missing Script Properties in Project Settings: ' + missing.join(', ') +
      '. Add them under Project Settings > Script Properties.'
    );
  }

  const dataStartRow = Number(props.DATA_START_ROW);
  if (!Number.isInteger(dataStartRow) || dataStartRow < 2) {
    throw new Error('Script Property DATA_START_ROW must be an integer >= 2.');
  }

  const donorTypes = String(props.DONOR_TYPES)
    .split(',')
    .map(function (t) { return t.trim(); })
    .filter(function (t) { return t.length > 0; });

  if (donorTypes.length === 0) {
    throw new Error('Script Property DONOR_TYPES must contain at least one comma-separated donor type.');
  }

  return {
    spreadsheetId: String(props.SPREADSHEET_ID).trim(),
    sheetEntries: String(props.SHEET_ENTRIES).trim(),
    dataStartRow: dataStartRow,
    donorTypes: donorTypes
  };
}

/**
 * Creates a tagged validation Error so expected user-input errors log as warnings.
 * @param {string} message Validation failure message.
 * @returns {Error}
 * @private
 */
function validationError_(message) {
  const err = new Error(message);
  err.isValidationError = true;
  return err;
}

/**
 * Acquires the script lock with a user-friendly error on timeout.
 * @returns {GoogleAppsScript.Lock.Lock}
 * @private
 */
function acquireScriptLock_() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);
    return lock;
  } catch (err) {
    throw validationError_('Another user is currently saving an entry. Please wait a few seconds and try again.');
  }
}

/**
 * Prevents spreadsheet formula injection (CSV/Sheet injection) by neutralizing
 * leading =, +, -, @, tab, or carriage-return characters.
 * @param {string} text Raw text input.
 * @returns {string} Safe cell string.
 * @private
 */
function sanitizeCellText_(text) {
  const str = String(text || '').trim();
  if (!str) return '';
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * Serves the responsive Donation & Balance Tracker web app.
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  try {
    console.log('doGet: Serving Donation & Balance Tracker web app.');
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Donation & Balance Tracker')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    console.error('doGet failed: ' + (err && err.stack ? err.stack : err));
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><body style="font-family:sans-serif;padding:24px;">' +
      '<h2>Unable to load Donation &amp; Balance Tracker</h2>' +
      '<p>Please check the Apps Script Execution log for details.</p>' +
      '</body></html>'
    ).setTitle('Application Error');
  }
}

/**
 * Reads all donation entries from the Donations Entry sheet using an open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @returns {{entries: Array<Object>, tz: string}}
 * @private
 */
function readDonationEntries_(ss, cfg) {
  const sheet = ss.getSheetByName(cfg.sheetEntries);
  if (!sheet) {
    throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
  }

  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const lastRow = sheet.getLastRow();
  const entries = [];
  const defaultDonorType = cfg.donorTypes[0];

  if (lastRow >= cfg.dataStartRow) {
    const numRows = lastRow - cfg.dataStartRow + 1;
    const values = sheet.getRange(cfg.dataStartRow, 2, numRows, 8).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const slNo = row[0];
      const rawDate = row[1];
      const donorName = String(row[2] || '').trim();
      const cash = parseAmount_(row[3]);
      const bank = parseAmount_(row[4]);
      const remarks = String(row[6] || '').trim();
      const donorType = String(row[7] || defaultDonorType).trim() || defaultDonorType;

      // Skip blank formatted rows
      if (!slNo && !rawDate && !donorName && cash === 0 && bank === 0) {
        continue;
      }

      const dateStr = formatDateIso_(rawDate, tz);
      if (!dateStr) {
        console.warn('readDonationEntries_: Row ' + (cfg.dataStartRow + i) + ' has an unrecognized or empty date.');
      }

      entries.push({
        rowNumber: cfg.dataStartRow + i,
        slNo: Number(slNo) || (entries.length + 1),
        date: dateStr,
        donorName: donorName,
        cash: cash,
        bank: bank,
        total: cash + bank,
        remarks: remarks,
        donorType: donorType
      });
    }
  }

  return { entries: entries, tz: tz };
}

/**
 * Builds the full app payload from an already-open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @returns {Object} Structured entries, KPIs, and analytics.
 * @private
 */
function buildAppData_(ss, cfg) {
  const result = readDonationEntries_(ss, cfg);
  const payload = buildAnalyticsPayload_(result.entries, cfg.donorTypes);
  console.log('buildAppData_: Loaded ' + result.entries.length + ' entries.');
  return payload;
}

/**
 * Fetches all donation entries and computed views/analytics.
 * @returns {Object} Structured entries, summary KPIs, monthly breakdown, and donor-type breakdown.
 */
function getAppData() {
  try {
    const cfg = getConfig_();
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    return buildAppData_(ss, cfg);
  } catch (err) {
    console.error('getAppData failed: ' + (err && err.stack ? err.stack : err));
    throw new Error(err && err.message ? err.message : 'Failed to load tracker data.');
  }
}

/**
 * Generates a formatted PDF monthly summary statement for the selected Donation View month and donor type.
 * @param {string} monthKey 'ALL' or 'YYYY-MM'
 * @param {string} donorType 'ALL' or specific donor type
 * @returns {{filename: string, base64: string}} Base64-encoded PDF file payload
 */
function exportDonationViewPdf(monthKey, donorType) {
  try {
    const selectedMonth = String(monthKey || 'ALL').trim();
    const selectedType = String(donorType || 'ALL').trim();
    const cfg = getConfig_();
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const result = readDonationEntries_(ss, cfg);

    const filtered = result.entries.filter(function (e) {
      if (selectedMonth !== 'ALL' && (!e.date || e.date.slice(0, 7) !== selectedMonth)) {
        return false;
      }
      if (selectedType !== 'ALL' && e.donorType !== selectedType) {
        return false;
      }
      return true;
    });

    if (filtered.length === 0) {
      throw validationError_('No donations match the selected month and donor type.');
    }

    let totalCash = 0;
    let totalBank = 0;
    let totalAll = 0;

    const tableRowsHtml = filtered.map(function (e, idx) {
      totalCash += e.cash;
      totalBank += e.bank;
      totalAll += e.total;
      const rowBg = idx % 2 === 1 ? 'background:#f8fafc;' : '';
      return '<tr style="' + rowBg + '">' +
        '<td class="center">' + (idx + 1) + '</td>' +
        '<td>' + escapeXml_(e.date || '') + '</td>' +
        '<td>' + escapeXml_(e.donorName) + '</td>' +
        '<td>' + escapeXml_(e.donorType) + '</td>' +
        '<td class="num">' + formatNumberServer_(e.cash) + '</td>' +
        '<td class="num">' + formatNumberServer_(e.bank) + '</td>' +
        '<td class="num bold">' + formatNumberServer_(e.total) + '</td>' +
        '<td>' + escapeXml_(e.remarks || '') + '</td>' +
      '</tr>';
    }).join('');

    const monthLabel = selectedMonth === 'ALL' ? 'All Months' : formatMonthLabel_(selectedMonth);
    const typeLabel = selectedType === 'ALL' ? 'All Donor Types' : selectedType;
    const generatedDate = Utilities.formatDate(new Date(), result.tz, 'yyyy-MM-dd');

    const html =
      '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
      '@page { size: A4 portrait; margin: 14mm 12mm; }' +
      'body { font-family: Arial, Helvetica, sans-serif; color: #0f172a; margin: 0; padding: 0; font-size: 10px; }' +
      '.header { border-bottom: 2px solid #1e293b; padding-bottom: 8px; margin-bottom: 12px; }' +
      '.header h1 { font-size: 16px; margin: 0 0 4px 0; color: #0f172a; }' +
      '.meta { font-size: 10px; color: #475569; margin: 0; }' +
      '.kpi-table { width: 100%; border-collapse: separate; border-spacing: 6px 0; margin: 0 -6px 14px -6px; table-layout: fixed; }' +
      '.kpi-cell { border: 1px solid #cbd5e1; border-radius: 4px; padding: 8px 10px; background: #f8fafc; vertical-align: top; }' +
      '.kpi-cell.highlight { background: #eef2ff; border-color: #a5b4fc; }' +
      '.kpi-label { font-size: 8.5px; text-transform: uppercase; color: #475569; font-weight: bold; margin-bottom: 3px; }' +
      '.kpi-val { font-size: 13px; font-weight: bold; color: #0f172a; }' +
      '.kpi-cell.highlight .kpi-val { color: #3730a3; }' +
      '.data-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 9.5px; }' +
      '.data-table thead { display: table-header-group; }' +
      '.data-table th, .data-table td { border: 1px solid #cbd5e1; padding: 6px 5px; vertical-align: top; word-wrap: break-word; overflow-wrap: break-word; }' +
      '.data-table th { background: #1e293b; color: #ffffff; font-size: 8.5px; text-transform: uppercase; text-align: left; font-weight: bold; }' +
      '.data-table th.num, .data-table td.num { text-align: right; }' +
      '.data-table th.center, .data-table td.center { text-align: center; }' +
      '.data-table tr { page-break-inside: avoid; break-inside: avoid; }' +
      '.bold { font-weight: bold; }' +
      '.total-row td { background: #e2e8f0; font-weight: bold; border-top: 2px solid #475569; font-size: 10px; }' +
      '</style></head><body>' +
      '<div class="header">' +
        '<h1>Monthly Donation Summary</h1>' +
        '<p class="meta">Period: <strong>' + escapeXml_(monthLabel) + '</strong> &nbsp;|&nbsp; Donor Type: <strong>' + escapeXml_(typeLabel) + '</strong> &nbsp;|&nbsp; Generated: ' + escapeXml_(generatedDate) + '</p>' +
      '</div>' +
      '<table class="kpi-table"><tr>' +
        '<td class="kpi-cell highlight"><div class="kpi-label">Total Received</div><div class="kpi-val">' + formatRsServer_(totalAll) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Cash</div><div class="kpi-val">' + formatRsServer_(totalCash) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Bank / UPI</div><div class="kpi-val">' + formatRsServer_(totalBank) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Total Donors</div><div class="kpi-val">' + filtered.length + '</div></td>' +
      '</tr></table>' +
      '<table class="data-table">' +
        '<thead><tr>' +
          '<th class="center" style="width:5%;">Sl</th>' +
          '<th style="width:11%;">Date</th>' +
          '<th style="width:26%;">Donor Name &amp; Address</th>' +
          '<th style="width:12%;">Type</th>' +
          '<th class="num" style="width:10%;">Cash</th>' +
          '<th class="num" style="width:11%;">Bank/UPI</th>' +
          '<th class="num" style="width:11%;">Total</th>' +
          '<th style="width:14%;">Remarks</th>' +
        '</tr></thead>' +
        '<tbody>' +
          tableRowsHtml +
          '<tr class="total-row">' +
            '<td colspan="4">TOTAL RECEIVED (' + filtered.length + ' records)</td>' +
            '<td class="num">' + formatRsServer_(totalCash) + '</td>' +
            '<td class="num">' + formatRsServer_(totalBank) + '</td>' +
            '<td class="num">' + formatRsServer_(totalAll) + '</td>' +
            '<td></td>' +
          '</tr>' +
        '</tbody>' +
      '</table>' +
      '</body></html>';

    const safeMonthPart = (selectedMonth === 'ALL' ? 'All_Months' : selectedMonth).replace(/[^a-zA-Z0-9_-]/g, '');
    const filename = 'Donation_Summary_' + (safeMonthPart || 'Report') + '.pdf';
    const pdfBlob = Utilities.newBlob(html, 'text/html', 'summary.html').getAs('application/pdf');
    pdfBlob.setName(filename);

    console.log('exportDonationViewPdf: Generated ' + filename + ' with ' + filtered.length + ' rows.');
    return {
      filename: filename,
      base64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    if (err && err.isValidationError) {
      console.warn('exportDonationViewPdf validation warning: ' + err.message);
    } else {
      console.error('exportDonationViewPdf failed: ' + (err && err.stack ? err.stack : err));
    }
    throw new Error(err && err.message ? err.message : 'Failed to generate PDF.');
  }
}

/**
 * Adds a new donation row to the Donations Entry sheet.
 * @param {Object} payload Donation fields from the web app form.
 * @returns {Object} Updated app data payload.
 */
function addDonation(payload) {
  let lock = null;
  try {
    const cfg = getConfig_();
    const clean = validatePayload_(payload, cfg.donorTypes);
    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    appendDonationRow_(ss, clean, cfg);
    SpreadsheetApp.flush();
    return buildAppData_(ss, cfg);
  } catch (err) {
    if (err && err.isValidationError) {
      console.warn('addDonation validation warning: ' + err.message);
    } else {
      console.error('addDonation failed: ' + (err && err.stack ? err.stack : err));
    }
    throw new Error(err && err.message ? err.message : 'Failed to add donation.');
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Updates an existing donation row in the Donations Entry sheet.
 * @param {Object} payload Donation fields including rowNumber and optional slNo verification.
 * @returns {Object} Updated app data payload.
 */
function updateDonation(payload) {
  let lock = null;
  try {
    const cfg = getConfig_();
    const rowNumber = Number(payload && payload.rowNumber);
    if (!Number.isInteger(rowNumber) || rowNumber < cfg.dataStartRow) {
      throw validationError_('Invalid row number for update.');
    }

    const clean = validatePayload_(payload, cfg.donorTypes);
    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sheet = ss.getSheetByName(cfg.sheetEntries);
    if (!sheet) {
      throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
    }

    if (rowNumber > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    if (payload && payload.slNo !== undefined && payload.slNo !== null && payload.slNo !== '') {
      const actualSlNo = Number(sheet.getRange(rowNumber, 2).getValue());
      if (actualSlNo !== Number(payload.slNo)) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    const dateObj = parseIsoDate_(clean.date);
    const rowValues = [
      dateObj,
      sanitizeCellText_(clean.donorName),
      clean.cash > 0 ? clean.cash : '',
      clean.bank > 0 ? clean.bank : '',
      '=E' + rowNumber + '+F' + rowNumber,
      sanitizeCellText_(clean.remarks),
      clean.donorType
    ];

    sheet.getRange(rowNumber, 3, 1, 7).setValues([rowValues]);
    sheet.getRange(rowNumber, 3).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    console.log('updateDonation: Updated donation at row ' + rowNumber + '.');
    return buildAppData_(ss, cfg);
  } catch (err) {
    if (err && err.isValidationError) {
      console.warn('updateDonation validation warning: ' + err.message);
    } else {
      console.error('updateDonation failed: ' + (err && err.stack ? err.stack : err));
    }
    throw new Error(err && err.message ? err.message : 'Failed to update donation.');
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Deletes a donation row and renumbers Sl No sequentially.
 * @param {number} rowNumber 1-based sheet row index to delete.
 * @param {number=} expectedSlNo Optional Sl No to guard against stale-row deletes.
 * @returns {Object} Updated app data payload.
 */
function deleteDonation(rowNumber, expectedSlNo) {
  let lock = null;
  try {
    const cfg = getConfig_();
    const targetRow = Number(rowNumber);
    if (!Number.isInteger(targetRow) || targetRow < cfg.dataStartRow) {
      throw validationError_('Invalid row number for deletion.');
    }

    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sheet = ss.getSheetByName(cfg.sheetEntries);
    if (!sheet) {
      throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
    }

    if (targetRow > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    if (expectedSlNo !== undefined && expectedSlNo !== null && expectedSlNo !== '') {
      const actualSlNo = Number(sheet.getRange(targetRow, 2).getValue());
      if (actualSlNo !== Number(expectedSlNo)) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    sheet.deleteRow(targetRow);
    renumberSlNo_(sheet, cfg.dataStartRow);
    SpreadsheetApp.flush();
    console.log('deleteDonation: Deleted donation at row ' + targetRow + '.');
    return buildAppData_(ss, cfg);
  } catch (err) {
    if (err && err.isValidationError) {
      console.warn('deleteDonation validation warning: ' + err.message);
    } else {
      console.error('deleteDonation failed: ' + (err && err.stack ? err.stack : err));
    }
    throw new Error(err && err.message ? err.message : 'Failed to delete donation.');
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Escapes XML special characters and removes invalid XML 1.0 control chars.
 * @private
 */
function escapeXml_(str) {
  return String(str || '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Formats a number in Rs. for server-side PDF rendering.
 * @private
 */
function formatRsServer_(num) {
  return 'Rs. ' + Number(num || 0).toLocaleString('en-IN');
}

/**
 * Formats a number with Indian locale grouping without currency prefix for PDF rows.
 * @private
 */
function formatNumberServer_(num) {
  return Number(num || 0).toLocaleString('en-IN');
}

/**
 * Appends a validated donation row to Donations Entry.
 * @private
 */
function appendDonationRow_(ss, clean, cfg) {
  const sheet = ss.getSheetByName(cfg.sheetEntries);
  if (!sheet) {
    throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
  }

  const state = getSheetAppendState_(sheet, cfg.dataStartRow);
  const nextRow = state.lastDataRow + 1;
  const nextSlNo = state.maxSlNo + 1;
  const dateObj = parseIsoDate_(clean.date);

  const rowValues = [
    nextSlNo,
    dateObj,
    sanitizeCellText_(clean.donorName),
    clean.cash > 0 ? clean.cash : '',
    clean.bank > 0 ? clean.bank : '',
    '=E' + nextRow + '+F' + nextRow,
    sanitizeCellText_(clean.remarks),
    clean.donorType
  ];

  sheet.getRange(nextRow, 2, 1, 8).setValues([rowValues]);
  sheet.getRange(nextRow, 3).setNumberFormat('yyyy-mm-dd');
  console.log('appendDonationRow_: Added donation Sl No ' + nextSlNo + ' at row ' + nextRow + '.');
}

/**
 * Validates whether a YYYY-MM-DD string represents a real calendar date.
 * @private
 */
function isValidIsoDate_(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return false;
  const parts = iso.split('-').map(Number);
  const y = parts[0];
  const m = parts[1];
  const d = parts[2];
  if (m < 1 || m > 12 || d < 1 || d > 31) return false;
  const dt = new Date(y, m - 1, d, 12, 0, 0);
  return dt.getFullYear() === y && (dt.getMonth() + 1) === m && dt.getDate() === d;
}

/**
 * Validates and normalizes incoming form payload.
 * @private
 */
function validatePayload_(payload, donorTypes) {
  if (!payload || typeof payload !== 'object') {
    throw validationError_('Invalid request payload.');
  }

  const date = String(payload.date || '').trim();
  if (!isValidIsoDate_(date)) {
    throw validationError_('Please enter a valid calendar date (YYYY-MM-DD).');
  }

  const donorName = String(payload.donorName || '').trim();
  if (!donorName) {
    throw validationError_('Donor name is required.');
  }
  if (donorName.length > MAX_DONOR_NAME_LEN) {
    throw validationError_('Donor name must be ' + MAX_DONOR_NAME_LEN + ' characters or fewer.');
  }

  const rawCash = payload.cash === '' || payload.cash === null || payload.cash === undefined ? 0 : Number(payload.cash);
  const rawBank = payload.bank === '' || payload.bank === null || payload.bank === undefined ? 0 : Number(payload.bank);
  if (!Number.isFinite(rawCash) || !Number.isFinite(rawBank) || rawCash < 0 || rawBank < 0) {
    throw validationError_('Cash and Bank/UPI amounts must be valid non-negative numbers.');
  }

  const cash = Math.round(rawCash * 100) / 100;
  const bank = Math.round(rawBank * 100) / 100;
  if (cash + bank <= 0) {
    throw validationError_('Enter a Cash or Bank/UPI amount greater than 0.');
  }

  const donorType = String(payload.donorType || '').trim();
  if (donorTypes.indexOf(donorType) === -1) {
    throw validationError_('Please select a valid Donor Type.');
  }

  const remarks = String(payload.remarks || '').trim();
  if (remarks.length > MAX_REMARKS_LEN) {
    throw validationError_('Remarks must be ' + MAX_REMARKS_LEN + ' characters or fewer.');
  }

  return {
    date: date,
    donorName: donorName,
    cash: cash,
    bank: bank,
    remarks: remarks,
    donorType: donorType
  };
}

/**
 * Builds summary KPIs, monthwise breakdown, and donor type breakdown.
 * @private
 */
function buildAnalyticsPayload_(entries, donorTypes) {
  let totalCash = 0;
  let totalBank = 0;
  const monthMap = {};
  const typeMap = {};

  donorTypes.forEach(function (t) {
    typeMap[t] = { type: t, count: 0, cash: 0, bank: 0, total: 0 };
  });

  entries.forEach(function (e) {
    totalCash += e.cash;
    totalBank += e.bank;

    const monthKey = e.date ? e.date.slice(0, 7) : 'Unknown';
    if (!monthMap[monthKey]) {
      monthMap[monthKey] = {
        monthKey: monthKey,
        monthLabel: formatMonthLabel_(monthKey),
        donors: 0,
        cash: 0,
        bank: 0,
        total: 0
      };
    }
    monthMap[monthKey].donors += 1;
    monthMap[monthKey].cash += e.cash;
    monthMap[monthKey].bank += e.bank;
    monthMap[monthKey].total += e.total;

    if (!typeMap[e.donorType]) {
      typeMap[e.donorType] = { type: e.donorType, count: 0, cash: 0, bank: 0, total: 0 };
    }
    typeMap[e.donorType].count += 1;
    typeMap[e.donorType].cash += e.cash;
    typeMap[e.donorType].bank += e.bank;
    typeMap[e.donorType].total += e.total;
  });

  const totalFunds = totalCash + totalBank;

  const monthly = Object.keys(monthMap)
    .sort()
    .map(function (key) {
      return monthMap[key];
    });

  let runningBalance = 0;
  monthly.forEach(function (m) {
    runningBalance += m.total;
    m.cumulative = runningBalance;
    m.share = totalFunds > 0 ? (m.total / totalFunds) * 100 : 0;
  });

  const byType = Object.keys(typeMap).map(function (key) {
    const item = typeMap[key];
    item.avg = item.count > 0 ? item.total / item.count : 0;
    item.share = totalFunds > 0 ? (item.total / totalFunds) * 100 : 0;
    return item;
  });

  return {
    entries: entries.slice().reverse(),
    donorTypes: donorTypes,
    summary: {
      totalFunds: totalFunds,
      totalCash: totalCash,
      totalBank: totalBank,
      totalCount: entries.length
    },
    monthly: monthly,
    byType: byType
  };
}

/**
 * Finds the last data row and highest Sl No in a single sheet read.
 * @private
 */
function getSheetAppendState_(sheet, dataStartRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) {
    return { lastDataRow: dataStartRow - 1, maxSlNo: 0 };
  }

  const vals = sheet.getRange(dataStartRow, 2, lastRow - dataStartRow + 1, 5).getValues();
  let lastDataRow = dataStartRow - 1;
  let maxSlNo = 0;

  for (let i = 0; i < vals.length; i++) {
    const slCell = vals[i][0];
    const dateCell = vals[i][1];
    const nameCell = vals[i][2];
    const cashCell = vals[i][3];
    const bankCell = vals[i][4];

    if (slCell !== '' || dateCell !== '' || nameCell !== '' || cashCell !== '' || bankCell !== '') {
      lastDataRow = dataStartRow + i;
      const n = Number(slCell);
      if (!isNaN(n) && n > maxSlNo) {
        maxSlNo = n;
      }
    }
  }

  return { lastDataRow: lastDataRow, maxSlNo: maxSlNo };
}

/**
 * Renumbers Sl No sequentially starting at 1 for non-empty data rows.
 * @private
 */
function renumberSlNo_(sheet, dataStartRow) {
  const state = getSheetAppendState_(sheet, dataStartRow);
  if (state.lastDataRow < dataStartRow) return;
  const count = state.lastDataRow - dataStartRow + 1;
  const vals = sheet.getRange(dataStartRow, 2, count, 5).getValues();
  const seq = [];
  let nextNum = 1;

  for (let i = 0; i < count; i++) {
    const hasData = vals[i][1] !== '' || vals[i][2] !== '' || vals[i][3] !== '' || vals[i][4] !== '';
    if (hasData) {
      seq.push([nextNum]);
      nextNum += 1;
    } else {
      seq.push(['']);
    }
  }
  sheet.getRange(dataStartRow, 2, count, 1).setValues(seq);
}

/**
 * Parses numeric amount safely.
 * @private
 */
function parseAmount_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val) return 0;
  const num = Number(String(val).replace(/[^0-9.-]/g, ''));
  return isNaN(num) ? 0 : num;
}

/**
 * Formats Date or string as YYYY-MM-DD.
 * @private
 */
function formatDateIso_(rawDate, tz) {
  if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
    return Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd');
  }
  const str = String(rawDate || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  return '';
}

/**
 * Parses YYYY-MM-DD into a local Date object at noon to avoid DST shifts.
 * @private
 */
function parseIsoDate_(iso) {
  const parts = iso.split('-').map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
}

/**
 * Formats YYYY-MM into 'Month YYYY' label.
 * @private
 */
function formatMonthLabel_(monthKey) {
  if (!/^\d{4}-\d{2}$/.test(monthKey)) return monthKey;
  const parts = monthKey.split('-').map(Number);
  const months = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  return months[parts[1] - 1] + ' ' + parts[0];
}
