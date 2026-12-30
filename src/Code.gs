/**
 * Donation & Monthwise Balance Tracker — Google Apps Script Backend
 * Production-hardened with Script Properties config, LockService concurrency,
 * optimistic Sl No guards, formula-injection sanitization, structured Cloud logging,
 * and compact A4 PDF statement export.
 */

const MAX_DONOR_NAME_LEN = 200;
const MAX_REMARKS_LEN = 500;
const LOCK_TIMEOUT_MS = 15000;
const ADMIN_TEAM_NAME = 'Jai Jagannath Admin Team';
const MAX_CLIENT_LOG_LEN = 400;
const DEFAULT_DEMO_URL = 'https://asish312.github.io/Donation-Monthwise-Balance-Tracker-project/';

function parseAllowedUsers_(raw) {
  const text = String(raw === null || raw === undefined ? '' : raw).trim();
  if (!text) return { valid: true, restricted: false, users: [] };
  const entries = text
    .split(',')
    .map(function (email) { return email.trim().toLowerCase(); })
    .filter(Boolean);
  const valid =
    entries.length > 0 &&
    entries.every(function (email) { return /^[^\s@,;*]+@[^\s@,;*]+\.[^\s@,;*]+$/.test(email); });
  return {
    valid: valid,
    restricted: true,
    users: valid ? entries.filter(function (email, i) { return entries.indexOf(email) === i; }) : []
  };
}

function getDemoRedirectUrl_(props) {
  const candidate = String((props && props.UNAUTH_REDIRECT_URL) || '').trim();
  return /^https:\/\/[^\s"'<>`]+$/i.test(candidate) ? candidate : DEFAULT_DEMO_URL;
}

/**
 * Optional email allowlist check driven solely by Script Property ALLOWED_USERS.
 * Blank/unset ALLOWED_USERS keeps the existing deployment access behavior.
 * @param {Object<string, string>} props Script Properties map.
 * @param {string} activeEmail Active signed-in Google email.
 * @private
 */
function assertAllowedUser_(props, activeEmail) {
  const policy = parseAllowedUsers_(props && props.ALLOWED_USERS);
  if (!policy.valid) {
    const err = validationError_('Access list is misconfigured. Please contact the ' + ADMIN_TEAM_NAME + '.');
    err.isAccessDenied = true;
    err.accessCode = 'BT-AUTH-01';
    throw err;
  }
  if (!policy.restricted) return;
  const normalized = String(activeEmail || '').trim().toLowerCase();
  if (!normalized) {
    const err = validationError_('Please sign in with your authorized Google account to open this tracker.');
    err.isAccessDenied = true;
    err.accessCode = 'BT-AUTH-02';
    throw err;
  }
  if (policy.users.indexOf(normalized) === -1) {
    const err = validationError_('This Google account is not on the authorized members list.');
    err.isAccessDenied = true;
    err.accessCode = 'BT-AUTH-03';
    throw err;
  }
}

function buildAccessDeniedHtml_(props, err) {
  const demoUrl = escapeXml_(getDemoRedirectUrl_(props));
  const code = escapeXml_((err && err.accessCode) || 'BT-AUTH-03');
  const message = escapeXml_((err && err.message) || 'This tracker is only for authorized members.');
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Donation &amp; Balance Tracker</title></head>' +
    '<body style="margin:0;min-height:100vh;padding:24px;display:flex;align-items:center;justify-content:center;background:#090e1a;color:#f8fafc;font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Arial,sans-serif;">' +
    '<main style="max-width:480px;width:100%;background:#111827;border:1.5px solid #334155;border-radius:18px;padding:30px;text-align:center;">' +
    '<h1 style="margin:0 0 12px;font-size:24px;color:#fcd34d;">Members Only Tracker</h1>' +
    '<p style="margin:0 0 20px;font-size:17px;line-height:1.55;color:#e2e8f0;">' + message + '</p>' +
    '<a href="' + demoUrl + '" target="_top" rel="noopener noreferrer" style="display:inline-block;padding:14px 24px;border-radius:12px;background:#4338ca;color:#ffffff;font-size:17px;font-weight:700;text-decoration:none;">Open Public Demo</a>' +
    '<p style="margin:18px 0 0;font-size:13px;color:#94a3b8;">Need access? Contact the ' + escapeXml_(ADMIN_TEAM_NAME) + ' (Ref: ' + code + ').</p>' +
    '</main></body></html>'
  ).setTitle('Donation & Balance Tracker').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function makeErrorRef_() {
  return 'ERR-' + Math.floor(1000 + Math.random() * 9000) + '-' + Date.now().toString(36).slice(-4).toUpperCase();
}

function readScriptProperties_() {
  return PropertiesService.getScriptProperties().getProperties() || {};
}

/**
 * Silently reads the signed-in Google account email for logging & greeting.
 * Never throws or blocks access if Google omits the email or scope is pending.
 * @returns {string}
 * @private
 */
function safeGetActiveEmail_() {
  try {
    const userObj = Session.getActiveUser();
    return userObj && typeof userObj.getEmail === 'function'
      ? String(userObj.getEmail() || '').trim().toLowerCase()
      : '';
  } catch (ignore) {
    return '';
  }
}

function logEvent_(level, action, message, meta) {
  try {
    const lvl = String(level || 'INFO').toUpperCase();
    const info = meta || {};
    const parts = [
      '[' + lvl + ']',
      '[' + String(action || 'APP') + ']',
      info.ref ? ('ref=' + info.ref) : '',
      info.userEmail ? ('user=' + info.userEmail) : '',
      String(message || '')
    ].filter(Boolean);
    const line = parts.join(' | ');
    if (lvl === 'ERROR') console.error(line);
    else if (lvl === 'WARN') console.warn(line);
    else console.log(line);
    if (info.props && info.props.AUDIT_LOG_SHEET && info.props.SPREADSHEET_ID) {
      appendAuditLogRow_(info.props, lvl, action, info.userEmail || '', info.ref || '', message);
    }
  } catch (ignore) {}
}

function appendAuditLogRow_(props, level, action, userEmail, ref, message) {
  try {
    const logSheetName = String(props.AUDIT_LOG_SHEET || '').trim();
    const entriesSheetName = String(props.SHEET_ENTRIES || '').trim();
    const ssId = String(props.SPREADSHEET_ID || '').trim();
    if (!logSheetName || !ssId || (entriesSheetName && logSheetName === entriesSheetName)) return;
    const ss = SpreadsheetApp.openById(ssId);
    let sheet = ss.getSheetByName(logSheetName);
    if (!sheet) {
      sheet = ss.insertSheet(logSheetName);
      sheet.appendRow(['Timestamp', 'Level', 'Action', 'User', 'Ref', 'Message']);
    }
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const ts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([ts, level, action, userEmail || '(not provided)', ref || '', sanitizeCellText_(String(message || '').slice(0, 500))]);
  } catch (ignore) {}
}

function handleServerError_(action, err, fallbackMsg, userEmail, props) {
  if (err && err.isValidationError) {
    logEvent_('WARN', action + '_VALIDATION', err.message, { userEmail: userEmail || '', props: props });
    throw new Error(err.message);
  }
  const ref = makeErrorRef_();
  const detail = err && err.stack ? err.stack : String(err || '');
  logEvent_('ERROR', action + '_FAILED', detail, { ref: ref, userEmail: userEmail || '', props: props });
  const rawMsg = err && err.message ? String(err.message) : fallbackMsg;
  throw new Error(rawMsg + ' (Ref: ' + ref + '). If this persists, contact the ' + ADMIN_TEAM_NAME + ' with this reference.');
}

function logClientEvent(level, context, message) {
  try {
    const safeLvl = (level === 'ERROR' || level === 'WARN') ? level : 'INFO';
    const safeCtx = String(context || 'CLIENT').replace(/[^A-Za-z0-9_.-]/g, '').slice(0, 40) || 'CLIENT';
    const safeMsg = String(message || '').replace(/[\r\n]+/g, ' ').slice(0, MAX_CLIENT_LOG_LEN);
    logEvent_(safeLvl, 'CLIENT_' + safeCtx, safeMsg, { userEmail: safeGetActiveEmail_() || '(not provided)' });
  } catch (ignore) {}
}

function authorizeApp() {
  const props = readScriptProperties_();
  const cfg = getConfig_(props);
  const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
  const email = safeGetActiveEmail_();
  logEvent_('INFO', 'AUTHORIZE_APP', 'OK | sheet=' + ss.getName(), { userEmail: email || '(not provided)', props: props });
}

/**
 * Reads all application configuration from Project Settings (Script Properties).
 * @param {Object<string, string>=} preloadedProps Optional preloaded Script Properties map.
 * @returns {Object} Validated configuration object.
 * @private
 */
function getConfig_(preloadedProps) {
  const props = preloadedProps || readScriptProperties_();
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
 * Serves the responsive Donation & Balance Tracker web app after verifying email allowlist access.
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  let props = null;
  try {
    props = readScriptProperties_();
    const email = safeGetActiveEmail_();
    assertAllowedUser_(props, email);
    logEvent_('INFO', 'DO_GET', 'Serving Donation & Balance Tracker web app', { userEmail: email || '(not provided)', props: props });
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Donation & Balance Tracker')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    if (err && err.isAccessDenied) {
      logEvent_('WARN', 'DO_GET_DENIED', err.accessCode || 'DENIED', { props: props });
      return buildAccessDeniedHtml_(props, err);
    }
    const ref = makeErrorRef_();
    logEvent_('ERROR', 'DO_GET_FAILED', err && err.stack ? err.stack : String(err || ''), { ref: ref });
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><body style="font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Arial,sans-serif;padding:24px;background:#090e1a;color:#f8fafc;">' +
      '<div style="max-width:500px;margin:40px auto;background:#111827;border:1.5px solid #f87171;border-radius:16px;padding:24px;text-align:center;">' +
      '<h2 style="margin:0 0 10px;">Unable to load Donation &amp; Balance Tracker</h2>' +
      '<p style="color:#e2e8f0;line-height:1.5;">A temporary error occurred while opening the tracker. Please try again shortly or contact the ' + escapeXml_(ADMIN_TEAM_NAME) + '.</p>' +
      '<p style="font-size:13px;color:#fcd34d;background:#0f172a;border:1px solid #334155;border-radius:8px;padding:8px 12px;">Error Reference: <strong>' + escapeXml_(ref) + '</strong></p>' +
      '<button type="button" onclick="window.location.reload()" style="margin-top:10px;padding:10px 18px;border:none;border-radius:10px;background:#4338ca;color:#fff;font-weight:700;cursor:pointer;">Try Again</button>' +
      '</div></body></html>'
    ).setTitle('Application Error').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
}

/**
 * Returns true if a cell formula is a spilling/array formula (including Google Sheets
 * ARRAYFORMULA, row-1 array literals, or multi-row/open-ended range formulas).
 * Per-row formulas like =SUM(E2:F2) or =E2+F2 return false.
 * @param {string} formula Cell formula string.
 * @returns {boolean}
 * @private
 */
function isSpillingFormula_(formula) {
  const f = String(formula || '').trim();
  if (!f || f.charAt(0) !== '=') return false;
  if (/\b(ARRAYFORMULA|BYROW|MAP|SCAN|MAKEARRAY|SEQUENCE|FILTER|QUERY)\s*\(/i.test(f)) return true;
  if (/^=\s*\{/.test(f)) return true;

  const rangeMatches = f.match(/[A-Z]+\d+\s*:\s*[A-Z]+\d*/gi) || [];
  for (let i = 0; i < rangeMatches.length; i++) {
    const parts = rangeMatches[i].match(/[A-Z]+(\d+)\s*:\s*[A-Z]+(\d*)/i);
    if (!parts) continue;
    const startRow = Number(parts[1]);
    const endRowStr = parts[2];
    if (!endRowStr || Number(endRowStr) !== startRow) {
      return true;
    }
  }
  return false;
}

/**
 * Extracts the smallest finite end row cap (if any) from an array formula like C2:C187.
 * Returns null if the formula uses open-ended ranges like C2:C.
 * @param {string} formula Cell formula string.
 * @returns {number|null}
 * @private
 */
function extractFormulaRowCap_(formula) {
  const f = String(formula || '').trim();
  const rangeMatches = f.match(/[A-Z]+\d+\s*:\s*[A-Z]+\d*/gi) || [];
  let minCap = null;
  for (let i = 0; i < rangeMatches.length; i++) {
    const parts = rangeMatches[i].match(/[A-Z]+(\d+)\s*:\s*[A-Z]+(\d*)/i);
    if (!parts) continue;
    const endRowStr = parts[2];
    if (!endRowStr) return null; // open-ended range present
    const endRow = Number(endRowStr);
    if (Number.isInteger(endRow) && endRow > Number(parts[1])) {
      if (minCap === null || endRow < minCap) minCap = endRow;
    }
  }
  return minCap;
}

/**
 * Detects whether Sl No (col B) and Total Donated (col G) are driven by array/spilling
 * formulas in the header row or dataStartRow, so writes never collide with them.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @returns {Object}
 * @private
 */
function detectSheetFormulaModes_(sheet, dataStartRow) {
  const headerRow = dataStartRow - 1;
  const slHeaderFormula = headerRow >= 1 ? String(sheet.getRange(headerRow, 2).getFormula() || '') : '';
  const slDataFormula = String(sheet.getRange(dataStartRow, 2).getFormula() || '');
  const totalHeaderFormula = headerRow >= 1 ? String(sheet.getRange(headerRow, 7).getFormula() || '') : '';
  const totalDataFormula = String(sheet.getRange(dataStartRow, 7).getFormula() || '');

  const slInHeader = isSpillingFormula_(slHeaderFormula);
  const slInDataStart = isSpillingFormula_(slDataFormula);
  const totalInHeader = isSpillingFormula_(totalHeaderFormula);
  const totalInDataStart = isSpillingFormula_(totalDataFormula);

  const slFormula = slInHeader ? slHeaderFormula : (slInDataStart ? slDataFormula : '');
  const totalFormula = totalInHeader ? totalHeaderFormula : (totalInDataStart ? totalDataFormula : '');

  return {
    slNoIsArrayFormula: slInHeader || slInDataStart,
    slNoIsArrayFormulaInHeader: slInHeader,
    slNoHeaderFormula: slHeaderFormula,
    slNoIsArrayFormulaInDataStart: !slInHeader && slInDataStart,
    slNoRow2Formula: slDataFormula,
    slNoFormulaRowCap: slFormula ? extractFormulaRowCap_(slFormula) : null,
    totalIsArrayFormula: totalInHeader || totalInDataStart,
    totalIsArrayFormulaInHeader: totalInHeader,
    totalHeaderFormula: totalHeaderFormula,
    totalIsArrayFormulaInDataStart: !totalInHeader && totalInDataStart,
    totalRow2Formula: totalDataFormula,
    totalFormulaRowCap: totalFormula ? extractFormulaRowCap_(totalFormula) : null
  };
}

/**
 * Returns true if a sheet row appears to be a summary TOTAL / GRAND TOTAL row.
 * @param {*} slCell Column B value
 * @param {*} donorCell Column D value
 * @returns {boolean}
 * @private
 */
function isTotalSummaryRow_(slCell, donorCell) {
  const slStr = String(slCell || '').trim();
  const donorStr = String(donorCell || '').trim();
  const pattern = /^(grand\s+)?total\b/i;
  return pattern.test(slStr) || pattern.test(donorStr);
}

/**
 * Returns true if a cell display string is a spreadsheet formula error.
 * @param {*} val Display value
 * @returns {boolean}
 * @private
 */
function isSheetFormulaError_(val) {
  return /^#(REF!|VALUE!|NAME\?|DIV\/0!|N\/A|ERROR!|NUM!)$/i.test(String(val || '').trim());
}

/**
 * Validates that Donations Entry headers match the expected B:I column layout before
 * performing any write/update/delete, preventing shifted-column data corruption.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @private
 */
function validateEntrySheetHeaders_(sheet, dataStartRow) {
  const headerRow = dataStartRow - 1;
  if (headerRow < 1) {
    throw new Error('Script Property DATA_START_ROW must be >= 2 so the header row is protected.');
  }
  const range = sheet.getRange(headerRow, 2, 1, 8);
  const headers = (typeof range.getDisplayValues === 'function' ? range.getDisplayValues() : range.getValues())[0];
  const expected = [
    { col: 'B', label: 'Sl No', pattern: /sl|sr|s\.?\s*no|serial|#/i },
    { col: 'C', label: 'Date', pattern: /date/i },
    { col: 'D', label: 'Donor Name', pattern: /donor|name/i },
    { col: 'E', label: 'Cash Donated', pattern: /cash/i },
    { col: 'F', label: 'Bank / UPI', pattern: /bank|upi|online|digital|net|phonepe|cheque/i },
    { col: 'G', label: 'Total Donated', pattern: /total|amount/i },
    { col: 'H', label: 'Remarks', pattern: /remark|note|purpose|desc/i },
    { col: 'I', label: 'Donor Type', pattern: /type|category/i }
  ];

  const mismatches = [];
  for (let i = 0; i < expected.length; i++) {
    const text = String(headers[i] || '').trim();
    if (!expected[i].pattern.test(text)) {
      mismatches.push(expected[i].col + ' ("' + (text || 'blank') + '", expected ' + expected[i].label + ')');
    }
  }

  if (mismatches.length > 0) {
    throw validationError_(
      'Sheet column layout mismatch on row ' + headerRow + ': ' + mismatches.join(', ') +
      '. Check SHEET_ENTRIES and DATA_START_ROW in Script Properties.'
    );
  }
}

/**
 * Checks B2/G2 formula health and logs actionable warnings if errors or near-capacity caps exist.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @param {Object} modes
 * @param {number} lastDataRow
 * @param {Object=} props
 * @private
 */
function checkSheetFormulaHealth_(sheet, dataStartRow, modes, lastDataRow, props) {
  const warnings = [];
  const headerRow = dataStartRow - 1;
  const readDisp = function (r, c) {
    const cell = sheet.getRange(r, c);
    return String(typeof cell.getDisplayValue === 'function' ? cell.getDisplayValue() : cell.getValue());
  };

  if (headerRow >= 1) {
    const slHeadDisp = readDisp(headerRow, 2);
    const totalHeadDisp = readDisp(headerRow, 7);
    if (isSheetFormulaError_(slHeadDisp)) {
      warnings.push('Column B (Sl No) header B' + headerRow + ' shows ' + slHeadDisp + ' — check the array formula.');
    }
    if (isSheetFormulaError_(totalHeadDisp)) {
      warnings.push('Column G (Total Donated) header G' + headerRow + ' shows ' + totalHeadDisp + ' — check the array formula.');
    }
  }

  const slDisp = readDisp(dataStartRow, 2);
  const totalDisp = readDisp(dataStartRow, 7);

  if (isSheetFormulaError_(slDisp)) {
    warnings.push('Column B (Sl No) cell B' + dataStartRow + ' shows ' + slDisp + ' — clear any hardcoded values in the array spill range.');
  }
  if (isSheetFormulaError_(totalDisp)) {
    warnings.push('Column G (Total Donated) cell G' + dataStartRow + ' shows ' + totalDisp + ' — clear any hardcoded values/formulas in the array spill range.');
  }
  if (modes.slNoFormulaRowCap !== null && lastDataRow >= modes.slNoFormulaRowCap - 25) {
    warnings.push('Column B array formula ends at row ' + modes.slNoFormulaRowCap + ' (currently at row ' + lastDataRow + '). Extend to open-ended range C2:C / D2:D.');
  }
  if (modes.totalFormulaRowCap !== null && lastDataRow >= modes.totalFormulaRowCap - 25) {
    warnings.push('Column G array formula ends at row ' + modes.totalFormulaRowCap + ' (currently at row ' + lastDataRow + '). Extend to open-ended range E2:E / F2:F.');
  }

  if (warnings.length > 0) {
    logEvent_('WARN', 'FORMULA_HEALTH', warnings.join(' | '), { props: props });
  }
  return warnings;
}

/**
 * Resolves the date number format from the previous data row so new entries match
 * the sheet's existing visual style (e.g., dd-mmm-yyyy or yyyy-mm-dd).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @param {number} refRow
 * @returns {string}
 * @private
 */
function getDateNumberFormat_(sheet, dataStartRow, refRow) {
  if (refRow >= dataStartRow) {
    const cell = sheet.getRange(refRow, 3);
    if (typeof cell.getNumberFormat === 'function') {
      const fmt = String(cell.getNumberFormat() || '').trim();
      if (fmt && fmt !== 'General' && fmt !== '@') return fmt;
    }
  }
  return 'yyyy-mm-dd';
}

/**
 * Safely checks whether a cell value represents a real positive numeric Sl No.
 * @param {*} raw
 * @returns {number|null}
 * @private
 */
function parseRealSlNo_(raw) {
  if (raw === '' || raw === null || raw === undefined) return null;
  const n = Number(raw);
  if (!Number.isFinite(n) || n <= 0) return null;
  return n;
}

/**
 * Reads all donation entries from the Donations Entry sheet using an open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @param {Object=} props Optional Script Properties for health logging.
 * @returns {{entries: Array<Object>, tz: string, formulaWarnings: Array<string>}}
 * @private
 */
function readDonationEntries_(ss, cfg, props) {
  const sheet = ss.getSheetByName(cfg.sheetEntries);
  if (!sheet) {
    throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
  }

  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const lastRow = sheet.getLastRow();
  const entries = [];
  const defaultDonorType = cfg.donorTypes[0];
  let lastDataRow = cfg.dataStartRow - 1;

  if (lastRow >= cfg.dataStartRow) {
    const numRows = lastRow - cfg.dataStartRow + 1;
    const values = sheet.getRange(cfg.dataStartRow, 2, numRows, 8).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rawSlNo = row[0];
      const rawDate = row[1];
      const donorName = String(row[2] || '').trim();
      const cash = parseAmount_(row[3]);
      const bank = parseAmount_(row[4]);
      const remarks = String(row[6] || '').trim();
      const donorType = String(row[7] || defaultDonorType).trim() || defaultDonorType;

      // Stop before / skip summary TOTAL rows
      if (isTotalSummaryRow_(rawSlNo, donorName)) {
        break;
      }

      // Skip blank formatted rows (ignore formula error placeholders when C:F are empty)
      const hasCoreData = Boolean(rawDate || donorName || cash !== 0 || bank !== 0);
      const slNoNum = parseRealSlNo_(rawSlNo);
      if (!hasCoreData && slNoNum === null) {
        continue;
      }

      const rowNumber = cfg.dataStartRow + i;
      lastDataRow = rowNumber;
      const dateStr = formatDateIso_(rawDate, tz);
      if (!dateStr) {
        console.warn('readDonationEntries_: Row ' + rowNumber + ' has an unrecognized or empty date.');
      }

      entries.push({
        rowNumber: rowNumber,
        slNo: slNoNum !== null ? slNoNum : (entries.length + 1),
        hasRealSlNo: slNoNum !== null,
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

  let formulaWarnings = [];
  try {
    const modes = detectSheetFormulaModes_(sheet, cfg.dataStartRow);
    formulaWarnings = checkSheetFormulaHealth_(sheet, cfg.dataStartRow, modes, lastDataRow, props);
  } catch (ignore) {}

  return { entries: entries, tz: tz, formulaWarnings: formulaWarnings };
}

/**
 * Builds the full app payload from an already-open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @returns {Object} Structured entries, KPIs, and analytics.
 * @private
 */
function buildAppData_(ss, cfg, props) {
  const result = readDonationEntries_(ss, cfg, props);
  const payload = buildAnalyticsPayload_(result.entries, cfg.donorTypes);
  payload.formulaWarnings = result.formulaWarnings || [];
  console.log('buildAppData_: Loaded ' + result.entries.length + ' entries.');
  return payload;
}

/**
 * Fetches all donation entries and computed views/analytics for an authorized user.
 * @returns {Object} Structured entries, summary KPIs, monthly breakdown, donor-type breakdown, and currentUser.
 */
function getAppData() {
  let props = null;
  let userEmail = '';
  try {
    props = readScriptProperties_();
    userEmail = safeGetActiveEmail_();
    assertAllowedUser_(props, userEmail);
    const cfg = getConfig_(props);
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const payload = buildAppData_(ss, cfg, props);
    payload.currentUser = userEmail;
    logEvent_('INFO', 'GET_APP_DATA', 'Loaded ' + payload.summary.totalCount + ' entries', { userEmail: userEmail || '(not provided)', props: props });
    return payload;
  } catch (err) {
    handleServerError_('GET_APP_DATA', err, 'Failed to load tracker data.', userEmail, props);
  }
}

/**
 * Checks whether an ISO date (YYYY-MM-DD) falls inside a period scope:
 * 'ALL', 'YYYY-MM' (month), 'YYYY' (calendar year), or 'FY-YYYY' (Apr YYYY to Mar YYYY+1).
 * @param {string} dateIso
 * @param {string} scope
 * @returns {boolean}
 * @private
 */
function matchesPeriodScope_(dateIso, scope) {
  const s = String(scope || 'ALL').trim();
  if (!s || s === 'ALL') return true;
  if (!dateIso || !/^\d{4}-\d{2}-\d{2}$/.test(dateIso)) return false;
  if (/^\d{4}-\d{2}$/.test(s)) {
    return dateIso.slice(0, 7) === s;
  }
  if (/^\d{4}$/.test(s)) {
    return dateIso.slice(0, 4) === s;
  }
  const fyMatch = /^FY-(\d{4})$/.exec(s);
  if (fyMatch) {
    const startYear = Number(fyMatch[1]);
    const startIso = startYear + '-04-01';
    const endIso = (startYear + 1) + '-03-31';
    return dateIso >= startIso && dateIso <= endIso;
  }
  return false;
}

/**
 * Formats a year or financial-year scope key into a readable label.
 * @param {string} yearKey 'ALL', 'YYYY', or 'FY-YYYY'
 * @returns {string}
 * @private
 */
function formatYearScopeLabel_(yearKey) {
  const k = String(yearKey || 'ALL').trim();
  if (!k || k === 'ALL') return 'All Years';
  const fyMatch = /^FY-(\d{4})$/.exec(k);
  if (fyMatch) {
    const sy = Number(fyMatch[1]);
    return 'FY ' + sy + '–' + String(sy + 1).slice(-2) + ' (Apr–Mar)';
  }
  if (/^\d{4}$/.test(k)) {
    return 'Year ' + k;
  }
  return k;
}

/**
 * Generates a formatted PDF monthly, daily, or yearly/FY summary statement for the selected Donation View filter.
 * @param {string} monthKey 'ALL' or 'YYYY-MM'
 * @param {string} donorType 'ALL' or specific donor type
 * @param {string=} dateFilter Optional 'ALL' or 'YYYY-MM-DD' for daily statements
 * @param {string=} yearFilter Optional 'ALL', 'YYYY', or 'FY-YYYY' for yearly / financial-year statements
 * @returns {{filename: string, base64: string}} Base64-encoded PDF file payload
 */
function exportDonationViewPdf(monthKey, donorType, dateFilter, yearFilter) {
  let props = null;
  let userEmail = '';
  try {
    props = readScriptProperties_();
    userEmail = safeGetActiveEmail_();
    assertAllowedUser_(props, userEmail);
    const selectedMonth = String(monthKey || 'ALL').trim();
    const selectedType = String(donorType || 'ALL').trim();
    const selectedDate = String(dateFilter || '').trim();
    const selectedYear = String(yearFilter || '').trim();
    const hasDateFilter = Boolean(selectedDate && selectedDate !== 'ALL');
    const hasYearFilter = Boolean(selectedYear && selectedYear !== 'ALL' && !hasDateFilter);

    if (hasDateFilter && !isValidIsoDate_(selectedDate)) {
      throw validationError_('Please select a valid date (YYYY-MM-DD) for PDF export.');
    }
    if (hasYearFilter && !/^(\d{4}|FY-\d{4})$/.test(selectedYear)) {
      throw validationError_('Please select a valid year or financial year for PDF export.');
    }

    const cfg = getConfig_(props);
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const result = readDonationEntries_(ss, cfg);

    if (!hasDateFilter && !hasYearFilter && selectedMonth !== 'ALL' && !/^\d{4}-\d{2}$/.test(selectedMonth)) {
      throw validationError_('Please select a valid month (YYYY-MM) for PDF export.');
    }

    const filtered = result.entries.filter(function (e) {
      if (hasDateFilter) {
        if (e.date !== selectedDate) return false;
      } else if (hasYearFilter) {
        if (!matchesPeriodScope_(e.date, selectedYear)) return false;
      } else if (selectedMonth !== 'ALL' && (!e.date || e.date.slice(0, 7) !== selectedMonth)) {
        return false;
      }
      if (selectedType !== 'ALL' && e.donorType !== selectedType) {
        return false;
      }
      return true;
    }).sort(function (a, b) {
      const da = a.date || '';
      const db = b.date || '';
      if (da !== db) return da < db ? -1 : 1;
      return (a.slNo || 0) - (b.slNo || 0);
    });

    if (filtered.length === 0) {
      throw validationError_('No donations match the selected date/month and donor type.');
    }

    let totalCash = 0;
    let totalBank = 0;
    let totalAll = 0;
    const typeTotalsMap = {};

    const tableRowsHtml = filtered.map(function (e, idx) {
      totalCash += e.cash;
      totalBank += e.bank;
      totalAll += e.total;
      const tKey = e.donorType || 'Other';
      if (!typeTotalsMap[tKey]) {
        typeTotalsMap[tKey] = { type: tKey, count: 0, cash: 0, bank: 0, total: 0 };
      }
      typeTotalsMap[tKey].count += 1;
      typeTotalsMap[tKey].cash += e.cash;
      typeTotalsMap[tKey].bank += e.bank;
      typeTotalsMap[tKey].total += e.total;

      const rowBg = idx % 2 === 1 ? 'background:#f8fafc;' : '';
      const cashCell = e.cash > 0 ? formatNumberServer_(e.cash) : '&mdash;';
      const bankCell = e.bank > 0 ? formatNumberServer_(e.bank) : '&mdash;';
      const remarksText = e.remarks ? escapeXml_(e.remarks) : '&mdash;';
      return '<tr style="' + rowBg + '">' +
        '<td class="center muted">' + (idx + 1) + '</td>' +
        '<td class="nowrap">' + escapeXml_(e.date || '&mdash;') + '</td>' +
        '<td>' + escapeXml_(e.donorName) + '</td>' +
        '<td>' + escapeXml_(tKey) + '</td>' +
        '<td class="num nowrap">' + cashCell + '</td>' +
        '<td class="num nowrap">' + bankCell + '</td>' +
        '<td class="num bold nowrap">' + formatNumberServer_(e.total) + '</td>' +
        '<td class="small">' + remarksText + '</td>' +
      '</tr>';
    }).join('');

    const avgGift = filtered.length > 0 ? Math.round(totalAll / filtered.length) : 0;
    const cashPct = totalAll > 0 ? ((totalCash / totalAll) * 100).toFixed(1) : '0.0';
    const bankPct = totalAll > 0 ? ((totalBank / totalAll) * 100).toFixed(1) : '0.0';

    let typeSummaryHtml = '';
    const typeKeys = Object.keys(typeTotalsMap).sort(function (a, b) {
      return typeTotalsMap[b].total - typeTotalsMap[a].total;
    });
    if (selectedType === 'ALL' && typeKeys.length > 1) {
      const tRows = typeKeys.map(function (k) {
        const t = typeTotalsMap[k];
        const share = totalAll > 0 ? ((t.total / totalAll) * 100).toFixed(1) : '0.0';
        return '<tr>' +
          '<td>' + escapeXml_(t.type) + '</td>' +
          '<td class="num">' + t.count + '</td>' +
          '<td class="num nowrap">' + (t.cash > 0 ? formatNumberServer_(t.cash) : '&mdash;') + '</td>' +
          '<td class="num nowrap">' + (t.bank > 0 ? formatNumberServer_(t.bank) : '&mdash;') + '</td>' +
          '<td class="num bold nowrap">' + formatRsServer_(t.total) + '</td>' +
          '<td class="num">' + share + '%</td>' +
        '</tr>';
      }).join('');
      typeSummaryHtml =
        '<div class="section-label">Summary by Donor Type</div>' +
        '<table class="summary-table">' +
          '<thead><tr>' +
            '<th style="width:32%;">Donor Type</th>' +
            '<th class="num" style="width:10%;">Count</th>' +
            '<th class="num" style="width:14%;">Cash</th>' +
            '<th class="num" style="width:16%;">Bank / UPI</th>' +
            '<th class="num" style="width:18%;">Total</th>' +
            '<th class="num" style="width:10%;">Share</th>' +
          '</tr></thead>' +
          '<tbody>' + tRows + '</tbody>' +
        '</table>';
    }

    const reportHeading = hasDateFilter
      ? 'Daily Donation Statement'
      : (hasYearFilter
          ? (/^FY-/.test(selectedYear) ? 'Financial Year Donation Statement' : 'Yearly Donation Statement')
          : 'Monthly Donation Statement');
    const monthLabel = hasDateFilter
      ? selectedDate
      : (hasYearFilter
          ? formatYearScopeLabel_(selectedYear)
          : (selectedMonth === 'ALL' ? 'All Months' : formatMonthLabel_(selectedMonth)));
    const typeLabel = selectedType === 'ALL' ? 'All Donor Types' : selectedType;
    const generatedDate = Utilities.formatDate(new Date(), result.tz, 'yyyy-MM-dd');

    const html =
      '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
      '@page { size: A4 portrait; margin: 10mm 10mm 11mm 10mm; }' +
      'body { font-family: Arial, Helvetica, sans-serif; color: #0f172a; margin: 0; padding: 0; font-size: 8.5px; line-height: 1.28; }' +
      '.header { border-bottom: 1.8px solid #1e293b; padding-bottom: 5px; margin-bottom: 8px; }' +
      '.header-tbl { width: 100%; border-collapse: collapse; }' +
      '.header-tbl td { border: none; padding: 0; vertical-align: bottom; }' +
      '.header h1 { font-size: 13.5px; margin: 0 0 2px 0; color: #0f172a; letter-spacing: 0.01em; }' +
      '.meta { font-size: 8.2px; color: #475569; margin: 0; }' +
      '.right { text-align: right; }' +
      '.kpi-table { width: 100%; border-collapse: separate; border-spacing: 4px 0; margin: 0 -4px 8px -4px; table-layout: fixed; page-break-inside: avoid; }' +
      '.kpi-cell { border: 1px solid #cbd5e1; border-top: 2.5px solid #475569; border-radius: 3px; padding: 5px 7px; background: #f8fafc; vertical-align: top; }' +
      '.kpi-cell.highlight { background: #eef2ff; border-color: #a5b4fc; border-top-color: #3730a3; }' +
      '.kpi-cell.cash { border-top-color: #047857; }' +
      '.kpi-cell.bank { border-top-color: #0369a1; }' +
      '.kpi-cell.donors { border-top-color: #b45309; }' +
      '.kpi-label { font-size: 7.2px; text-transform: uppercase; color: #475569; font-weight: bold; margin-bottom: 1px; }' +
      '.kpi-val { font-size: 11px; font-weight: bold; color: #0f172a; }' +
      '.kpi-cell.highlight .kpi-val { color: #312e81; }' +
      '.kpi-sub { font-size: 7.1px; color: #64748b; margin-top: 1px; }' +
      '.data-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 8.2px; }' +
      '.data-table thead { display: table-header-group; }' +
      '.data-table th, .data-table td { border: 0.75px solid #cbd5e1; padding: 3.5px 4px; vertical-align: top; word-wrap: break-word; overflow-wrap: break-word; }' +
      '.data-table th { background: #1e293b; color: #ffffff; font-size: 7.3px; text-transform: uppercase; text-align: left; font-weight: bold; letter-spacing: 0.02em; }' +
      '.data-table th.num, .data-table td.num { text-align: right; }' +
      '.data-table th.center, .data-table td.center { text-align: center; }' +
      '.data-table tr { page-break-inside: avoid; break-inside: avoid; }' +
      '.nowrap { white-space: nowrap; }' +
      '.muted { color: #64748b; }' +
      '.small { font-size: 7.6px; color: #334155; }' +
      '.bold { font-weight: bold; }' +
      '.total-row td { background: #e2e8f0; font-weight: bold; border-top: 1.6px solid #334155; font-size: 8.5px; padding: 4px 4px; }' +
      '.section-label { font-size: 8px; font-weight: bold; text-transform: uppercase; color: #1e293b; margin: 9px 0 3px 0; letter-spacing: 0.04em; page-break-after: avoid; }' +
      '.summary-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 8px; page-break-inside: avoid; }' +
      '.summary-table th, .summary-table td { border: 0.75px solid #cbd5e1; padding: 3px 5px; }' +
      '.summary-table th { background: #f1f5f9; color: #1e293b; font-size: 7.2px; text-transform: uppercase; text-align: left; }' +
      '.summary-table th.num, .summary-table td.num { text-align: right; }' +
      '.footer { margin-top: 8px; padding-top: 4px; border-top: 0.75px solid #cbd5e1; font-size: 7.2px; color: #64748b; }' +
      '.footer-tbl { width: 100%; border-collapse: collapse; }' +
      '.footer-tbl td { border: none; padding: 0; }' +
      '</style></head><body>' +
      '<div class="header">' +
        '<table class="header-tbl"><tr>' +
          '<td><h1>' + escapeXml_(reportHeading) + '</h1>' +
          '<p class="meta">Period: <strong>' + escapeXml_(monthLabel) + '</strong> &nbsp;|&nbsp; Donor Type: <strong>' + escapeXml_(typeLabel) + '</strong></p></td>' +
          '<td class="right meta">Generated: <strong>' + escapeXml_(generatedDate) + '</strong><br>' + filtered.length + ' record' + (filtered.length === 1 ? '' : 's') + ' &bull; A4 Compact</td>' +
        '</tr></table>' +
      '</div>' +
      '<table class="kpi-table"><tr>' +
        '<td class="kpi-cell highlight"><div class="kpi-label">Total Received</div><div class="kpi-val">' + formatRsServer_(totalAll) + '</div><div class="kpi-sub">Combined total</div></td>' +
        '<td class="kpi-cell cash"><div class="kpi-label">Cash</div><div class="kpi-val">' + formatRsServer_(totalCash) + '</div><div class="kpi-sub">' + cashPct + '% share</div></td>' +
        '<td class="kpi-cell bank"><div class="kpi-label">Bank / UPI</div><div class="kpi-val">' + formatRsServer_(totalBank) + '</div><div class="kpi-sub">' + bankPct + '% share</div></td>' +
        '<td class="kpi-cell donors"><div class="kpi-label">Donors</div><div class="kpi-val">' + filtered.length + '</div><div class="kpi-sub">Avg: ' + formatRsServer_(avgGift) + '</div></td>' +
      '</tr></table>' +
      '<table class="data-table">' +
        '<thead><tr>' +
          '<th class="center" style="width:4%;">Sl</th>' +
          '<th style="width:10%;">Date</th>' +
          '<th style="width:31%;">Donor Name &amp; Address</th>' +
          '<th style="width:12%;">Type</th>' +
          '<th class="num" style="width:9%;">Cash</th>' +
          '<th class="num" style="width:10%;">Bank/UPI</th>' +
          '<th class="num" style="width:10%;">Total</th>' +
          '<th style="width:14%;">Remarks</th>' +
        '</tr></thead>' +
        '<tbody>' +
          tableRowsHtml +
          '<tr class="total-row">' +
            '<td colspan="4">TOTAL (' + filtered.length + ' record' + (filtered.length === 1 ? '' : 's') + ')</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalCash) + '</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalBank) + '</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalAll) + '</td>' +
            '<td></td>' +
          '</tr>' +
        '</tbody>' +
      '</table>' +
      typeSummaryHtml +
      '<div class="footer">' +
        '<table class="footer-tbl"><tr>' +
          '<td>' + escapeXml_(ADMIN_TEAM_NAME) + ' &bull; Donation &amp; Balance Tracker</td>' +
          '<td class="right">Compact A4 Statement &bull; Amounts in INR (Rs.)</td>' +
        '</tr></table>' +
      '</div>' +
      '</body></html>';

    const safePeriodPart = (hasDateFilter
      ? selectedDate
      : (hasYearFilter
          ? selectedYear.replace(/^FY-(\d{4})$/, function (_, y) { return 'FY_' + y + '-' + String(Number(y) + 1).slice(-2); })
          : (selectedMonth === 'ALL' ? 'All_Months' : selectedMonth))
    ).replace(/[^a-zA-Z0-9_-]/g, '');
    const filename = 'Donation_Summary_' + (safePeriodPart || 'Report') + '.pdf';
    const pdfBlob = Utilities.newBlob(html, 'text/html', 'summary.html').getAs('application/pdf');
    pdfBlob.setName(filename);

    logEvent_('INFO', 'EXPORT_PDF', 'Generated ' + filename + ' (' + filtered.length + ' rows)', { userEmail: userEmail || '(not provided)', props: props });
    return {
      filename: filename,
      base64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    handleServerError_('EXPORT_PDF', err, 'Failed to generate PDF.', userEmail, props);
  }
}

/**
 * Adds a new donation row to the Donations Entry sheet.
 * @param {Object} payload Donation fields from the web app form.
 * @returns {Object} Updated app data payload.
 */
function addDonation(payload) {
  let lock = null;
  let props = null;
  let userEmail = '';
  try {
    props = readScriptProperties_();
    userEmail = safeGetActiveEmail_();
    assertAllowedUser_(props, userEmail);
    const cfg = getConfig_(props);
    const clean = validatePayload_(payload, cfg.donorTypes);
    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    appendDonationRow_(ss, clean, cfg);
    SpreadsheetApp.flush();
    logEvent_('INFO', 'ADD_DONATION', 'Added total=' + (clean.cash + clean.bank) + ' type=' + clean.donorType, { userEmail: userEmail || '(not provided)', props: props });
    const data = buildAppData_(ss, cfg, props);
    data.currentUser = userEmail;
    return data;
  } catch (err) {
    handleServerError_('ADD_DONATION', err, 'Failed to add donation.', userEmail, props);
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
  let props = null;
  let userEmail = '';
  try {
    props = readScriptProperties_();
    userEmail = safeGetActiveEmail_();
    assertAllowedUser_(props, userEmail);
    const cfg = getConfig_(props);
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

    validateEntrySheetHeaders_(sheet, cfg.dataStartRow);
    const modes = detectSheetFormulaModes_(sheet, cfg.dataStartRow);

    if (rowNumber > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    const existingRow = sheet.getRange(rowNumber, 2, 1, 3).getValues()[0];
    if (isTotalSummaryRow_(existingRow[0], existingRow[2])) {
      throw validationError_('Cannot modify a TOTAL summary row.');
    }

    if (payload && payload.slNo !== undefined && payload.slNo !== null && payload.slNo !== '') {
      const actualSlNo = parseRealSlNo_(existingRow[0]);
      if (actualSlNo !== null) {
        if (actualSlNo !== Number(payload.slNo)) {
          throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
        }
      } else if (!modes.slNoIsArrayFormula) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const dateObj = parseIsoDate_(clean.date, tz);
    const dateFmt = getDateNumberFormat_(sheet, cfg.dataStartRow, rowNumber);

    const donorCell = sheet.getRange(rowNumber, 4);
    const remarksCell = sheet.getRange(rowNumber, 8);
    if (typeof donorCell.setNumberFormat === 'function') donorCell.setNumberFormat('@');
    if (typeof remarksCell.setNumberFormat === 'function') remarksCell.setNumberFormat('@');

    // Write C:F (Date, Donor Name, Cash, Bank/UPI)
    sheet.getRange(rowNumber, 3, 1, 4).setValues([[
      dateObj,
      sanitizeCellText_(clean.donorName),
      clean.cash > 0 ? clean.cash : '',
      clean.bank > 0 ? clean.bank : ''
    ]]);
    sheet.getRange(rowNumber, 3).setNumberFormat(dateFmt);

    // Only write column G (Total Donated) when it is NOT managed by an ARRAYFORMULA
    if (!modes.totalIsArrayFormula) {
      const totalCell = sheet.getRange(rowNumber, 7);
      const sumFormula = '=SUM(E' + rowNumber + ':F' + rowNumber + ')';
      if (typeof totalCell.setFormula === 'function') {
        totalCell.setFormula(sumFormula);
      } else {
        totalCell.setValues([[sumFormula]]);
      }
    }

    // Write H:I (Remarks, Donor Type) without touching column G
    sheet.getRange(rowNumber, 8, 1, 2).setValues([[
      sanitizeCellText_(clean.remarks),
      clean.donorType
    ]]);

    SpreadsheetApp.flush();
    logEvent_('INFO', 'UPDATE_DONATION', 'Updated row=' + rowNumber + ' total=' + (clean.cash + clean.bank) + ' arrayB=' + modes.slNoIsArrayFormula + ' arrayG=' + modes.totalIsArrayFormula, { userEmail: userEmail || '(not provided)', props: props });
    const data = buildAppData_(ss, cfg, props);
    data.currentUser = userEmail;
    return data;
  } catch (err) {
    handleServerError_('UPDATE_DONATION', err, 'Failed to update donation.', userEmail, props);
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
  let props = null;
  let userEmail = '';
  try {
    props = readScriptProperties_();
    userEmail = safeGetActiveEmail_();
    assertAllowedUser_(props, userEmail);
    const cfg = getConfig_(props);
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

    validateEntrySheetHeaders_(sheet, cfg.dataStartRow);
    const modes = detectSheetFormulaModes_(sheet, cfg.dataStartRow);

    if (targetRow > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    const existingRow = sheet.getRange(targetRow, 2, 1, 3).getValues()[0];
    if (isTotalSummaryRow_(existingRow[0], existingRow[2])) {
      throw validationError_('Cannot delete a TOTAL summary row.');
    }

    if (expectedSlNo !== undefined && expectedSlNo !== null && expectedSlNo !== '') {
      const actualSlNo = parseRealSlNo_(existingRow[0]);
      if (actualSlNo !== null) {
        if (actualSlNo !== Number(expectedSlNo)) {
          throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
        }
      } else if (!modes.slNoIsArrayFormula) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    const deletingFormulaAnchor = targetRow === cfg.dataStartRow;
    const headerRow = cfg.dataStartRow - 1;
    const savedBHeaderFormula = (deletingFormulaAnchor && modes.slNoIsArrayFormulaInHeader) ? modes.slNoHeaderFormula : '';
    const savedGHeaderFormula = (deletingFormulaAnchor && modes.totalIsArrayFormulaInHeader) ? modes.totalHeaderFormula : '';
    const savedBFormula = (deletingFormulaAnchor && modes.slNoIsArrayFormulaInDataStart) ? modes.slNoRow2Formula : '';
    const savedGFormula = (deletingFormulaAnchor && modes.totalIsArrayFormulaInDataStart) ? modes.totalRow2Formula : '';

    sheet.deleteRow(targetRow);

    // Restore header ARRAYFORMULAs if deleting row 2 caused Sheets to break them with #REF!
    if (savedBHeaderFormula && headerRow >= 1) {
      const bHeadCell = sheet.getRange(headerRow, 2);
      if (/#REF!/i.test(String(bHeadCell.getFormula() || ''))) {
        if (typeof bHeadCell.setFormula === 'function') bHeadCell.setFormula(savedBHeaderFormula);
        else bHeadCell.setValues([[savedBHeaderFormula]]);
      }
    }
    if (savedGHeaderFormula && headerRow >= 1) {
      const gHeadCell = sheet.getRange(headerRow, 7);
      if (/#REF!/i.test(String(gHeadCell.getFormula() || ''))) {
        if (typeof gHeadCell.setFormula === 'function') gHeadCell.setFormula(savedGHeaderFormula);
        else gHeadCell.setValues([[savedGHeaderFormula]]);
      }
    }

    // Restore row-2 master ARRAYFORMULAs if the very first data row was deleted
    if (savedBFormula) {
      const bCell = sheet.getRange(cfg.dataStartRow, 2);
      if (typeof bCell.setFormula === 'function') bCell.setFormula(savedBFormula);
      else bCell.setValues([[savedBFormula]]);
    }
    if (savedGFormula) {
      const gCell = sheet.getRange(cfg.dataStartRow, 7);
      if (typeof gCell.setFormula === 'function') gCell.setFormula(savedGFormula);
      else gCell.setValues([[savedGFormula]]);
    }

    if (!modes.slNoIsArrayFormula) {
      renumberSlNo_(sheet, cfg.dataStartRow, modes);
    }

    SpreadsheetApp.flush();
    logEvent_('INFO', 'DELETE_DONATION', 'Deleted row=' + targetRow + ' slNo=' + (expectedSlNo || '') + ' arrayB=' + modes.slNoIsArrayFormula + ' arrayG=' + modes.totalIsArrayFormula, { userEmail: userEmail || '(not provided)', props: props });
    const data = buildAppData_(ss, cfg, props);
    data.currentUser = userEmail;
    return data;
  } catch (err) {
    handleServerError_('DELETE_DONATION', err, 'Failed to delete donation.', userEmail, props);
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
  return 'Rs. ' + Number(num || 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
}

/**
 * Formats a number with Indian locale grouping without currency prefix for PDF rows.
 * @private
 */
function formatNumberServer_(num) {
  return Number(num || 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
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

  validateEntrySheetHeaders_(sheet, cfg.dataStartRow);
  const modes = detectSheetFormulaModes_(sheet, cfg.dataStartRow);
  const state = getSheetAppendState_(sheet, cfg.dataStartRow, modes);

  if (state.totalRowNumber !== null && state.lastDataRow + 1 >= state.totalRowNumber) {
    if (typeof sheet.insertRowBefore === 'function') {
      sheet.insertRowBefore(state.totalRowNumber);
    } else {
      throw validationError_('No empty row available before the TOTAL summary row. Please insert rows above the TOTAL row.');
    }
  }

  const nextRow = state.lastDataRow + 1;
  const nextSlNo = state.maxSlNo + 1;
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const dateObj = parseIsoDate_(clean.date, tz);
  const dateFmt = getDateNumberFormat_(sheet, cfg.dataStartRow, state.lastDataRow);

  // Only write column B (Sl No) when it is NOT managed by an ARRAYFORMULA
  if (!modes.slNoIsArrayFormula) {
    sheet.getRange(nextRow, 2, 1, 1).setValues([[nextSlNo]]);
  }

  const donorCell = sheet.getRange(nextRow, 4);
  const remarksCell = sheet.getRange(nextRow, 8);
  if (typeof donorCell.setNumberFormat === 'function') donorCell.setNumberFormat('@');
  if (typeof remarksCell.setNumberFormat === 'function') remarksCell.setNumberFormat('@');

  // Write C:F (Date, Donor Name, Cash, Bank/UPI)
  sheet.getRange(nextRow, 3, 1, 4).setValues([[
    dateObj,
    sanitizeCellText_(clean.donorName),
    clean.cash > 0 ? clean.cash : '',
    clean.bank > 0 ? clean.bank : ''
  ]]);
  sheet.getRange(nextRow, 3).setNumberFormat(dateFmt);

  // Only write column G (Total Donated) when it is NOT managed by an ARRAYFORMULA
  if (!modes.totalIsArrayFormula) {
    const totalCell = sheet.getRange(nextRow, 7);
    const sumFormula = '=SUM(E' + nextRow + ':F' + nextRow + ')';
    if (typeof totalCell.setFormula === 'function') {
      totalCell.setFormula(sumFormula);
    } else {
      totalCell.setValues([[sumFormula]]);
    }
  }

  // Write H:I (Remarks, Donor Type)
  sheet.getRange(nextRow, 8, 1, 2).setValues([[
    sanitizeCellText_(clean.remarks),
    clean.donorType
  ]]);

  console.log(
    'appendDonationRow_: Added donation at row ' + nextRow +
    (modes.slNoIsArrayFormula ? ' (Sl No via ARRAYFORMULA)' : (' Sl No ' + nextSlNo)) +
    (modes.totalIsArrayFormula ? ' (Total via ARRAYFORMULA)' : ' (Total via =SUM)') + '.'
  );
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
 * Finds the last data row, highest numeric Sl No, and any bottom TOTAL row in a single sheet read.
 * Ignores column B when column B is driven by an ARRAYFORMULA (so stale #REF! errors cannot shift rows).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @param {Object=} modes
 * @returns {{lastDataRow: number, maxSlNo: number, totalRowNumber: number|null}}
 * @private
 */
function getSheetAppendState_(sheet, dataStartRow, modes) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) {
    return { lastDataRow: dataStartRow - 1, maxSlNo: 0, totalRowNumber: null };
  }

  const slNoIsArray = Boolean(modes && modes.slNoIsArrayFormula);
  const vals = sheet.getRange(dataStartRow, 2, lastRow - dataStartRow + 1, 5).getValues();
  let lastDataRow = dataStartRow - 1;
  let maxSlNo = 0;
  let totalRowNumber = null;

  for (let i = 0; i < vals.length; i++) {
    const slCell = vals[i][0];
    const dateCell = vals[i][1];
    const nameCell = vals[i][2];
    const cashCell = vals[i][3];
    const bankCell = vals[i][4];

    if (isTotalSummaryRow_(slCell, nameCell)) {
      totalRowNumber = dataStartRow + i;
      break;
    }

    const hasCoreData = dateCell !== '' || nameCell !== '' || cashCell !== '' || bankCell !== '';
    const slNoNum = parseRealSlNo_(slCell);

    if (hasCoreData || (!slNoIsArray && slNoNum !== null)) {
      lastDataRow = dataStartRow + i;
      if (slNoNum !== null && slNoNum > maxSlNo) {
        maxSlNo = slNoNum;
      }
    }
  }

  return { lastDataRow: lastDataRow, maxSlNo: maxSlNo, totalRowNumber: totalRowNumber };
}

/**
 * Renumbers Sl No sequentially starting at 1 for non-empty data rows.
 * Never overwrites column B if column B is managed by an ARRAYFORMULA.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} dataStartRow
 * @param {Object=} modes
 * @private
 */
function renumberSlNo_(sheet, dataStartRow, modes) {
  const resolvedModes = modes || detectSheetFormulaModes_(sheet, dataStartRow);
  if (resolvedModes.slNoIsArrayFormula) {
    console.log('renumberSlNo_: Skipping renumber because column B uses an ARRAYFORMULA.');
    return;
  }

  const state = getSheetAppendState_(sheet, dataStartRow, resolvedModes);
  if (state.lastDataRow < dataStartRow) return;
  const count = state.lastDataRow - dataStartRow + 1;
  const vals = sheet.getRange(dataStartRow, 2, count, 5).getValues();
  const seq = [];
  let nextNum = 1;

  for (let i = 0; i < count; i++) {
    if (isTotalSummaryRow_(vals[i][0], vals[i][2])) {
      seq.push([vals[i][0]]);
      continue;
    }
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
 * Parses YYYY-MM-DD into a Date object at noon in the spreadsheet timezone to avoid day shifts.
 * @param {string} iso
 * @param {string=} tz
 * @private
 */
function parseIsoDate_(iso, tz) {
  if (tz && typeof Utilities !== 'undefined' && typeof Utilities.parseDate === 'function') {
    try {
      const parsed = Utilities.parseDate(iso + ' 12:00:00', tz, 'yyyy-MM-dd HH:mm:ss');
      if (parsed && !isNaN(parsed.getTime())) return parsed;
    } catch (ignore) {}
  }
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
