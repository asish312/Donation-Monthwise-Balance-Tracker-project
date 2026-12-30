import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { test } from 'node:test';

const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..');
const codeSrc = fs.readFileSync(path.join(root, 'src/Code.gs'), 'utf8');

const HEADERS = [
  'Sl No',
  'Date',
  'Name of the Donor with Address',
  'Cash Donated',
  'Through Bank / UPI/ Net Banking',
  'Total Donated',
  'Remarks',
  'Donor Type'
];

function makeMockSheet(initialRows, initialFormulas = {}, initialFormats = {}, headers = HEADERS) {
  // Store 1-based row/col in sparse maps so we can assert exact touched cells
  const values = new Map();
  const formulas = new Map();
  const formats = new Map();
  const writes = [];
  const rowDeletes = [];
  const rowInserts = [];

  const key = (r, c) => `${r}:${c}`;

  for (let c = 0; c < headers.length; c++) {
    values.set(key(1, c + 2), headers[c]);
  }
  for (let r = 0; r < initialRows.length; r++) {
    const row = initialRows[r];
    for (let c = 0; c < row.length; c++) {
      values.set(key(r + 2, c + 2), row[c]);
    }
  }
  for (const [k, f] of Object.entries(initialFormulas)) {
    formulas.set(k, f);
  }
  for (const [k, fmt] of Object.entries(initialFormats)) {
    formats.set(k, fmt);
  }

  const getLastRow = () => {
    let max = 1;
    for (const [k, v] of values.entries()) {
      if (v !== '' && v !== null && v !== undefined) {
        const r = Number(k.split(':')[0]);
        if (r > max) max = r;
      }
    }
    for (const [k, f] of formulas.entries()) {
      if (f) {
        const r = Number(k.split(':')[0]);
        if (r > max) max = r;
      }
    }
    return max;
  };

  const sheet = {
    getLastRow,
    getRange(row, col, numRows = 1, numCols = 1) {
      return {
        getValues() {
          const out = [];
          for (let r = 0; r < numRows; r++) {
            const line = [];
            for (let c = 0; c < numCols; c++) {
              const v = values.get(key(row + r, col + c));
              line.push(v === undefined ? '' : v);
            }
            out.push(line);
          }
          return out;
        },
        getDisplayValues() {
          return this.getValues().map((line) => line.map((v) => (v === null || v === undefined ? '' : String(v))));
        },
        getValue() {
          const v = values.get(key(row, col));
          return v === undefined ? '' : v;
        },
        getDisplayValue() {
          return String(this.getValue());
        },
        getFormula() {
          return formulas.get(key(row, col)) || '';
        },
        getNumberFormat() {
          return formats.get(key(row, col)) || 'General';
        },
        setNumberFormat(fmt) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) {
              formats.set(key(row + r, col + c), fmt);
            }
          }
          return this;
        },
        setFormula(f) {
          writes.push({ op: 'setFormula', row, col, numRows, numCols, formula: f });
          formulas.set(key(row, col), f);
          values.set(key(row, col), f);
          return this;
        },
        setValues(grid) {
          writes.push({ op: 'setValues', row, col, numRows, numCols, grid });
          for (let r = 0; r < grid.length; r++) {
            for (let c = 0; c < grid[r].length; c++) {
              const val = grid[r][c];
              values.set(key(row + r, col + c), val);
              if (typeof val === 'string' && val.startsWith('=')) {
                formulas.set(key(row + r, col + c), val);
              } else {
                formulas.delete(key(row + r, col + c));
              }
            }
          }
          return this;
        }
      };
    },
    deleteRow(targetRow) {
      rowDeletes.push(targetRow);
      const nextValues = new Map();
      const nextFormulas = new Map();
      const nextFormats = new Map();
      for (const [k, v] of values.entries()) {
        const [r, c] = k.split(':').map(Number);
        if (r === targetRow) continue;
        nextValues.set(key(r > targetRow ? r - 1 : r, c), v);
      }
      for (const [k, f] of formulas.entries()) {
        const [r, c] = k.split(':').map(Number);
        if (r === targetRow) continue;
        nextFormulas.set(key(r > targetRow ? r - 1 : r, c), f);
      }
      for (const [k, fmt] of formats.entries()) {
        const [r, c] = k.split(':').map(Number);
        if (r === targetRow) continue;
        nextFormats.set(key(r > targetRow ? r - 1 : r, c), fmt);
      }
      values.clear();
      formulas.clear();
      formats.clear();
      nextValues.forEach((v, k) => values.set(k, v));
      nextFormulas.forEach((v, k) => formulas.set(k, v));
      nextFormats.forEach((v, k) => formats.set(k, v));
    },
    insertRowBefore(beforeRow) {
      rowInserts.push(beforeRow);
      const nextValues = new Map();
      const nextFormulas = new Map();
      const nextFormats = new Map();
      for (const [k, v] of values.entries()) {
        const [r, c] = k.split(':').map(Number);
        nextValues.set(key(r >= beforeRow ? r + 1 : r, c), v);
      }
      for (const [k, f] of formulas.entries()) {
        const [r, c] = k.split(':').map(Number);
        nextFormulas.set(key(r >= beforeRow ? r + 1 : r, c), f);
      }
      for (const [k, fmt] of formats.entries()) {
        const [r, c] = k.split(':').map(Number);
        nextFormats.set(key(r >= beforeRow ? r + 1 : r, c), fmt);
      }
      values.clear();
      formulas.clear();
      formats.clear();
      nextValues.forEach((v, k) => values.set(k, v));
      nextFormulas.forEach((v, k) => formulas.set(k, v));
      nextFormats.forEach((v, k) => formats.set(k, v));
    },
    _debug: { values, formulas, formats, writes, rowDeletes, rowInserts }
  };

  return sheet;
}

function harness(sheet, extraProps = {}) {
  const logs = [];
  const props = Object.assign({
    SPREADSHEET_ID: 'sheet-123',
    SHEET_ENTRIES: 'Donations Entry',
    DATA_START_ROW: '2',
    DONOR_TYPES: 'Individual,Organization / Business,Hundi,Anonymous'
  }, extraProps);

  const ss = {
    getSheetByName: (name) => (name === props.SHEET_ENTRIES ? sheet : null),
    getSpreadsheetTimeZone: () => 'Asia/Kolkata',
    getName: () => 'Test Tracker'
  };

  const ctx = vm.createContext({
    console: {
      log: (...a) => logs.push({ level: 'INFO', msg: a.join(' ') }),
      warn: (...a) => logs.push({ level: 'WARN', msg: a.join(' ') }),
      error: (...a) => logs.push({ level: 'ERROR', msg: a.join(' ') })
    },
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    PropertiesService: {
      getScriptProperties: () => ({ getProperties: () => Object.assign({}, props) })
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => 'tester@example.com' }),
      getScriptTimeZone: () => 'Asia/Kolkata'
    },
    Utilities: {
      formatDate: (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    },
    SpreadsheetApp: {
      openById: () => ss,
      flush: () => {}
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, hasLock: () => true, releaseLock() {} })
    }
  });

  vm.runInContext(codeSrc, ctx, { filename: 'src/Code.gs' });
  return { ctx, logs };
}

test('isSpillingFormula_ distinguishes array/range formulas from per-row formulas', () => {
  const { ctx } = harness(makeMockSheet([]));
  assert.equal(ctx.isSpillingFormula_('=ARRAYFORMULA(IF((C2:C<>"")+(D2:D<>""), ROW(B2:B)-1, ""))'), true);
  assert.equal(ctx.isSpillingFormula_('={"Sl No"; ARRAYFORMULA(IF(C2:C<>"", ROW(B2:B)-1, ""))}'), true);
  assert.equal(ctx.isSpillingFormula_('=IF((C2:C187<>"")+(D2:D187<>""), ROW(B2:B187)-1, "")'), true);
  assert.equal(ctx.isSpillingFormula_('=IF((E2:E="")*(F2:F=""), "", N(E2:E)+N(F2:F))'), true);
  assert.equal(ctx.isSpillingFormula_('=SUM(E2:F2)'), false);
  assert.equal(ctx.isSpillingFormula_('=E2+F2'), false);
  assert.equal(ctx.isSpillingFormula_(''), false);
});

test('ARRAYFORMULA in B2 & G2: add/update/delete never overwrite B or G and preserve row-2 formulas', () => {
  const sheet = makeMockSheet(
    [
      [1, '2026-04-03', 'Shri Jagannath Dash', 13000, '', 13000, '', 'Individual'],
      ['', '2026-12-05', 'Smt. G.V.Pramila', '', 10000, '', 'On 05.12.2026', 'Individual']
    ],
    {
      '2:2': '=ARRAYFORMULA(IF((C2:C<>"")+(D2:D<>""), ROW(B2:B)-1, ""))',
      '2:7': '=ARRAYFORMULA(IF((E2:E="")*(F2:F=""), "", N(E2:E)+N(F2:F)))'
    },
    { '2:3': 'dd-mmm-yyyy', '3:3': 'dd-mmm-yyyy' }
  );

  const { ctx } = harness(sheet);

  // ADD: must not touch column B (2) or G (7) on row 4, and must inherit dd-mmm-yyyy date format
  ctx.addDonation({
    date: '2026-12-30',
    donorName: 'New Donor',
    cash: 0,
    bank: 2500,
    remarks: 'UPI 123',
    donorType: 'Individual'
  });

  const touchesBGOnAdd = sheet._debug.writes.filter(
    (w) => w.row === 4 && ((w.col <= 2 && w.col + w.numCols - 1 >= 2) || (w.col <= 7 && w.col + w.numCols - 1 >= 7))
  );
  assert.equal(touchesBGOnAdd.length, 0, 'addDonation must not touch col B or col G in ARRAYFORMULA mode');
  assert.equal(sheet._debug.values.get('4:4'), 'New Donor');
  assert.equal(sheet._debug.values.get('4:6'), 2500);
  assert.equal(sheet._debug.values.get('4:9'), 'Individual');
  assert.equal(sheet._debug.formats.get('4:3'), 'dd-mmm-yyyy');
  assert.equal(sheet._debug.formats.get('4:4'), '@');
  assert.equal(sheet._debug.formats.get('4:8'), '@');

  // UPDATE row 3 (blank B cell due to earlier broken spill): must still succeed and not touch col G
  sheet._debug.writes.length = 0;
  ctx.updateDonation({
    rowNumber: 3,
    slNo: 2,
    date: '2026-12-05',
    donorName: 'Smt. G.V.Pramila',
    cash: 0,
    bank: 10500,
    remarks: 'Updated UPI',
    donorType: 'Individual'
  });
  const touchesBGOnUpdate = sheet._debug.writes.filter(
    (w) => (w.col <= 2 && w.col + w.numCols - 1 >= 2) || (w.col <= 7 && w.col + w.numCols - 1 >= 7)
  );
  assert.equal(touchesBGOnUpdate.length, 0, 'updateDonation must not touch col B or col G in ARRAYFORMULA mode');
  assert.equal(sheet._debug.values.get('3:6'), 10500);
  assert.equal(sheet._debug.values.get('3:8'), 'Updated UPI');

  // DELETE row 2 (the master ARRAYFORMULA anchor!): must restore B2 and G2 formulas and NOT renumber column B
  sheet._debug.writes.length = 0;
  ctx.deleteDonation(2, 1);
  assert.equal(
    sheet._debug.formulas.get('2:2'),
    '=ARRAYFORMULA(IF((C2:C<>"")+(D2:D<>""), ROW(B2:B)-1, ""))',
    'B2 ARRAYFORMULA must be restored after deleting row 2'
  );
  assert.equal(
    sheet._debug.formulas.get('2:7'),
    '=ARRAYFORMULA(IF((E2:E="")*(F2:F=""), "", N(E2:E)+N(F2:F)))',
    'G2 ARRAYFORMULA must be restored after deleting row 2'
  );
  assert.equal(sheet._debug.values.get('2:4'), 'Smt. G.V.Pramila');
});

test('ARRAYFORMULA in header row (B1 & G1): row 2 delete never needs formula restoration', () => {
  const sheet = makeMockSheet(
    [
      [1, '2026-04-03', 'Donor One', 500, '', 500, '', 'Individual'],
      [2, '2026-04-04', 'Donor Two', '', 700, 700, '', 'Individual']
    ],
    {
      '1:2': '={"Sl No"; ARRAYFORMULA(IF((C2:C<>"")+(D2:D<>""), ROW(B2:B)-1, ""))}',
      '1:7': '={"Total Donated"; ARRAYFORMULA(IF((E2:E="")*(F2:F=""), "", N(E2:E)+N(F2:F)))}'
    }
  );
  const { ctx } = harness(sheet);

  ctx.deleteDonation(2, 1);
  assert.equal(sheet._debug.formulas.get('1:2'), '={"Sl No"; ARRAYFORMULA(IF((C2:C<>"")+(D2:D<>""), ROW(B2:B)-1, ""))}');
  assert.equal(sheet._debug.formulas.get('1:7'), '={"Total Donated"; ARRAYFORMULA(IF((E2:E="")*(F2:F=""), "", N(E2:E)+N(F2:F)))}');
  assert.equal(sheet._debug.writes.length, 0, 'Must not overwrite any cells in B or G when row-1 array formula is active');
});

test('Non-array sheet writes static Sl No and =SUM(E:F) formula and rejects stale Sl No', () => {
  const sheet = makeMockSheet([
    [1, '2026-04-03', 'Donor One', 500, '', '=SUM(E2:F2)', '', 'Individual']
  ]);
  const { ctx } = harness(sheet);

  ctx.addDonation({
    date: '2026-12-30',
    donorName: 'Donor Two',
    cash: 200,
    bank: 300,
    remarks: 'Both',
    donorType: 'Individual'
  });

  assert.equal(sheet._debug.values.get('3:2'), 2);
  assert.equal(sheet._debug.formulas.get('3:7'), '=SUM(E3:F3)');

  assert.throws(
    () => ctx.updateDonation({
      rowNumber: 3,
      slNo: 999,
      date: '2026-12-30',
      donorName: 'Bad Edit',
      cash: 1,
      bank: 0,
      remarks: '',
      donorType: 'Individual'
    }),
    /modified or moved/
  );
});

test('Mismatched/shifted headers fail loudly before corrupting any cell', () => {
  const shiftedHeaders = ['Date', 'Donor Name', 'Cash', 'Bank', 'Total', 'Remarks', 'Donor Type', 'Extra'];
  const sheet = makeMockSheet([], {}, {}, shiftedHeaders);
  const { ctx } = harness(sheet);

  assert.throws(
    () => ctx.addDonation({
      date: '2026-12-30',
      donorName: 'Donor',
      cash: 100,
      bank: 0,
      remarks: '',
      donorType: 'Individual'
    }),
    /column layout mismatch/
  );
  assert.equal(sheet._debug.writes.length, 0);
});

test('Bottom TOTAL summary row is never overwritten or appended after', () => {
  const sheet = makeMockSheet([
    [1, '2026-04-03', 'Donor One', 500, '', '=SUM(E2:F2)', '', 'Individual'],
    ['TOTAL', '', '', 500, 0, '=SUM(E2:F2)', '', '']
  ]);
  const { ctx } = harness(sheet);

  const appData = ctx.getAppData();
  assert.equal(appData.summary.totalCount, 1, 'TOTAL row must not be counted as a donor');

  ctx.addDonation({
    date: '2026-12-30',
    donorName: 'Donor Two',
    cash: 100,
    bank: 0,
    remarks: '',
    donorType: 'Individual'
  });

  assert.equal(sheet._debug.rowInserts[0], 3, 'Must insert row above TOTAL row');
  assert.equal(sheet._debug.values.get('3:4'), 'Donor Two');
  assert.equal(sheet._debug.values.get('4:2'), 'TOTAL');

  assert.throws(() => ctx.deleteDonation(4), /TOTAL summary row/);
});

test('Formula health check warns on #REF! errors and near-capacity row caps (e.g. row 187)', () => {
  const rows = [];
  for (let i = 0; i < 165; i++) {
    rows.push([i + 1, '2026-12-01', `Donor ${i + 1}`, 100, '', 100, '', 'Individual']);
  }
  rows[0][0] = '#REF!';
  const sheet = makeMockSheet(rows, {
    '2:2': '=ARRAYFORMULA(IF((C2:C187<>"")+(D2:D187<>""), ROW(B2:B187)-1, ""))',
    '2:7': '=ARRAYFORMULA(IF((E2:E187="")*(F2:F187=""), "", N(E2:E187)+N(F2:F187)))'
  });
  const { ctx, logs } = harness(sheet);

  const data = ctx.getAppData();
  assert.ok(data.formulaWarnings.some((w) => w.includes('#REF!')));
  assert.ok(data.formulaWarnings.some((w) => w.includes('row 187')));
  assert.ok(logs.some((l) => l.level === 'WARN' && l.msg.includes('FORMULA_HEALTH')));
});

test('matchesPeriodScope_ and formatYearScopeLabel_ support All, Month, Calendar Year, and Financial Year', () => {
  const { ctx } = harness(makeMockSheet([]));
  assert.equal(ctx.matchesPeriodScope_('2026-04-01', 'FY-2026'), true);
  assert.equal(ctx.matchesPeriodScope_('2027-03-31', 'FY-2026'), true);
  assert.equal(ctx.matchesPeriodScope_('2026-03-31', 'FY-2026'), false);
  assert.equal(ctx.matchesPeriodScope_('2027-04-01', 'FY-2026'), false);
  assert.equal(ctx.matchesPeriodScope_('2026-12-30', '2026'), true);
  assert.equal(ctx.matchesPeriodScope_('2027-01-01', '2026'), false);
  assert.equal(ctx.matchesPeriodScope_('2026-12-30', '2026-12'), true);
  assert.equal(ctx.matchesPeriodScope_('2026-11-30', '2026-12'), false);
  assert.equal(ctx.matchesPeriodScope_('2026-12-30', 'ALL'), true);
  assert.equal(ctx.formatYearScopeLabel_('FY-2026'), 'FY 2026–27 (Apr–Mar)');
  assert.equal(ctx.formatYearScopeLabel_('2026'), 'Year 2026');
  assert.equal(ctx.formatYearScopeLabel_('ALL'), 'All Years');
});

test('appendAuditLogRow_ refuses to write into SHEET_ENTRIES even if misconfigured', () => {
  const sheet = makeMockSheet([
    [1, '2026-04-03', 'Donor One', 500, '', '=SUM(E2:F2)', '', 'Individual']
  ]);
  const { ctx } = harness(sheet, { AUDIT_LOG_SHEET: 'Donations Entry' });
  ctx.appendAuditLogRow_(
    { SPREADSHEET_ID: 'sheet-123', SHEET_ENTRIES: 'Donations Entry', AUDIT_LOG_SHEET: 'Donations Entry' },
    'INFO',
    'TEST',
    'a@b.com',
    'REF',
    'Should be skipped'
  );
  assert.equal(sheet._debug.writes.length, 0);
});
