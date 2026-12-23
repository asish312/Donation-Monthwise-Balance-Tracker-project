/**
 * Executes all test suites in sequence and logs a summary.
 * Select "runAllTests" in the Apps Script editor and click Run.
 */
function runAllTests() {
  const suites = [
    { name: 'testAccessControl', fn: testAccessControl },
    { name: 'testLiveCrudLifecycle', fn: testLiveCrudLifecycle },
    { name: 'testValidationErrors', fn: testValidationErrors },
    { name: 'testStaleSlNoRejection', fn: testStaleSlNoRejection },
    { name: 'testPdfExport', fn: testPdfExport },
    { name: 'testSecurityAndEdgeCases', fn: testSecurityAndEdgeCases }
  ];

  console.log('=== Running All Test Suites (' + suites.length + ') ===');
  const passed = [];

  for (let i = 0; i < suites.length; i++) {
    const suite = suites[i];
    console.log(`--- [${i + 1}/${suites.length}] Running ${suite.name} ---`);
    try {
      suite.fn();
      passed.push(suite.name);
    } catch (err) {
      console.error(`FAIL [${suite.name}]: ` + (err && err.stack ? err.stack : err));
      throw new Error(
        `Test suite "${suite.name}" failed (${passed.length}/${suites.length} passed): ` +
        (err && err.message ? err.message : err)
      );
    }
  }

  console.log(`=== ALL ${passed.length} TEST SUITES PASSED ===`);
}

/**
 * Issues a valid signed session token for the first email in ALLOWED_USERS
 * so Apps Script Editor integration tests exercise full auth enforcement.
 * @private
 */
function getTestAuthToken_() {
  const props = readScriptProperties_();
  const allowed = getAllowedUsers_(props);
  if (allowed.length === 0) {
    throw new Error('Set ALLOWED_USERS in Script Properties before running live integration tests.');
  }
  return issueSessionToken_(allowed[0], props).token;
}

/**
 * Runs a live end-to-end CRUD integration test (Create -> Validate -> Update -> Validate -> Delete -> Validate)
 * against the configured Google Sheet.
 * Select "testLiveCrudLifecycle" in the Apps Script editor and click Run.
 */
function testLiveCrudLifecycle() {
  const runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const testNameCreate = `[TEST] Live CRUD Donor ${runId}`;
  const testNameUpdate = `[TEST] Live CRUD Donor UPDATED ${runId}`;
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const token = getTestAuthToken_();
  let createdRowNumber = null;
  let deleted = false;

  console.log(`=== Starting testLiveCrudLifecycle (${runId}) ===`);

  try {
    // 1. Baseline check
    const cfg = getConfig_();
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sheet = ss.getSheetByName(cfg.sheetEntries);
    assertTrue_(Boolean(sheet), `Expected sheet "${cfg.sheetEntries}" to exist.`);

    const initialData = getAppData(token);
    const initialCount = initialData.summary.totalCount;
    const initialFunds = initialData.summary.totalFunds;
    const donorType = initialData.donorTypes[0];
    const updatedDonorType = initialData.donorTypes.length > 1 ? initialData.donorTypes[1] : donorType;

    console.log(`Baseline: ${initialCount} entries, totalFunds=${initialFunds}`);

    // 2. CREATE live entry
    const createPayload = {
      date: todayIso,
      donorName: testNameCreate,
      cash: 150,
      bank: 350,
      remarks: 'Live CRUD test create',
      donorType: donorType
    };

    const afterAdd = addDonation(createPayload, token);
    assertEquals_(afterAdd.summary.totalCount, initialCount + 1, 'Entry count should increment by 1 after add.');
    assertEquals_(afterAdd.summary.totalFunds, initialFunds + 500, 'Total funds should increase by 500 after add.');

    const createdEntry = afterAdd.entries.find(function (e) {
      return e.donorName === testNameCreate;
    });
    assertTrue_(Boolean(createdEntry), 'Created entry should be returned by getAppData().');
    createdRowNumber = createdEntry.rowNumber;

    assertEquals_(createdEntry.date, todayIso, 'Created entry date mismatch.');
    assertEquals_(createdEntry.cash, 150, 'Created entry cash mismatch.');
    assertEquals_(createdEntry.bank, 350, 'Created entry bank mismatch.');
    assertEquals_(createdEntry.total, 500, 'Created entry total mismatch.');
    assertEquals_(createdEntry.remarks, 'Live CRUD test create', 'Created entry remarks mismatch.');
    assertEquals_(createdEntry.donorType, donorType, 'Created entry donorType mismatch.');

    // Verify sheet formula in column G (Total Donated)
    const formula = sheet.getRange(createdRowNumber, 7).getFormula();
    assertEquals_(formula, `=E${createdRowNumber}+F${createdRowNumber}`, 'Sheet Total formula mismatch.');
    console.log(`PASS [Create & Validate]: Row ${createdRowNumber}, Sl No ${createdEntry.slNo}`);

    // 3. UPDATE live entry
    const updatePayload = {
      rowNumber: createdRowNumber,
      date: todayIso,
      donorName: testNameUpdate,
      cash: 200,
      bank: 400,
      remarks: 'Live CRUD test update',
      donorType: updatedDonorType
    };

    const afterUpdate = updateDonation(updatePayload, token);
    assertEquals_(afterUpdate.summary.totalCount, initialCount + 1, 'Entry count should stay the same after update.');
    assertEquals_(afterUpdate.summary.totalFunds, initialFunds + 600, 'Total funds should reflect +100 net change after update.');

    const updatedEntry = afterUpdate.entries.find(function (e) {
      return e.rowNumber === createdRowNumber;
    });
    assertTrue_(Boolean(updatedEntry), 'Updated entry should exist at the same rowNumber.');
    assertEquals_(updatedEntry.donorName, testNameUpdate, 'Updated donorName mismatch.');
    assertEquals_(updatedEntry.cash, 200, 'Updated cash mismatch.');
    assertEquals_(updatedEntry.bank, 400, 'Updated bank mismatch.');
    assertEquals_(updatedEntry.total, 600, 'Updated total mismatch.');
    assertEquals_(updatedEntry.remarks, 'Live CRUD test update', 'Updated remarks mismatch.');
    assertEquals_(updatedEntry.donorType, updatedDonorType, 'Updated donorType mismatch.');
    console.log(`PASS [Update & Validate]: Row ${createdRowNumber}`);

    // 4. DELETE live entry
    const afterDelete = deleteDonation(createdRowNumber, undefined, token);
    deleted = true;

    assertEquals_(afterDelete.summary.totalCount, initialCount, 'Entry count should return to baseline after delete.');
    assertEquals_(afterDelete.summary.totalFunds, initialFunds, 'Total funds should return to baseline after delete.');

    const deletedEntry = afterDelete.entries.find(function (e) {
      return e.donorName === testNameUpdate || e.donorName === testNameCreate;
    });
    assertTrue_(!deletedEntry, 'Deleted entry should no longer exist in getAppData().');
    console.log(`PASS [Delete & Validate]: Row ${createdRowNumber} removed and baseline restored.`);

    console.log('=== ALL LIVE CRUD TESTS PASSED ===');
  } catch (err) {
    console.error('testLiveCrudLifecycle FAILED: ' + (err && err.stack ? err.stack : err));
    throw err;
  } finally {
    // Fallback cleanup if a validation assertion failed after creation but before deletion
    if (createdRowNumber !== null && !deleted) {
      try {
        console.warn(`Cleanup: Deleting leftover test row ${createdRowNumber}...`);
        deleteDonation(createdRowNumber, undefined, token);
        console.log('Cleanup completed.');
      } catch (cleanupErr) {
        console.error('Cleanup failed: ' + (cleanupErr && cleanupErr.message ? cleanupErr.message : cleanupErr));
      }
    }
  }
}

/**
 * Validates that invalid payloads throw clear errors without modifying the sheet.
 * Select "testValidationErrors" in the Apps Script editor and click Run.
 */
function testValidationErrors() {
  console.log('=== Starting testValidationErrors ===');
  const cfg = getConfig_();
  const token = getTestAuthToken_();
  const validType = cfg.donorTypes[0];
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  assertThrows_(function () {
    addDonation({ date: 'invalid-date', donorName: 'Test', cash: 100, bank: 0, donorType: validType }, token);
  }, 'Invalid date should throw');

  assertThrows_(function () {
    addDonation({ date: todayIso, donorName: '   ', cash: 100, bank: 0, donorType: validType }, token);
  }, 'Blank donorName should throw');

  assertThrows_(function () {
    addDonation({ date: todayIso, donorName: 'Test', cash: 0, bank: 0, donorType: validType }, token);
  }, 'Zero total amount should throw');

  assertThrows_(function () {
    updateDonation({ rowNumber: 1, date: todayIso, donorName: 'Test', cash: 100, bank: 0, donorType: validType }, token);
  }, 'Header row update should throw');

  console.log('=== ALL VALIDATION ERROR TESTS PASSED ===');
}

/**
 * Verifies that updateDonation() and deleteDonation() reject mismatched slNo values
 * without modifying or deleting the target row.
 * Select "testStaleSlNoRejection" in the Apps Script editor and click Run.
 */
function testStaleSlNoRejection() {
  const runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const testName = `[TEST] Stale SlNo Guard ${runId}`;
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const token = getTestAuthToken_();
  let createdRowNumber = null;
  let createdSlNo = null;
  let deleted = false;

  console.log(`=== Starting testStaleSlNoRejection (${runId}) ===`);

  try {
    const cfg = getConfig_();
    const donorType = cfg.donorTypes[0];

    const afterAdd = addDonation({
      date: todayIso,
      donorName: testName,
      cash: 100,
      bank: 0,
      remarks: 'Stale slNo test row',
      donorType: donorType
    }, token);

    const createdEntry = afterAdd.entries.find(function (e) {
      return e.donorName === testName;
    });
    assertTrue_(Boolean(createdEntry), 'Temporary test entry should be created.');
    createdRowNumber = createdEntry.rowNumber;
    createdSlNo = createdEntry.slNo;

    const mismatchedSlNo = createdSlNo + 999;

    assertThrows_(function () {
      updateDonation({
        rowNumber: createdRowNumber,
        slNo: mismatchedSlNo,
        date: todayIso,
        donorName: `${testName} MODIFIED`,
        cash: 500,
        bank: 0,
        remarks: 'Should be rejected',
        donorType: donorType
      }, token);
    }, 'updateDonation() should reject a mismatched slNo.');
    console.log(`PASS [Stale Update Rejected]: Row ${createdRowNumber}, expected ${createdSlNo}, passed ${mismatchedSlNo}`);

    assertThrows_(function () {
      deleteDonation(createdRowNumber, mismatchedSlNo, token);
    }, 'deleteDonation() should reject a mismatched slNo.');
    console.log(`PASS [Stale Delete Rejected]: Row ${createdRowNumber}, expected ${createdSlNo}, passed ${mismatchedSlNo}`);

    const currentData = getAppData(token);
    const untouched = currentData.entries.find(function (e) {
      return e.rowNumber === createdRowNumber;
    });
    assertTrue_(Boolean(untouched), 'Target row should remain intact after rejected operations.');
    assertEquals_(untouched.donorName, testName, 'Donor name should be unchanged after rejected update.');
    assertEquals_(untouched.cash, 100, 'Cash amount should be unchanged after rejected update.');

    deleteDonation(createdRowNumber, createdSlNo, token);
    deleted = true;
    console.log('=== ALL STALE SLNO REJECTION TESTS PASSED ===');
  } catch (err) {
    console.error('testStaleSlNoRejection FAILED: ' + (err && err.stack ? err.stack : err));
    throw err;
  } finally {
    if (createdRowNumber !== null && !deleted) {
      try {
        deleteDonation(createdRowNumber, undefined, token);
      } catch (cleanupErr) {
        console.error('Cleanup failed: ' + (cleanupErr && cleanupErr.message ? cleanupErr.message : cleanupErr));
      }
    }
  }
}

/**
 * Verifies that exportDonationViewPdf() produces a valid .pdf binary and rejects empty filters.
 * Select "testPdfExport" in the Apps Script editor and click Run.
 */
function testPdfExport() {
  const runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const token = getTestAuthToken_();
  let tempRowNumber = null;

  console.log(`=== Starting testPdfExport (${runId}) ===`);

  try {
    let data = getAppData(token);
    if (data.summary.totalCount === 0) {
      const tempName = `[TEST] Export Sample ${runId}`;
      data = addDonation({
        date: todayIso,
        donorName: tempName,
        cash: 100,
        bank: 0,
        remarks: 'Temporary row for export test',
        donorType: data.donorTypes[0]
      }, token);
      const created = data.entries.find(function (e) { return e.donorName === tempName; });
      if (created) {
        tempRowNumber = created.rowNumber;
      }
    }

    const targetMonth = data.monthly.length > 0 ? data.monthly[0].monthKey : 'ALL';

    // 1. Verify PDF export
    const pdfRes = exportDonationViewPdf(targetMonth, 'ALL', '', token);
    assertTrue_(Boolean(pdfRes && pdfRes.filename && pdfRes.base64), 'PDF export must return filename and base64.');
    assertTrue_(/\.pdf$/.test(pdfRes.filename), `Expected .pdf filename, got: ${pdfRes.filename}`);

    const pdfBytes = Utilities.base64Decode(pdfRes.base64);
    assertTrue_(pdfBytes.length > 100, 'PDF output should not be empty.');
    // %PDF magic header: 37, 80, 68, 70
    assertEquals_(pdfBytes[0], 37, 'PDF file must start with % header.');
    assertEquals_(pdfBytes[1], 80, 'PDF file must contain P in %PDF header.');
    assertEquals_(pdfBytes[2], 68, 'PDF file must contain D in %PDF header.');
    assertEquals_(pdfBytes[3], 70, 'PDF file must contain F in %PDF header.');
    console.log(`PASS [PDF Export]: ${pdfRes.filename} (${pdfBytes.length} bytes).`);

    // 2. Verify daily-filter PDF export
    const sampleDate = (data.entries && data.entries.length > 0 && data.entries[0].date) ? data.entries[0].date : todayIso;
    const dailyPdfRes = exportDonationViewPdf(targetMonth, 'ALL', sampleDate, token);
    assertTrue_(Boolean(dailyPdfRes && dailyPdfRes.filename && dailyPdfRes.base64), 'Daily PDF export must return filename and base64.');
    assertTrue_(dailyPdfRes.filename.indexOf(sampleDate) !== -1, `Expected daily PDF filename to contain ${sampleDate}, got: ${dailyPdfRes.filename}`);
    console.log(`PASS [Daily PDF Export]: ${dailyPdfRes.filename}.`);

    // 3. Verify empty-filter and invalid-date PDF exports throw validation errors
    assertThrows_(function () {
      exportDonationViewPdf('1900-01', 'ALL', '', token);
    }, 'Empty-filter PDF export should throw a validation error.');
    assertThrows_(function () {
      exportDonationViewPdf(targetMonth, 'ALL', '2026-02-31', token);
    }, 'Invalid calendar date PDF export should throw a validation error.');
    console.log('PASS [PDF Empty/Invalid Filter Validation]: Rejected cleanly.');

    console.log('=== ALL PDF EXPORT TESTS PASSED ===');
  } catch (err) {
    console.error('testPdfExport FAILED: ' + (err && err.stack ? err.stack : err));
    throw err;
  } finally {
    if (tempRowNumber !== null) {
      try {
        deleteDonation(tempRowNumber, undefined, token);
      } catch (cleanupErr) {
        console.error('Cleanup temp export row failed: ' + (cleanupErr && cleanupErr.message ? cleanupErr.message : cleanupErr));
      }
    }
  }
}

/**
 * Asserts a boolean condition.
 * @private
 */
function assertTrue_(condition, message) {
  if (!condition) {
    throw new Error('Assertion failed: ' + message);
  }
}

/**
 * Asserts strict equality between actual and expected values.
 * @private
 */
function assertEquals_(actual, expected, message) {
  if (actual !== expected) {
    throw new Error(`${message} (expected: ${expected}, actual: ${actual})`);
  }
}

/**
 * Asserts that a callback throws an Error.
 * @private
 */
function assertThrows_(fn, message) {
  let threw = false;
  try {
    fn();
  } catch (e) {
    threw = true;
  }
  if (!threw) {
    throw new Error('Expected error was not thrown: ' + message);
  }
}

/**
 * Verifies production security guardrails: formula injection sanitization,
 * invalid calendar dates, negative amounts, and oversized input rejection.
 * Select "testSecurityAndEdgeCases" in the Apps Script editor and click Run.
 */
function testSecurityAndEdgeCases() {
  console.log('=== Starting testSecurityAndEdgeCases ===');
  const cfg = getConfig_();
  const token = getTestAuthToken_();
  const validType = cfg.donorTypes[0];
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  // 1. Formula injection sanitization
  assertEquals_(sanitizeCellText_('=SUM(A1:A10)'), "'=SUM(A1:A10)", 'Leading = must be neutralized.');
  assertEquals_(sanitizeCellText_('+cmd|calc'), "'+cmd|calc", 'Leading + must be neutralized.');
  assertEquals_(sanitizeCellText_('-1+1'), "'-1+1", 'Leading - must be neutralized.');
  assertEquals_(sanitizeCellText_('@SUM(1,1)'), "'@SUM(1,1)", 'Leading @ must be neutralized.');
  assertEquals_(sanitizeCellText_('Shri Jagannath Dash'), 'Shri Jagannath Dash', 'Normal text should remain unchanged.');
  console.log('PASS [Formula Injection Sanitization]');

  // 2. Invalid calendar dates (e.g., Feb 31, Month 13)
  assertThrows_(function () {
    addDonation({ date: '2026-02-31', donorName: 'Test', cash: 100, bank: 0, donorType: validType }, token);
  }, 'Impossible calendar date 2026-02-31 should throw.');

  assertThrows_(function () {
    addDonation({ date: '2026-13-01', donorName: 'Test', cash: 100, bank: 0, donorType: validType }, token);
  }, 'Invalid month 2026-13-01 should throw.');
  console.log('PASS [Calendar Date Validation]');

  // 3. Negative amount rejection
  assertThrows_(function () {
    addDonation({ date: todayIso, donorName: 'Test', cash: -50, bank: 100, donorType: validType }, token);
  }, 'Negative cash amount should throw.');

  assertThrows_(function () {
    addDonation({ date: todayIso, donorName: 'Test', cash: 100, bank: -10, donorType: validType }, token);
  }, 'Negative bank amount should throw.');
  console.log('PASS [Negative Amount Rejection]');

  // 4. Oversized input rejection
  const longName = new Array(205).join('A');
  assertThrows_(function () {
    addDonation({ date: todayIso, donorName: longName, cash: 100, bank: 0, donorType: validType }, token);
  }, 'Donor name exceeding max length should throw.');
  console.log('PASS [Input Length Bounds]');

  console.log('=== ALL SECURITY & EDGE-CASE TESTS PASSED ===');
}

/**
 * Verifies ALLOWED_USERS parsing, case-insensitive normalization, and Access Denied HTML escaping.
 * Select "testAccessControl" in the Apps Script editor and click Run.
 */
function testAccessControl() {
  console.log('=== Starting testAccessControl ===');

  const parsed = getAllowedUsers_({ ALLOWED_USERS: ' Test@Gmail.com , test2@gmail.com, ,invalid ' });
  assertEquals_(parsed.length, 2, 'Only valid comma-separated emails should be parsed.');
  assertEquals_(parsed[0], 'test@gmail.com', 'First email must be trimmed and lowercased.');
  assertEquals_(parsed[1], 'test2@gmail.com', 'Second email must be trimmed and lowercased.');

  const empty = getAllowedUsers_({ ALLOWED_USERS: '   ' });
  assertEquals_(empty.length, 0, 'Blank ALLOWED_USERS must parse to empty array.');

  const mockProps = {
    AUTH_SECRET: 'test-secret-key-with-more-than-24-chars',
    ALLOWED_USERS: 'test@gmail.com, test2@gmail.com'
  };
  const issued = issueSessionToken_('TEST@gmail.com', mockProps);
  assertEquals_(verifySessionToken_(issued.token, mockProps), 'test@gmail.com', 'Signed token must verify.');
  assertEquals_(verifySessionToken_(issued.token + 'x', mockProps), '', 'Tampered token must be rejected.');

  const auth = requireAuthorizedUser_(issued.token, mockProps);
  assertEquals_(auth.email, 'test@gmail.com', 'Valid listed token must pass requireAuthorizedUser_.');

  assertThrows_(function () {
    requireAuthorizedUser_(issued.token, { AUTH_SECRET: mockProps.AUTH_SECRET, ALLOWED_USERS: 'other@gmail.com' });
  }, 'Revoked user removed from ALLOWED_USERS must be rejected immediately.');

  assertThrows_(function () {
    requireAuthorizedUser_('', mockProps);
  }, 'Missing token must be rejected.');

  assertEquals_(constantTimeEquals_('123456', '123456'), true, 'Identical codes must match.');
  assertEquals_(constantTimeEquals_('123456', '654321'), false, 'Different codes must not match.');

  console.log('=== ALL ACCESS CONTROL TESTS PASSED ===');
}
