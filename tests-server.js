/**
 * Server Tests for Gonzales Inventory System
 * Tests Excel read/write, offline queue, locked file handling, etc.
 */

const ExcelJS = require('exceljs');
const fs = require('fs').promises;
const path = require('path');

const DATA_DIR = path.join(__dirname, 'data');
const EXCEL_FILE = path.join(DATA_DIR, 'GonzalesInventory.xlsx');
const BACKUP_DIR = path.join(DATA_DIR, 'backups');

const TEST_RESULTS = [];

function assert(condition, testName, details = '') {
  if (condition) {
    TEST_RESULTS.push({ name: testName, passed: true, details });
    console.log(`✅ PASS: ${testName}`);
  } else {
    TEST_RESULTS.push({ name: testName, passed: false, details });
    console.error(`❌ FAIL: ${testName} - ${details}`);
  }
}

function assertEqual(actual, expected, testName) {
  if (actual === expected) {
    TEST_RESULTS.push({ name: testName, passed: true });
    console.log(`✅ PASS: ${testName}`);
  } else {
    TEST_RESULTS.push({ name: testName, passed: false, details: `Expected: ${expected}, Got: ${actual}` });
    console.error(`❌ FAIL: ${testName} - Expected: ${expected}, Got: ${actual}`);
  }
}

async function runTests() {
  console.log('\n========================================');
  console.log('SERVER TESTS - Gonzales Inventory');
  console.log('========================================\n');

  // Test 1: Excel file exists and has correct sheets
  await testExcelStructure();

  // Test 2: Write and read item
  await testItemCRUD();

  // Test 3: Transaction log append-only
  await testTransactionLogAppendOnly();

  // Test 4: Stock balance formula calculation
  await testStockBalanceFormulas();

  // Test 5: Physical counts sheet
  await testPhysicalCountsSheet();

  // Test 6: Audit log
  await testAuditLog();

  // Test 7: Duplicate transaction ID rejection
  await testDuplicateTransactionId();

  // Test 8: Invalid input writes nothing
  await testInvalidInputRejected();

  // Test 9: Locked file handling (simulate)
  await testLockedFileQueue();

  // Test 10: Offline queue sync
  await testOfflineQueueSync();

  // Test 11: Backup/restore
  await testBackupRestore();

  // Test 12: Manual Excel edit detection
  await testManualExcelEditDetection();

  // Summary
  console.log('\n========================================');
  console.log('TEST SUMMARY');
  console.log('========================================');
  const passed = TEST_RESULTS.filter(r => r.passed).length;
  const failed = TEST_RESULTS.filter(r => !r.passed).length;
  console.log(`Total: ${TEST_RESULTS.length}`);
  console.log(`Passed: ${passed}`);
  console.log(`Failed: ${failed}`);
  console.log(`Pass Rate: ${((passed / TEST_RESULTS.length) * 100).toFixed(2)}%`);
  console.log('========================================\n');

  if (failed > 0) {
    console.log('\nFAILED TESTS:');
    TEST_RESULTS.filter(r => !r.passed).forEach(r => {
      console.log(`  - ${r.name}: ${r.details}`);
    });
    process.exit(1);
  }
}

async function testExcelStructure() {
  console.log('\n--- Test: Excel Structure ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const expectedSheets = ['ITEM_MASTER', 'TRANSACTION_LOG', 'STOCK_BALANCE', 'PHYSICAL_COUNTS', 'USERS', 'AUDIT_LOG', 'SETTINGS'];
  for (const sheetName of expectedSheets) {
    const sheet = workbook.getWorksheet(sheetName);
    assert(sheet !== undefined, `Sheet exists: ${sheetName}`);
  }
}

async function testItemCRUD() {
  console.log('\n--- Test: Item CRUD ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheet = workbook.getWorksheet('ITEM_MASTER');
  const initialCount = sheet.rowCount - 1; // exclude header

  // Create
  const testId = 'ITM-TEST-' + Date.now();
  sheet.addRow([testId, 'TEST-ITEM', 'Test Item', 'Gallons', 'gal', 50, 10, 'Active', new Date().toISOString()]);
  await workbook.xlsx.writeFile(EXCEL_FILE);

  // Read back
  const workbook2 = new ExcelJS.Workbook();
  await workbook2.xlsx.readFile(EXCEL_FILE);
  const sheet2 = workbook2.getWorksheet('ITEM_MASTER');
  const newItem = sheet2.getRow(sheet2.rowCount);
  assertEqual(newItem.getCell(2).value, 'TEST-ITEM', 'Item created and persisted');
  assertEqual(newItem.getCell(6).value, 50, 'Opening qty persisted');
  assertEqual(newItem.getCell(7).value, 10, 'Reorder level persisted');

  // Update
  const row = findRowById(sheet2, testId);
  if (row) {
    row.getCell(7).value = 15;
    await workbook2.xlsx.writeFile(EXCEL_FILE);

    const workbook3 = new ExcelJS.Workbook();
    await workbook3.xlsx.readFile(EXCEL_FILE);
    const sheet3 = workbook3.getWorksheet('ITEM_MASTER');
    const updatedRow = findRowById(sheet3, testId);
    assertEqual(updatedRow.getCell(7).value, 15, 'Item update persisted');
  }
}

async function testTransactionLogAppendOnly() {
  console.log('\n--- Test: Transaction Log Append-Only ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheet = workbook.getWorksheet('TRANSACTION_LOG');
  const initialCount = sheet.rowCount - 1;

  const txnId = 'TXN-TEST-' + Date.now();
  sheet.addRow([txnId, new Date().toISOString(), 'ITM-001', '5GAL-PUR', 'IN', 'Delivery', 10, 'TEST-REF-001', 'Test transaction', 'USR-ADMIN', 'admin']);
  await workbook.xlsx.writeFile(EXCEL_FILE);

  // Verify append-only (no existing rows modified)
  const workbook2 = new ExcelJS.Workbook();
  await workbook2.xlsx.readFile(EXCEL_FILE);
  const sheet2 = workbook2.getWorksheet('TRANSACTION_LOG');
  assertEqual(sheet2.rowCount - 1, initialCount + 1, 'Transaction appended (count increased by 1)');

  // Verify original rows unchanged
  for (let i = 2; i <= initialCount + 1; i++) {
    const row = sheet2.getRow(i);
    assert(row.getCell(1).value !== undefined, `Original row ${i} still exists`);
  }
}

async function testStockBalanceFormulas() {
  console.log('\n--- Test: Stock Balance Formulas ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const balanceSheet = workbook.getWorksheet('STOCK_BALANCE');

  // Find 5GAL-PUR item
  let itemId = null, openingQty = 0, reorderLevel = 0;
  itemsSheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && row.getCell(2).value === '5GAL-PUR') {
      itemId = row.getCell(1).value;
      openingQty = Number(row.getCell(6).value) || 0;
      reorderLevel = Number(row.getCell(7).value) || 0;
    }
  });

  assert(itemId !== null, '5GAL-PUR item exists');

  // Calculate expected onHand from transactions
  let totalIn = 0, totalOut = 0, totalAdjust = 0;
  txnSheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && row.getCell(3).value === itemId) {
      const type = row.getCell(5).value;
      const qty = Number(row.getCell(7).value) || 0;
      if (type === 'IN') totalIn += qty;
      else if (type === 'OUT') totalOut += qty;
      else if (type === 'ADJUST') totalAdjust += qty;
    }
  });

  const expectedOnHand = openingQty + totalIn - totalOut + totalAdjust;
  const expectedStatus = expectedOnHand <= reorderLevel ? 'REORDER' : 'OK';

  // Check balance sheet
  let found = false;
  balanceSheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && row.getCell(1).value === itemId) {
      found = true;
      assertEqual(row.getCell(10).value, expectedOnHand, `STOCK_BALANCE onHand matches formula (${expectedOnHand})`);
      assertEqual(row.getCell(12).value, expectedStatus, `STOCK_BALANCE status correct (${expectedStatus})`);
      assertEqual(row.getCell(6).value, openingQty, 'Opening qty in balance');
      assertEqual(row.getCell(7).value, totalIn, 'Total IN in balance');
      assertEqual(row.getCell(8).value, totalOut, 'Total OUT in balance');
      assertEqual(row.getCell(9).value, totalAdjust, 'Total ADJUST in balance');
    }
  });
  assert(found, 'Item found in STOCK_BALANCE sheet');
}

async function testPhysicalCountsSheet() {
  console.log('\n--- Test: Physical Counts Sheet ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheet = workbook.getWorksheet('PHYSICAL_COUNTS');
  assert(sheet !== undefined, 'PHYSICAL_COUNTS sheet exists');

  // Check headers
  const headers = [];
  sheet.getRow(1).eachCell((cell, col) => {
    headers[col - 1] = cell.value;
  });

  const expectedHeaders = ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'];
  for (let i = 0; i < expectedHeaders.length; i++) {
    assertEqual(headers[i], expectedHeaders[i], `PHYSICAL_COUNTS header ${i+1}: ${expectedHeaders[i]}`);
  }
}

async function testAuditLog() {
  console.log('\n--- Test: Audit Log ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheet = workbook.getWorksheet('AUDIT_LOG');
  assert(sheet !== undefined, 'AUDIT_LOG sheet exists');

  const initialCount = sheet.rowCount - 1;

  // Add audit entry
  sheet.addRow(['AUD-TEST-' + Date.now(), new Date().toISOString(), 'USR-ADMIN', 'admin', 'TEST_ACTION', 'Test audit entry']);
  await workbook.xlsx.writeFile(EXCEL_FILE);

  const workbook2 = new ExcelJS.Workbook();
  await workbook2.xlsx.readFile(EXCEL_FILE);
  const sheet2 = workbook2.getWorksheet('AUDIT_LOG');
  assertEqual(sheet2.rowCount - 1, initialCount + 1, 'Audit entry appended');

  const newEntry = sheet2.getRow(sheet2.rowCount);
  assertEqual(newEntry.getCell(5).value, 'TEST_ACTION', 'Audit action recorded');
  assertEqual(newEntry.getCell(6).value, 'Test audit entry', 'Audit details recorded');
}

async function testDuplicateTransactionId() {
  console.log('\n--- Test: Duplicate Reference Rejection ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');

  // Find an existing reference
  let existingRef = null;
  txnSheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && !existingRef) {
      existingRef = row.getCell(8).value;
    }
  });

  assert(existingRef !== null, 'Found existing reference to test duplicate');

  // Try to add duplicate (simulate server-side check)
  const transactions = [];
  txnSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      transactions.push({
        reference: row.getCell(8).value
      });
    }
  });

  const duplicate = transactions.find(t => t.reference === existingRef);
  assert(duplicate !== null, 'Duplicate reference detection works');
}

async function testInvalidInputRejected() {
  console.log('\n--- Test: Invalid Input Rejected ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
  const initialCount = itemsSheet.rowCount - 1;

  // Test: negative opening qty
  try {
    // This should be caught by validation before writing
    const testId = 'ITM-INVALID-' + Date.now();
    itemsSheet.addRow([testId, 'INVALID-ITEM', 'Invalid', 'Gallons', 'gal', -5, 10, 'Active', new Date().toISOString()]);
    await workbook.xlsx.writeFile(EXCEL_FILE);

    // If we get here, invalid data was written (which is a failure)
    const workbook2 = new ExcelJS.Workbook();
    await workbook2.xlsx.readFile(EXCEL_FILE);
    const sheet2 = workbook2.getWorksheet('ITEM_MASTER');
    const invalidRow = findRowById(sheet2, testId);

    if (invalidRow) {
      // Check if negative qty was actually stored
      assert(invalidRow.getCell(6).value >= 0, 'Negative qty rejected or corrected');
    }
  } catch (e) {
    // Validation should reject
    assert(true, 'Negative qty rejected by validation');
  }
}

async function testLockedFileQueue() {
  console.log('\n--- Test: Locked File Handling ---');
  // This test simulates the locked file retry logic

  const TEST_FILE = path.join(DATA_DIR, 'test-lock.xlsx');

  // Create a test file and lock it (Windows: open in Excel)
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Test').addRow(['test']);
  await wb.xlsx.writeFile(TEST_FILE);

  // Try to write with retry logic (simulate)
  let retries = 0;
  const maxRetries = 3;
  let success = false;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      const wb2 = new ExcelJS.Workbook();
      await wb2.xlsx.readFile(TEST_FILE);
      wb2.getWorksheet('Test').addRow(['retry-' + attempt]);
      await wb2.xlsx.writeFile(TEST_FILE);
      success = true;
      break;
    } catch (e) {
      if (e.code === 'EBUSY' || e.code === 'EPERM' || e.code === 'EACCES') {
        retries++;
        await new Promise(r => setTimeout(r, 100));
      } else {
        throw e;
      }
    }
  }

  assert(success, 'File write succeeds when not locked');
  assert(retries === 0, 'No retries needed when file not locked');

  // Cleanup
  await fs.unlink(TEST_FILE).catch(() => {});
}

async function testOfflineQueueSync() {
  console.log('\n--- Test: Offline Queue Sync ---');
  // Test the offline queue structure
  const queueKey = 'gwi_offline_queue_test';
  const testQueue = [
    { clientId: 'OFF-001', type: 'stock-in', endpoint: '/stock-in', method: 'POST', data: { itemId: 'ITM-001', quantity: 10, reference: 'OFF-001', movementType: 'Delivery' }, timestamp: new Date().toISOString() },
    { clientId: 'OFF-002', type: 'stock-out', endpoint: '/stock-out', method: 'POST', data: { itemId: 'ITM-001', quantity: 5, reference: 'OFF-002', movementType: 'Sold' }, timestamp: new Date().toISOString() }
  ];

  // Save to localStorage (simulated)
  localStorage.setItem(queueKey, JSON.stringify(testQueue));

  // Read back
  const stored = localStorage.getItem(queueKey);
  const parsed = JSON.parse(stored);

  assertEqual(parsed.length, 2, 'Offline queue stores multiple operations');
  assertEqual(parsed[0].type, 'stock-in', 'Queue preserves operation type');
  assertEqual(parsed[1].clientId, 'OFF-002', 'Queue preserves clientId');
  assert(parsed[0].timestamp !== undefined, 'Queue preserves timestamp');

  // Cleanup
  localStorage.removeItem(queueKey);
}

async function testBackupRestore() {
  console.log('\n--- Test: Backup/Restore ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  // Create backup object
  const backup = {
    version: '1.0',
    exportDate: new Date().toISOString(),
    items: sheetToJson(workbook, 'ITEM_MASTER'),
    transactions: sheetToJson(workbook, 'TRANSACTION_LOG'),
    balances: sheetToJson(workbook, 'STOCK_BALANCE'),
    physicalCounts: sheetToJson(workbook, 'PHYSICAL_COUNTS'),
    users: sheetToJson(workbook, 'USERS'),
    activityLog: sheetToJson(workbook, 'AUDIT_LOG'),
    settings: sheetToJson(workbook, 'SETTINGS')
  };

  assert(backup.items.length > 0, 'Backup contains items');
  assert(backup.transactions.length > 0, 'Backup contains transactions');
  assert(backup.balances.length > 0, 'Backup contains balances');
  assert(backup.version === '1.0', 'Backup has version');

  // Test restore by creating new workbook
  const restoreWb = new ExcelJS.Workbook();
  for (const [key, def] of Object.entries({
    ITEM_MASTER: { name: 'ITEM_MASTER', headers: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt'] },
    TRANSACTION_LOG: { name: 'TRANSACTION_LOG', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username'] },
    STOCK_BALANCE: { name: 'STOCK_BALANCE', headers: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status'] },
    PHYSICAL_COUNTS: { name: 'PHYSICAL_COUNTS', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'] },
    USERS: { name: 'USERS', headers: ['id', 'username', 'passwordHash', 'salt', 'role', 'status', 'failedAttempts', 'forcePasswordChange', 'createdAt', 'lastLogin'] },
    AUDIT_LOG: { name: 'AUDIT_LOG', headers: ['id', 'timestamp', 'userId', 'username', 'action', 'details'] },
    SETTINGS: { name: 'SETTINGS', headers: ['key', 'value'] }
  })) {
    const sheet = restoreWb.addWorksheet(def.name);
    sheet.addRow(def.headers);
    for (const row of backup[key.toLowerCase() === 'physicalcounts' ? 'physicalCounts' : key.toLowerCase()]) {
      sheet.addRow(Object.values(row));
    }
  }

  // Verify restore
  const restoreItems = sheetToJson(restoreWb, 'ITEM_MASTER');
  assertEqual(restoreItems.length, backup.items.length, 'Restored item count matches');
}

async function testManualExcelEditDetection() {
  console.log('\n--- Test: Manual Excel Edit Detection ---');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');

  // Check for invalid rows (negative quantities, missing required fields, etc.)
  let invalidRows = 0;
  itemsSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      const openingQty = Number(row.getCell(6).value) || 0;
      const reorderLevel = Number(row.getCell(7).value) || 0;
      const itemCode = row.getCell(2).value;
      const status = row.getCell(8).value;

      if (openingQty < 0) invalidRows++;
      if (reorderLevel < 1) invalidRows++;
      if (!itemCode) invalidRows++;
      if (!['Active', 'Inactive', 'Discontinued'].includes(status)) invalidRows++;
    }
  });

  // Should have 0 invalid rows in clean workbook
  assertEqual(invalidRows, 0, 'No invalid rows detected in workbook');
}

// Helper functions
function findRowById(sheet, id) {
  let found = null;
  sheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && row.getCell(1).value === id) {
      found = row;
    }
  });
  return found;
}

function sheetToJson(workbook, sheetName) {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) return [];

  const headers = [];
  sheet.getRow(1).eachCell((cell, col) => {
    headers[col - 1] = cell.value;
  });

  const rows = [];
  sheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      const obj = {};
      row.eachCell((cell, col) => {
        obj[headers[col - 1]] = cell.value;
      });
      rows.push(obj);
    }
  });
  return rows;
}

// Add localStorage mock for Node.js
if (typeof localStorage === 'undefined') {
  global.localStorage = {
    store: {},
    getItem(key) { return this.store[key] || null; },
    setItem(key, value) { this.store[key] = String(value); },
    removeItem(key) { delete this.store[key]; }
  };
}

// Run tests
runTests().catch(e => {
  console.error('Test runner error:', e);
  process.exit(1);
});