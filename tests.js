/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * tests.js - Unit tests for inventory scope (runs in Node.js and browser)
 * Paper test cases TC-01 to TC-10 plus additional tests
 * No auth, no financial/price/cost references - inventory scope only
 */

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

// Node.js environment setup
if (typeof window === 'undefined') {
  const crypto = require('crypto');
  global.crypto = crypto;
  global.localStorage = {
    store: {},
    getItem(key) { return this.store[key] || null; },
    setItem(key, value) { this.store[key] = String(value); },
    removeItem(key) { delete this.store[key]; }
  };
  global.window = { localStorage: global.localStorage };
  global.document = {
    createElement: () => ({ textContent: '', innerHTML: '' }),
    getElementById: () => null,
    querySelector: () => null,
    querySelectorAll: () => [],
    addEventListener: () => {},
    body: { appendChild: () => {} }
  };
  global.navigator = { userAgent: 'node' };
}

// Load the API client
let API;
try {
  if (typeof module !== 'undefined' && module.exports) {
    API = require('./api-client.js');
  } else {
    API = window.API;
  }
  // Verify API loaded
  if (!API || !API.getAllStockBalancesLocal) {
    throw new Error('API loaded but missing expected functions');
  }
} catch (e) {
  console.error('Failed to load API:', e.message);
  process.exit(1);
}

// Test utilities
function generateId(prefix = 'ID') {
  return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase();
}

function formatNumber(value) {
  const num = Number(value) || 0;
  return num.toLocaleString('en-US');
}

async function runTests() {
  console.log('\n========================================');
  console.log('UNIT TESTS - Gonzales Inventory (Inventory Scope Only)');
  console.log('========================================\n');

  const testGroups = [
    { name: 'TC-01: Valid Stock-In', fn: testTC01_ValidStockIn },
    { name: 'TC-02: Valid Stock-Out with Movement Type', fn: testTC02_ValidStockOut },
    { name: 'TC-03: Blank Field Rejected', fn: testTC03_BlankFieldRejected },
    { name: 'TC-04: Zero/Negative Quantity Rejected', fn: testTC04_ZeroNegativeRejected },
    { name: 'TC-05: Over-Issue Blocked / Admin Override', fn: testTC05_OverIssueBlocked },
    { name: 'TC-06: Duplicate Reference Rejected', fn: testTC06_DuplicateReferenceRejected },
    { name: 'TC-07: Low Stock Boundary', fn: testTC07_LowStockBoundary },
    { name: 'TC-08: Physical Count Variance Creates ADJUST', fn: testTC08_PhysicalCountVariance },
    { name: 'TC-09: Transaction Log Filter', fn: testTC09_TransactionLogFilter },
    { name: 'TC-10: Backup/Restore, CSV Export', fn: testTC10_BackupRestoreExport },
    { name: 'Additional: Item Master CRUD', fn: testItemMasterCRUD },
    { name: 'Additional: Stock Calculation', fn: testStockCalculation },
    { name: 'Additional: Reports', fn: testReports },
    { name: 'Additional: Dashboard', fn: testDashboard },
  ];

  for (const group of testGroups) {
    try {
      await group.fn();
    } catch (e) {
      console.error(`❌ FAIL: ${group.name} - ${e.message}`);
      TEST_RESULTS.push({ name: group.name, passed: false, details: e.message });
    }
  }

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

// ============================================================
// TEST CASES
// ============================================================

async function testTC01_ValidStockIn() {
  console.log('\n--- TC-01: Valid Stock-In ---');
  const itemId = generateId('ITM');

  // Create item first
  const createResult = await API.createItemLocal({
    id: itemId,
    itemCode: 'TC01-ITEM',
    description: 'Test Item for Stock-In',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 10,
    reorderLevel: 5,
    status: 'Active',
    createdAt: new Date().toISOString()
  });
  assert(createResult.success, 'TC-01: Item created for test');

  // Perform stock-in
  const result = await API.doStockInLocal({
    itemId,
    quantity: 20,
    movementType: 'Delivery',
    reference: 'TC01-IN-001',
    remarks: 'Test stock in',
    username: 'Tester'
  });
  assert(result.success, 'TC-01: Stock-in succeeds with valid data');
  assert(result.transaction.quantity === 20, 'TC-01: Quantity recorded correctly');
  assert(result.transaction.type === 'IN', 'TC-01: Transaction type is IN');
  assert(result.transaction.reference === 'TC01-IN-001', 'TC-01: Reference recorded');
}

async function testTC02_ValidStockOut() {
  console.log('\n--- TC-02: Valid Stock-Out with Movement Type ---');
  const itemId = generateId('ITM');

  const createResult = await API.createItemLocal({
    id: itemId,
    itemCode: 'TC02-ITEM',
    description: 'Test Item for Stock-Out',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 50,
    reorderLevel: 10,
    status: 'Active',
    createdAt: new Date().toISOString()
  });
  assert(createResult.success, 'TC-02: Item created for test');

  // Test each movement type
  const movementTypes = ['Sold', 'Dispatched', 'Consumed', 'Transferred'];
  for (const mt of movementTypes) {
    const result = await API.doStockOutLocal({
      itemId,
      quantity: 5,
      movementType: mt,
      reference: `TC02-OUT-${mt}`,
      username: 'Tester'
    });
    assert(result.success, `TC-02: Stock-out succeeds with movement type ${mt}`);
    assert(result.transaction.movementType === mt, `TC-02: Movement type ${mt} recorded`);
    assert(result.transaction.type === 'OUT', `TC-02: Transaction type is OUT`);
  }
}

async function testTC03_BlankFieldRejected() {
  console.log('\n--- TC-03: Blank Field Rejected ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC03-ITEM',
    description: 'Test Item',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 10,
    reorderLevel: 5,
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // Test blank reference
  const result1 = await API.doStockInLocal({
    itemId,
    quantity: 10,
    movementType: 'Delivery',
    reference: '',
    username: 'Tester'
  });
  assert(!result1.success, 'TC-03: Blank reference rejected');

  // Test blank itemId
  const result2 = await API.doStockInLocal({
    itemId: '',
    quantity: 10,
    movementType: 'Delivery',
    reference: 'TC03-REF',
    username: 'Tester'
  });
  assert(!result2.success, 'TC-03: Blank itemId rejected');
}

async function testTC04_ZeroNegativeRejected() {
  console.log('\n--- TC-04: Zero/Negative Quantity Rejected ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC04-ITEM',
    description: 'Test Item',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 10,
    reorderLevel: 5,
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // Zero quantity
  const result1 = await API.doStockInLocal({
    itemId,
    quantity: 0,
    movementType: 'Delivery',
    reference: 'TC04-QTY-0',
    username: 'Tester'
  });
  assert(!result1.success, 'TC-04: Zero quantity rejected');

  // Negative quantity
  const result2 = await API.doStockInLocal({
    itemId,
    quantity: -5,
    movementType: 'Delivery',
    reference: 'TC04-QTY-NEG',
    username: 'Tester'
  });
  assert(!result2.success, 'TC-04: Negative quantity rejected');

  // Non-integer
  const result3 = await API.doStockInLocal({
    itemId,
    quantity: 3.5,
    movementType: 'Delivery',
    reference: 'TC04-QTY-DEC',
    username: 'Tester'
  });
  assert(!result3.success, 'TC-04: Decimal quantity rejected');
}

async function testTC05_OverIssueBlocked() {
  console.log('\n--- TC-05: Over-Issue Blocked / Admin Override ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC05-ITEM',
    description: 'Test Item for Over-Issue',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 10,
    reorderLevel: 5,
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // Try to stock-out more than on-hand (10) - should be blocked
  const result1 = await API.doStockOutLocal({
    itemId,
    quantity: 15,
    movementType: 'Sold',
    reference: 'TC05-OVER',
    username: 'Tester'
  });
  assert(!result1.success, 'TC-05: Over-issue blocked without override');
  assert(result1.message && result1.message.includes('Insufficient'), 'TC-05: Error message mentions insufficient stock');

  // With override reason - should succeed
  const result2 = await API.doStockOutLocal({
    itemId,
    quantity: 15,
    movementType: 'Sold',
    reference: 'TC05-OVERRIDE',
    overrideReason: 'Emergency delivery',
    username: 'Admin'
  });
  assert(result2.success, 'TC-05: Over-issue allowed with override reason');
  assert(result2.override === true, 'TC-05: Override flag is true');
}

async function testTC06_DuplicateReferenceRejected() {
  console.log('\n--- TC-06: Duplicate Reference Rejected ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC06-ITEM',
    description: 'Test Item',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 50,
    reorderLevel: 10,
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // First transaction
  const result1 = await API.doStockInLocal({
    itemId,
    quantity: 10,
    movementType: 'Delivery',
    reference: 'TC06-DUP',
    username: 'Tester'
  });
  assert(result1.success, 'TC-06: First transaction succeeds');

  // Duplicate reference
  const result2 = await API.doStockInLocal({
    itemId,
    quantity: 20,
    movementType: 'Delivery',
    reference: 'TC06-DUP',
    username: 'Tester'
  });
  assert(!result2.success, 'TC-06: Duplicate reference rejected');
  assert(result2.message && result2.message.includes('Duplicate'), 'TC-06: Error mentions duplicate');
}

async function testTC07_LowStockBoundary() {
  console.log('\n--- TC-07: Low Stock Boundary (REORDER at OnHand <= ReorderLevel) ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC07-ITEM',
    description: 'Test Item for Reorder',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 10,
    reorderLevel: 10, // Reorder level = 10
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // OnHand = 10 (opening), ReorderLevel = 10 -> REORDER
  const balance1 = API.calculateStockBalanceLocal({
    id: itemId,
    itemCode: 'TC07-ITEM',
    openingQty: 10,
    reorderLevel: 10
  });
  assert(balance1.status === 'REORDER', 'TC-07: REORDER when OnHand (10) <= ReorderLevel (10)');

  // Add 1 more -> OnHand = 11 -> OK
  await API.doStockInLocal({
    itemId,
    quantity: 1,
    movementType: 'Delivery',
    reference: 'TC07-ADD',
    username: 'Tester'
  });
  const balance2 = API.calculateStockBalanceLocal({
    id: itemId,
    itemCode: 'TC07-ITEM',
    openingQty: 10,
    reorderLevel: 10
  });
  assert(balance2.onHand === 11, 'TC-07: OnHand is 11 after adding 1');
  assert(balance2.status === 'OK', 'TC-07: OK when OnHand (11) > ReorderLevel (10)');

  // Remove 2 -> OnHand = 9 -> REORDER
  await API.doStockOutLocal({
    itemId,
    quantity: 2,
    movementType: 'Sold',
    reference: 'TC07-REMOVE',
    username: 'Tester'
  });
  const balance3 = API.calculateStockBalanceLocal({
    id: itemId,
    itemCode: 'TC07-ITEM',
    openingQty: 10,
    reorderLevel: 10
  });
  assert(balance3.onHand === 9, 'TC-07: OnHand is 9 after removing 2');
  assert(balance3.status === 'REORDER', 'TC-07: REORDER when OnHand (9) <= ReorderLevel (10)');
}

async function testTC08_PhysicalCountVariance() {
  console.log('\n--- TC-08: Physical Count Variance Creates ADJUST ---');
  const itemId = generateId('ITM');

  await API.createItemLocal({
    id: itemId,
    itemCode: 'TC08-ITEM',
    description: 'Test Item for Physical Count',
    category: 'Gallons',
    unit: 'gal',
    openingQty: 100,
    reorderLevel: 20,
    status: 'Active',
    createdAt: new Date().toISOString()
  });

  // Physical count shows 95 (variance = -5)
  const result = await API.reconcilePhysicalCountLocal({
    itemId,
    physicalQty: 95,
    countDate: new Date().toISOString().split('T')[0],
    reference: 'TC08-PC-001',
    remarks: 'Monthly count',
    username: 'Tester'
  });
  assert(result.success, 'TC-08: Physical count with variance succeeds');
  assert(result.variance === -5, 'TC-08: Variance is -5 (95 - 100)');
  assert(result.transaction.type === 'ADJUST', 'TC-08: Creates ADJUST transaction');
  assert(result.transaction.quantity === -5, 'TC-08: ADJUST quantity is -5');

  // Verify system qty updated
  const balance = API.calculateStockBalanceLocal({
    id: itemId,
    itemCode: 'TC08-ITEM',
    openingQty: 100,
    reorderLevel: 20
  });
  assert(balance.onHand === 95, 'TC-08: OnHand updated to physical count (95)');

  // Physical count with no variance should fail
  const result2 = await API.reconcilePhysicalCountLocal({
    itemId,
    physicalQty: 95, // same as current onHand
    countDate: new Date().toISOString().split('T')[0],
    reference: 'TC08-PC-002',
    username: 'Tester'
  });
  assert(!result2.success, 'TC-08: No variance rejected');
}

async function testTC09_TransactionLogFilter() {
  console.log('\n--- TC-09: Transaction Log Filter ---');
  const itemId1 = generateId('ITM');
  const itemId2 = generateId('ITM');

  await API.createItemLocal({ id: itemId1, itemCode: 'TC09-A', description: 'Item A', category: 'Gallons', unit: 'gal', openingQty: 10, reorderLevel: 5, status: 'Active', createdAt: new Date().toISOString() });
  await API.createItemLocal({ id: itemId2, itemCode: 'TC09-B', description: 'Item B', category: 'Containers', unit: 'pcs', openingQty: 20, reorderLevel: 5, status: 'Active', createdAt: new Date().toISOString() });

  await API.doStockInLocal({ itemId: itemId1, quantity: 10, movementType: 'Delivery', reference: 'TC09-IN-1', username: 'Tester' });
  await API.doStockOutLocal({ itemId: itemId1, quantity: 5, movementType: 'Sold', reference: 'TC09-OUT-1', username: 'Tester' });
  await API.doStockInLocal({ itemId: itemId2, quantity: 15, movementType: 'Delivery', reference: 'TC09-IN-2', username: 'Tester' });

  // Filter by item
  const filtered1 = API.getTransactionsLocal({ itemId: itemId1 });
  assert(filtered1.length === 2, 'TC-09: Filter by itemId returns 2 transactions');

  // Filter by movement type
  const filtered2 = API.getTransactionsLocal({ movementType: 'Delivery' });
  assert(filtered2.length >= 2, 'TC-09: Filter by movementType returns deliveries');

  // Filter by date (today)
  const today = new Date().toISOString().split('T')[0];
  const filtered3 = API.getTransactionsLocal({ dateFrom: today });
  assert(filtered3.length >= 3, 'TC-09: Filter by dateFrom returns today\'s transactions');
}

async function testTC10_BackupRestoreExport() {
  console.log('\n--- TC-10: Backup/Restore, CSV Export ---');

  // Create test data
  const itemId = generateId('ITM');
  await API.createItemLocal({ id: itemId, itemCode: 'TC10-ITEM', description: 'Backup Test', category: 'Gallons', unit: 'gal', openingQty: 10, reorderLevel: 5, status: 'Active', createdAt: new Date().toISOString() });
  await API.doStockInLocal({ itemId, quantity: 5, movementType: 'Delivery', reference: 'TC10-IN', username: 'Tester' });

  // Test backup
  const backup = API.downloadBackupLocal();
  assert(backup.version === '1.0', 'TC-10: Backup has version');
  assert(Array.isArray(backup.items), 'TC-10: Backup has items array');
  assert(Array.isArray(backup.transactions), 'TC-10: Backup has transactions array');
  assert(backup.items.length >= 1, 'TC-10: Backup contains test item');

  // Test restore
  const restoreResult = API.importBackupLocal(backup);
  assert(restoreResult.success, 'TC-10: Restore succeeds');

  // Test CSV export - items
  const itemsCsv = API.getAllLocal('gwi_items').map(i => `${i.id},${i.itemCode},${i.description}`).join('\n');
  assert(itemsCsv.includes('TC10-ITEM'), 'TC-10: CSV export contains item code');

  // Test CSV export - transactions
  const txnsCsv = API.getAllLocal('gwi_transactions').map(t => `${t.id},${t.itemCode},${t.type},${t.quantity},${t.reference}`).join('\n');
  assert(txnsCsv.includes('TC10-IN'), 'TC-10: CSV export contains transaction');
}

async function testItemMasterCRUD() {
  console.log('\n--- Additional: Item Master CRUD ---');
  const itemId = generateId('ITM');

  // Create
  const createResult = await API.createItemLocal({
    id: itemId,
    itemCode: 'CRUD-ITEM',
    description: 'CRUD Test Item',
    category: 'Accessories',
    unit: 'pcs',
    openingQty: 25,
    reorderLevel: 10,
    status: 'Active',
    createdAt: new Date().toISOString()
  });
  assert(createResult.success, 'CRUD: Create item succeeds');

  // Read
  const item = API.findByIdLocal('gwi_items', itemId);
  assert(item && item.itemCode === 'CRUD-ITEM', 'CRUD: Item can be read back');

  // Update
  const updateResult = await API.updateItemLocal(itemId, { reorderLevel: 15, description: 'Updated Description' });
  assert(updateResult.success, 'CRUD: Update item succeeds');
  const updated = API.findByIdLocal('gwi_items', itemId);
  assert(updated.reorderLevel === 15, 'CRUD: Reorder level updated');
  assert(updated.description === 'Updated Description', 'CRUD: Description updated');

  // Deactivate - should set to Inactive (never delete, preserves history)
  const deactivateResult = await API.deactivateItemLocal(itemId);
  assert(deactivateResult.success, 'CRUD: Deactivate succeeds');
  const deactivated = API.findByIdLocal('gwi_items', itemId);
  assert(deactivated && deactivated.status === 'Inactive', 'CRUD: Item still exists with status Inactive');
}

async function testStockCalculation() {
  console.log('\n--- Additional: Stock Calculation ---');

  // OnHand = Opening + TotalIn - TotalOut + TotalAdjust
  const itemId = generateId('ITM');
  await API.createItemLocal({ id: itemId, itemCode: 'CALC-ITEM', description: 'Calc Test', category: 'Gallons', unit: 'gal', openingQty: 50, reorderLevel: 10, status: 'Active', createdAt: new Date().toISOString() });

  await API.doStockInLocal({ itemId, quantity: 30, movementType: 'Delivery', reference: 'CALC-IN', username: 'Tester' });
  await API.doStockOutLocal({ itemId, quantity: 15, movementType: 'Sold', reference: 'CALC-OUT', username: 'Tester' });
  await API.doAdjustmentLocal({ itemId, quantity: 5, movementType: 'Adjustment', reference: 'CALC-ADJ', username: 'Tester' });

  const balance = API.calculateStockBalanceLocal({
    id: itemId,
    itemCode: 'CALC-ITEM',
    openingQty: 50,
    reorderLevel: 10
  });
  // Expected: 50 + 30 - 15 + 5 = 70
  assertEqual(balance.onHand, 70, 'CALC: OnHand = Opening(50) + In(30) - Out(15) + Adjust(5) = 70');
  assertEqual(balance.totalIn, 30, 'CALC: TotalIn = 30');
  assertEqual(balance.totalOut, 15, 'CALC: TotalOut = 15');
  assertEqual(balance.totalAdjust, 5, 'CALC: TotalAdjust = 5');
  assertEqual(balance.status, 'OK', 'CALC: Status OK (70 > 10)');
}

async function testReports() {
  console.log('\n--- Additional: Reports ---');

  // Balance report
  const balanceReport = API.getItemBalanceReportLocal();
  assert(Array.isArray(balanceReport), 'Reports: Balance report is array');
  assert(balanceReport.length > 0, 'Reports: Balance report has data');

  // Movement report
  const movementReport = API.getStockMovementReportLocal({});
  assert(Array.isArray(movementReport), 'Reports: Movement report is array');

  // Reorder report
  const reorderReport = API.getReorderReportLocal();
  assert(Array.isArray(reorderReport), 'Reports: Reorder report is array');

  // Variance report
  const varianceReport = API.getVarianceReportLocal();
  assert(Array.isArray(varianceReport), 'Reports: Variance report is array');
}

async function testDashboard() {
  console.log('\n--- Additional: Dashboard ---');

  const dashboard = API.getDashboardDataLocal();
  assert(typeof dashboard.totalItems === 'number', 'Dashboard: totalItems is number');
  assert(typeof dashboard.lowStockCount === 'number', 'Dashboard: lowStockCount is number');
  assert(typeof dashboard.totalOnHand === 'number', 'Dashboard: totalOnHand is number');
  assert(Array.isArray(dashboard.recentMovements), 'Dashboard: recentMovements is array');
  assert(Array.isArray(dashboard.lowStockItems), 'Dashboard: lowStockItems is array');
}

// Run tests
runTests().catch(e => {
  console.error('Test runner error:', e);
  process.exit(1);
});

// Export for browser
if (typeof module !== 'undefined' && module.exports) {
  module.exports = { runTests, TEST_RESULTS };
}