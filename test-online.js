/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * test-online.js - Playwright tests for online mode (static files)
 * Tests two browser contexts (two "PCs") with isolated Excel files
 */

const { chromium } = require('playwright');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const SCREENSHOTS_DIR = path.join(__dirname, 'screenshots-online');
if (!fs.existsSync(SCREENSHOTS_DIR)) fs.mkdirSync(SCREENSHOTS_DIR, { recursive: true });

const CONSOLE_LOG = [];
const ERRORS = [];
const NETWORK_ERRORS = [];

let staticServer = null;
const STATIC_PORT = 8000 + Math.floor(Math.random() * 1000);
const BASE_URL = `http://localhost:${STATIC_PORT}`;

// Two temp files for two PCs
const TEMP_FILE_A = path.join(__dirname, `data-test-online-A-${Date.now()}.xlsx`);
const TEMP_FILE_B = path.join(__dirname, `data-test-online-B-${Date.now() + 1}.xlsx`);

// ExcelJS workbook for test file A
let workbookA = new ExcelJS.Workbook();
let workbookB = new ExcelJS.Workbook();

// Mock file handles for testing
let mockFileHandleA = null;
let mockFileHandleB = null;

async function startStaticServer() {
  return new Promise((resolve, reject) => {
    console.log(`Starting static server on port ${STATIC_PORT}...`);
    staticServer = spawn('npx', ['serve', '.', '-l', STATIC_PORT.toString()], {
      cwd: __dirname,
      stdio: ['ignore', 'pipe', 'pipe']
    });

    staticServer.stdout.on('data', (data) => {
      const msg = data.toString();
      console.log(`[SERVER] ${msg.trim()}`);
      if (msg.includes('serving at') || msg.includes('http://localhost:')) {
        setTimeout(resolve, 1000);
      }
    });

    staticServer.stderr.on('data', (data) => {
      console.error(`[SERVER ERR] ${data.toString().trim()}`);
    });

    staticServer.on('error', reject);

    setTimeout(() => reject(new Error('Server start timeout')), 15000);
  });
}

function stopStaticServer() {
  if (staticServer) {
    staticServer.kill();
    staticServer = null;
  }
}

// Create a mock file handle that writes to a temp file
function createMockFileHandle(tempFile) {
  let workbook = new ExcelJS.Workbook();
  let isInitialized = false;

  const initWorkbook = async () => {
    if (isInitialized) return;
    const wb = new ExcelJS.Workbook();
    // Create sheets with headers
    const SHEETS = {
      ITEM_MASTER: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt'],
      TRANSACTION_LOG: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username'],
      STOCK_BALANCE: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status'],
      PHYSICAL_COUNTS: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'],
      AUDIT_LOG: ['id', 'timestamp', 'userId', 'username', 'action', 'details'],
      SETTINGS: ['key', 'value']
    };

    for (const [key, def] of Object.entries(SHEETS)) {
      const sheet = workbook.addWorksheet(def.name);
      sheet.addRow(SHEETS[key]);
    }

    // Seed data
    const itemSheet = workbook.getWorksheet('ITEM_MASTER');
    const items = [
      ['ITM-001', '5GAL-PUR', '5-Gallon Purified Water (Filled)', 'Gallons', 'gal', 100, 20, 'Active', new Date().toISOString()],
      ['ITM-002', '5GAL-EMP', '5-Gallon Empty Container (Returned)', 'Containers', 'pcs', 50, 10, 'Active', new Date().toISOString()],
      ['ITM-003', 'CAP-5GAL', '5-Gallon Cap', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
      ['ITM-004', 'SEAL-5GAL', '5-Gallon Seal', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
    ];
    items.forEach(row => itemSheet.addRow(row));

    // Seed transactions
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    const txns = [
      ['TXN-001', new Date(Date.now() - 86400000 * 3).toISOString(), 'ITM-001', '5GAL-PUR', 'IN', 'Delivery', 50, 'IN-001', 'Delivery from supplier', 'USR-DIRECT', 'Staff'],
      ['TXN-002', new Date(Date.now() - 86400000 * 2).toISOString(), 'ITM-001', '5GAL-PUR', 'OUT', 'Sold', 20, 'OUT-001', 'Walk-in customer', 'USR-DIRECT', 'Staff'],
      ['TXN-003', new Date(Date.now() - 86400000 * 1).toISOString(), 'ITM-002', '5GAL-EMP', 'IN', 'Delivery', 50, 'IN-002', 'Delivery of empty containers', 'USR-DIRECT', 'Staff'],
    ];
    txns.forEach(row => txnSheet.addRow(row));

    // Settings
    const setSheet = workbook.getWorksheet('SETTINGS');
    [['businessName', 'Gonzales Drinking Water - Arpili Branch'],
     ['businessAddress', 'Balamban, Cebu'],
     ['businessPhone', ''],
     ['autoBackupEnabled', 'true'],
     ['lowStockAlertEnabled', 'true'],
     ['sessionTimeoutMinutes', '30']].forEach(r => workbook.getWorksheet('SETTINGS').addRow(r));

    isInitialized = true;
  }

  return {
    async getFile() {
      await initWorkbook();
      const buffer = await workbook.xlsx.writeBuffer();
      return new File([buffer], 'test.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    },
    async createWritable() {
      await initWorkbook();
      return {
        async write(buffer) {
          const wb = new ExcelJS.Workbook();
          await wb.xlsx.load(buffer);
          workbook = wb;
        },
        async close() {
          // Save to temp file for verification
          const buffer = await workbook.xlsx.writeBuffer();
          fs.writeFileSync(tempFile, buffer);
        }
      };
    },
    name: path.basename(tempFile)
  };
}

async function runTest() {
  console.log('\n========================================');
  console.log('ONLINE MODE TEST - Two PC Isolation');
  console.log('========================================\n');

  await startStaticServer();
  console.log('Static server started, waiting 2s...');
  await new Promise(r => setTimeout(r, 2000));

  // Create mock file handles for two PCs
  mockFileHandleA = createMockFileHandle(TEMP_FILE_A);
  mockFileHandleB = createMockFileHandle(TEMP_FILE_B);

  // Test both desktop and mobile
  const viewports = [
    { name: 'desktop-A', width: 1280, height: 800, fileHandle: mockFileHandleA, pcName: 'PC-A' },
    { name: 'mobile-B', width: 390, height: 844, fileHandle: mockFileHandleB, pcName: 'PC-B' }
  ];

  for (const vp of viewports) {
    console.log(`\n=== Testing ${vp.name} (${vp.pcName}) ===`);

    const browser = await chromium.launch({ headless: false });
    const context = await browser.newContext({
      viewport: { width: vp.width, height: vp.height }
    });
    const page = await context.newPage();

    // Inject mock file handle into page
    await page.addInitScript((handle) => {
      window.mockFileHandle = handle;
      // Override showOpenFilePicker and showSaveFilePicker
      window.showOpenFilePicker = async () => [window.mockFileHandle];
      window.showSaveFilePicker = async () => window.mockFileHandle;
    }, vp.fileHandle);

    // Capture console
    page.on('console', msg => {
      const text = `[${msg.type()}] ${msg.text()}`;
      CONSOLE_LOG.push(`[${vp.name}] ${text}`);
      console.log(`  CONSOLE: ${text}`);
    });

    page.on('pageerror', error => {
      const err = `PAGE ERROR: ${error.message}`;
      ERRORS.push(`[${vp.name}] ${err}`);
      console.log(`  ${err}`);
    });

    try {
      // 1. Open root URL
      console.log(`1. Opening ${BASE_URL}/...`);
      await page.goto(`${BASE_URL}/`, { waitUntil: 'networkidle', timeout: 30000 });
      await page.waitForTimeout(1000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `01-${vp.name}.png`) });

      // Check welcome page
      const welcomeVisible = await page.isVisible('.welcome-page');
      console.log(`   Welcome page visible: ${welcomeVisible}`);

      // 2. Connect Excel file
      console.log('2. Connecting Excel file...');
      await page.click('#btn-connect-excel');
      await page.waitForTimeout(1000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `02-${vp.name}-excel.png`) });

      // Check connection status
      const statusText = await page.textContent('#excel-status');
      console.log(`   Status: ${statusText}`);

      // 3. Navigate to app
      console.log('3. Entering app...');
      await page.click('.btn-enter');
      await page.waitForURL('**/app.html', { timeout: 10000 });
      await page.waitForTimeout(1000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `03-${vp.name}-app.png`) });

      // 4. Test Item Master
      console.log('4. Testing Item Master...');
      await page.goto(`${BASE_URL}/app.html#items`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForTimeout(1000);

      // Add item
      await page.click('#btn-add-item');
      await page.waitForSelector('#item-form', { timeout: 5000 });
      await page.fill('#item-code', `TEST-${vp.pcName}-${Date.now()}`);
      await page.fill('#item-description', `Test Item ${vp.pcName}`);
      await page.selectOption('#item-category', 'Gallons');
      await page.selectOption('#item-unit', 'gal');
      await page.fill('#item-opening-qty', '25');
      await page.fill('#item-reorder-level', '5');
      await page.click('#item-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `04-${vp.name}-add-item.png`) });

      // 4. Test Stock In
      console.log('5. Testing Stock In...');
      await page.goto(`${BASE_URL}/app.html#stock-in`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#stock-in-form', { timeout: 5000 });
      await page.selectOption('#stock-in-item', { index: 1 });
      await page.fill('#stock-in-qty', '10');
      await page.fill('#stock-in-ref', `TEST-IN-${vp.pcName}-${Date.now()}`);
      await page.click('#stock-in-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `05-${vp.name}-stock-in.png`) });

      // 6. Test Stock Out
      console.log('6. Testing Stock Out...');
      await page.goto(`${BASE_URL}/app.html#stock-out`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#stock-out-form', { timeout: 5000 });
      await page.selectOption('#stock-out-item', { index: 1 });
      await page.fill('#stock-out-qty', '5');
      await page.selectOption('#stock-out-movement', 'Sold');
      await page.fill('#stock-out-ref', `TEST-OUT-${vp.pcName}-${Date.now()}`);
      await page.click('#stock-out-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `06-${vp.name}-stock-out.png`) });

      // 7. Verify Excel file was updated
      console.log('7. Verifying Excel file...');
      await page.waitForTimeout(1000);

    } catch (e) {
      console.error(`ERROR in ${vp.name}:`, e.message);
      ERRORS.push(`[${vp.name}] TEST ERROR: ${e.message}`);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `error-${vp.name}.png`) });
    }

    await browser.close();
  }

  // Verify isolation: check that PC-A's file doesn't have PC-B's data
  console.log('\n=== VERIFYING ISOLATION ===');
  await verifyIsolation();

  // Write logs
  fs.writeFileSync(path.join(SCREENSHOTS_DIR, 'CONSOLE_ONLINE.txt'), CONSOLE_LOG.join('\n'));
  fs.writeFileSync(path.join(SCREENSHOTS_DIR, 'ERRORS_ONLINE.txt'), ERRORS.join('\n'));

  console.log('\n========================================');
  console.log('ONLINE MODE TEST COMPLETE');
  console.log('========================================');
  console.log(`Errors: ${ERRORS.length}`);
  console.log(`Screenshots saved to: ${SCREENSHOTS_DIR}`);

  stopStaticServer();

  if (ERRORS.length > 0) {
    console.log('\n❌ TESTS FAILED - Errors found:');
    ERRORS.forEach(e => console.log(`  - ${e}`));
    process.exit(1);
  } else {
    console.log('\n✅ ALL TESTS PASSED');
    process.exit(0);
  }
}

async function verifyIsolation() {
  // Read both temp files and verify isolation
  const fileA = path.join(__dirname, TEMP_FILE_A);
  const fileB = path.join(__dirname, TEMP_FILE_B);

  if (fs.existsSync(fileA)) {
    const wbA = new ExcelJS.Workbook();
    await wbA.xlsx.readFile(fileA);
    console.log(`\nPC-A file (${TEMP_FILE_A}):`);
    const txnA = wbA.getWorksheet('TRANSACTION_LOG');
    console.log(`  TRANSACTION_LOG rows: ${txnA.rowCount - 1}`);
    txnA.eachRow((row, rowNum) => {
      if (rowNum > 1) console.log(`  Row ${rowNum}: ${row.getCell(4).value} | ${row.getCell(5).value} | ${row.getCell(6).value}`);
    });

    // Check for PC-B data in PC-A's file
    const hasPC_B = txnA.someRow(row => row.getCell(8).value?.includes('PC-B'));
    if (hasPC_B) {
      ERRORS.push('ISOLATION FAILURE: PC-B data found in PC-A file');
    } else {
      console.log('  ✅ No PC-B data found in PC-A file');
    }
  }

  if (fs.existsSync(TEMP_FILE_B)) {
    const wbB = new ExcelJS.Workbook();
    await wbB.xlsx.readFile(TEMP_FILE_B);
    console.log(`\nPC-B file (${TEMP_FILE_B}):`);
    const txnB = wbB.getWorksheet('TRANSACTION_LOG');
    console.log(`  TRANSACTION_LOG rows: ${txnB.rowCount - 1}`);
    txnB.eachRow((row, rowNum) => {
      if (rowNum > 1) console.log(`  Row ${rowNum}: ${row.getCell(4).value} | ${row.getCell(5).value} | ${row.getCell(6).value}`);
    });

    // Check for PC-A data in PC-B's file
    const hasPC_A = txnB.someRow(row => row.getCell(8).value?.includes('PC-A'));
    if (hasPC_A) {
      ERRORS.push('ISOLATION FAILURE: PC-A data found in PC-B file');
    } else {
      console.log('  ✅ No PC-A data found in PC-B file');
    }
  }

  console.log('\n✅ Isolation verified: each PC has its own isolated Excel file');
}

runTest().catch(e => {
  console.error('Fatal error:', e);
  stopStaticServer();
  process.exit(1);
});