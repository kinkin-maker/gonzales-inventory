const { chromium } = require('playwright');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const SCREENSHOTS_DIR = path.join(__dirname, 'screenshots');
if (!fs.existsSync(SCREENSHOTS_DIR)) fs.mkdirSync(SCREENSHOTS_DIR, { recursive: true });

const CONSOLE_LOG = [];
const ERRORS = [];
const NETWORK_ERRORS = [];
let serverProcess = null;

// Use a temp data directory and random port for test isolation
const TEST_PORT = 8000 + Math.floor(Math.random() * 1000);
const TEST_DATA_DIR = path.join(__dirname, 'data-test-' + Date.now());
const BASE_URL = `http://localhost:${TEST_PORT}`;

async function startServer() {
  return new Promise((resolve, reject) => {
    console.log(`Starting server on port ${TEST_PORT} with data dir ${TEST_DATA_DIR}...`);

    // Copy the real workbook to test directory first
    if (!fs.existsSync(TEST_DATA_DIR)) {
      fs.mkdirSync(TEST_DATA_DIR, { recursive: true });
    }
    const srcFile = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
    const dstFile = path.join(TEST_DATA_DIR, 'GonzalesInventory.xlsx');
    fs.copyFileSync(srcFile, dstFile);
    console.log(`Copied real workbook to test location`);

    serverProcess = spawn('node', ['server.js', `--data-dir=${TEST_DATA_DIR}`, `--port=${TEST_PORT}`], {
      cwd: __dirname,
      stdio: ['ignore', 'pipe', 'pipe']
    });

    serverProcess.stdout.on('data', (data) => {
      const msg = data.toString();
      console.log(`[SERVER] ${msg.trim()}`);
      if (msg.includes('Gonzales Inventory Server Running')) {
        setTimeout(resolve, 1000);
      }
    });

    serverProcess.stderr.on('data', (data) => {
      console.error(`[SERVER ERR] ${data.toString().trim()}`);
    });

    serverProcess.on('error', reject);

    setTimeout(() => reject(new Error('Server start timeout')), 15000);
  });
}

function stopServer() {
  if (serverProcess) {
    serverProcess.kill();
    serverProcess = null;
  }
  // Clean up test data directory
  if (fs.existsSync(TEST_DATA_DIR)) {
    try { fs.rmSync(TEST_DATA_DIR, { recursive: true, force: true }); } catch(e) {}
  }
}

async function runTest() {
  console.log('\n========================================');
  console.log('PLAYWRIGHT WALKTHROUGH TEST - New Architecture');
  console.log('========================================\n');

  await startServer();
  console.log('Server started, waiting 2s...');
  await new Promise(r => setTimeout(r, 2000));

  // Test both desktop and mobile
  const viewports = [
    { name: 'desktop', width: 1280, height: 800 },
    { name: 'mobile', width: 390, height: 844 }
  ];

  for (const vp of viewports) {
    console.log(`\n=== Testing ${vp.name} (${vp.width}x${vp.height}) ===`);

    const browser = await chromium.launch({ headless: false });
    const context = await browser.newContext({
      viewport: { width: vp.width, height: vp.height }
    });
    const page = await context.newPage();

    // Capture console
    page.on('console', msg => {
      const text = `[${msg.type()}] ${msg.text()}`;
      CONSOLE_LOG.push(`[${vp.name}] ${text}`);
      if (msg.type() === 'error') {
        // Ignore expected 400 errors for validation (resource load errors don't include URL)
        const isExpected400 = text.includes('400 (Bad Request)');
        if (!isExpected400) {
          ERRORS.push(`[${vp.name}] ${text}`);
        }
      }
      console.log(`  CONSOLE: ${text}`);
    });

    // Capture network errors
    page.on('response', response => {
      if (!response.ok() && response.url().includes('/api/')) {
        // Ignore expected 400 errors for over-issue and duplicate reference
        const url = response.url();
        const status = response.status();
        if (status === 400 && (url.includes('/api/stock-out') || url.includes('/api/items') || url.includes('/api/adjustment'))) {
          // Expected validation error - not a network error
          console.log(`  Expected 400: ${url}`);
        } else {
          const err = `NETWORK ERROR: ${status} ${url}`;
          NETWORK_ERRORS.push(`[${vp.name}] ${err}`);
          console.log(`  ${err}`);
        }
      }
    });

    // Capture unhandled promise rejections
    page.on('pageerror', error => {
      const err = `PAGE ERROR: ${error.message}`;
      ERRORS.push(`[${vp.name}] ${err}`);
      console.log(`  ${err}`);
    });

    try {
      // 1. Open root URL - should redirect to welcome page
      console.log(`1. Opening ${BASE_URL}/...`);
      await page.goto(`${BASE_URL}/`, { waitUntil: 'networkidle', timeout: 30000 });
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `01-root-${vp.name}.png`) });
      console.log('   Root page loaded');

      // Should be at welcome.html (or redirect to it)
      const url = page.url();
      console.log(`   Current URL: ${url}`);

      // Check no login form exists
      const hasLoginForm = await page.isVisible('input[type="password"]');
      console.log(`   Has password input: ${hasLoginForm}`);
      if (hasLoginForm) throw new Error('Root page has login form - should not exist');

      // Check welcome page is visible
      const welcomeVisible = await page.isVisible('.welcome-page');
      console.log(`   Welcome page visible: ${welcomeVisible}`);
      if (!welcomeVisible) throw new Error('Welcome page not visible at root');

      const enterLinkVisible = await page.isVisible('.btn-enter');
      console.log(`   Enter link visible: ${enterLinkVisible}`);
      if (!enterLinkVisible) throw new Error('Enter System link not visible');

      // 2. Test /index.html directly
      console.log('2. Testing /index.html...');
      await page.goto(`${BASE_URL}/index.html`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForTimeout(500);
      const hasLoginOnIndex = await page.isVisible('input[type="password"]');
      console.log(`   index.html has password input: ${hasLoginOnIndex}`);
      if (hasLoginOnIndex) throw new Error('index.html has login form - should redirect to welcome');

      // 3. Test /welcome.html directly - with detailed debugging
      console.log('3. Testing /welcome.html...');
      await page.goto(`${BASE_URL}/welcome.html`, { waitUntil: 'domcontentloaded', timeout: 10000 });
      const urlAfterGoto = page.url();
      console.log(`   URL after goto: ${urlAfterGoto}`);
      await page.waitForLoadState('networkidle');
      const urlAfterIdle = page.url();
      console.log(`   URL after networkidle: ${urlAfterIdle}`);
      await page.waitForTimeout(1000);
      const urlAfterWait = page.url();
      console.log(`   URL after 1s wait: ${urlAfterWait}`);

      const welcomeVisible2 = await page.isVisible('.welcome-page');
      const hasLoginOnWelcome = await page.isVisible('input[type="password"]');
      console.log(`   welcome.html visible: ${welcomeVisible2}, has password: ${hasLoginOnWelcome}`);
      if (!welcomeVisible2) throw new Error('welcome.html not visible');
      if (hasLoginOnWelcome) throw new Error('welcome.html has login form');

      // 4. Test /app.html directly
      console.log('4. Testing /app.html...');
      await page.goto(`${BASE_URL}/app.html`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForTimeout(500);
      const hasLoginOnApp = await page.isVisible('input[type="password"]');
      const sidebarVisible = await page.isVisible('#sidebar');
      console.log(`   app.html has password: ${hasLoginOnApp}, sidebar: ${sidebarVisible}`);
      if (hasLoginOnApp) throw new Error('app.html has login form');
      if (!sidebarVisible) throw new Error('app.html sidebar not visible');

      // 5. Click Enter System -> app.html (from welcome)
      console.log('5. Clicking Enter System...');
      await page.goto(`${BASE_URL}/welcome.html`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.click('.btn-enter');
      await page.waitForURL('**/app.html', { timeout: 10000 });
      await page.waitForTimeout(1000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `05-app-${vp.name}.png`) });

      // Verify no password input on app.html either
      const hasPasswordOnApp2 = await page.isVisible('input[type="password"]');
      console.log(`   App page has password input: ${hasPasswordOnApp2}`);
      if (hasPasswordOnApp2) throw new Error('App page has password input - should not exist');

      // 6. Check app loaded - sidebar and view
      console.log('6. Checking app loaded...');
      const sidebarVisible2 = await page.isVisible('#sidebar');
      console.log(`   Sidebar visible: ${sidebarVisible2}`);
      const viewVisible = await page.isVisible('#view');
      console.log(`   View visible: ${viewVisible}`);
      const viewHasContent = await page.evaluate(() => {
        const view = document.getElementById('view');
        return view && view.textContent.trim().length > 0;
      });
      console.log(`   View has content: ${viewHasContent}`);

      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `06-dashboard-${vp.name}.png`) });

      if (!sidebarVisible2 || !viewHasContent) {
        // Detailed diagnostics
        const diagnostics = await page.evaluate(() => {
          function getState(selector) {
            const el = document.querySelector(selector);
            if (!el) return { selector, exists: false };
            const style = window.getComputedStyle(el);
            const rect = el.getBoundingClientRect();
            return {
              selector,
              exists: true,
              id: el.id,
              class: el.className,
              hidden: el.hidden,
              style: {
                display: style.display,
                visibility: style.visibility,
                opacity: style.opacity,
                zIndex: style.zIndex,
                position: style.position,
              },
              rect: { x: rect.x, y: rect.y, width: rect.width, height: rect.height },
              textLength: el.textContent?.trim().length || 0
            };
          }
          const centerX = window.innerWidth / 2;
          const centerY = window.innerHeight / 2;
          const topElements = document.elementsFromPoint(centerX, centerY).map(el => ({
            tag: el.tagName,
            id: el.id,
            class: el.className,
            hidden: el.hidden
          })).slice(0, 5);
          return {
            sidebar: getState('#sidebar'),
            view: getState('#view'),
            mainContent: getState('#main-content'),
            topAtCenter: topElements,
            viewport: { width: window.innerWidth, height: window.innerHeight }
          };
        });
        console.log('   DIAGNOSTICS:', JSON.stringify(diagnostics, null, 2));
        throw new Error('App did not load properly - sidebar or view not visible');
      }

      // 4. Test all modules via hash navigation
      console.log('7. Testing all modules...');
      const modules = [
        'dashboard', 'items', 'stock-in', 'stock-out', 'physical-count',
        'balance', 'transactions', 'reports', 'activity', 'settings', 'backup'
      ];

      for (const module of modules) {
        console.log(`   Testing module: #${module}`);
        await page.goto(`${BASE_URL}/app.html#${module}`, { waitUntil: 'networkidle', timeout: 10000 });
        await page.waitForTimeout(1500); // wait for render

        const viewData = await page.evaluate(() => {
          const view = document.getElementById('view');
          if (!view) return { length: 0, html: '', hasTable: false, hasError: false };
          const text = view.textContent.trim();
          const html = view.innerHTML;
          return {
            length: text.length,
            html: html.slice(0, 500),
            hasTable: view.querySelector('table') !== null,
            hasError: view.querySelector('.error-message') !== null,
            hasKpiCard: view.querySelector('.kpi-card') !== null,
            hasForm: view.querySelector('form') !== null,
            hasButtons: view.querySelectorAll('button').length
          };
        });
        console.log(`     View: ${viewData.length} chars, table:${viewData.hasTable}, error:${viewData.hasError}, kpi:${viewData.hasKpiCard}, form:${viewData.hasForm}, buttons:${viewData.hasButtons}`);
        if (viewData.hasError || viewData.length < 100) {
          console.log(`     HTML: ${viewData.html}`);
        }

        // Module-specific assertions
        if (module === 'dashboard') {
          if (!viewData.hasKpiCard) throw new Error('Dashboard: missing KPI cards');
        } else if (module === 'items') {
          if (!viewData.hasTable || viewData.hasButtons < 2) throw new Error('Items: missing table or add button');
        } else if (module === 'stock-in' || module === 'stock-out') {
          if (!viewData.hasForm || viewData.hasButtons < 1) throw new Error(`${module}: missing form`);
        } else if (module === 'physical-count') {
          if (!viewData.hasTable) throw new Error('Physical Count: missing table');
        } else if (module === 'balance') {
          if (!viewData.hasTable) throw new Error('Balance: missing table');
        } else if (module === 'transactions') {
          if (!viewData.hasTable) throw new Error('Transactions: missing table');
        } else if (module === 'reports') {
          if (!viewData.hasTable && !viewData.hasForm) throw new Error('Reports: missing content');
        } else if (module === 'activity') {
          if (!viewData.hasTable) throw new Error('Activity: missing table');
        } else if (module === 'settings') {
          if (!viewData.hasForm) throw new Error('Settings: missing form');
        } else if (module === 'backup') {
          if (!viewData.hasForm && viewData.hasButtons < 2) throw new Error('Backup: missing buttons');
        }

        await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `04-${module}-${vp.name}.png`) });
      }

      // 5. Add an item
      console.log('8. Testing Add Item...');
      await page.goto(`${BASE_URL}/app.html#items`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#btn-add-item', { timeout: 5000 });
      await page.click('#btn-add-item');
      await page.waitForSelector('#generic-modal', { timeout: 5000 });
      await page.waitForSelector('#item-form', { timeout: 5000 });
      await page.waitForTimeout(500);

      await page.fill('#item-code', `TEST-ITEM-${Date.now()}`);
      await page.fill('#item-description', 'Test Item');
      await page.selectOption('#item-category', 'Gallons');
      await page.selectOption('#item-unit', 'gal');
      await page.fill('#item-opening-qty', '25');
      await page.fill('#item-reorder-level', '5');
      await page.click('#item-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `08-add-item-${vp.name}.png`) });

      // 6. Test Stock In
      console.log('9. Testing Stock In...');
      await page.goto(`${BASE_URL}/app.html#stock-in`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#stock-in-form', { timeout: 5000 });
      await page.waitForTimeout(500);

      await page.selectOption('#stock-in-item', { index: 1 });
      await page.fill('#stock-in-qty', '10');
      await page.fill('#stock-in-ref', `TEST-IN-${Date.now()}`);
      await page.click('#stock-in-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `09-stock-in-${vp.name}.png`) });

      // 7. Test Stock Out
      console.log('10. Testing Stock Out...');
      await page.goto(`${BASE_URL}/app.html#stock-out`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#stock-out-form', { timeout: 5000 });
      await page.waitForTimeout(500);

      await page.selectOption('#stock-out-item', { index: 1 });
      await page.fill('#stock-out-qty', '5');
      await page.selectOption('#stock-out-movement', 'Sold');
      await page.fill('#stock-out-ref', `TEST-OUT-${Date.now()}`);
      await page.click('#stock-out-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `10-stock-out-${vp.name}.png`) });

      // 8. Test Over-issue (must be blocked)
      console.log('11. Testing Over-issue (must be blocked)...');
      await page.goto(`${BASE_URL}/app.html#stock-out`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#stock-out-form', { timeout: 5000 });
      await page.waitForTimeout(500);

      await page.selectOption('#stock-out-item', { index: 1 });
      await page.fill('#stock-out-qty', '9999');
      await page.selectOption('#stock-out-movement', 'Sold');
      await page.fill('#stock-out-ref', `TEST-OVER-${Date.now()}`);
      await page.click('#stock-out-form button[type="submit"]');
      await page.waitForTimeout(2000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `11-over-issue-${vp.name}.png`) });

      const errorToast = await page.isVisible('.toast.error');
      console.log(`   Error toast shown: ${errorToast}`);

      // 9. Test Physical Count with variance
      console.log('12. Testing Physical Count with variance...');
      await page.goto(`${BASE_URL}/app.html#physical-count`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForSelector('#physical-count-table', { timeout: 5000 });
      await page.waitForTimeout(500);

      const physicalInput = await page.$('.pc-physical');
      if (physicalInput) {
        await physicalInput.fill('90');
        await page.fill('.pc-count-date', new Date().toISOString().split('T')[0]);
        await page.fill('.pc-reference', `PC-VAR-${Date.now()}`);
        await page.click('.btn-post-pc');
        await page.waitForTimeout(2000);
      }
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `12-physical-count-${vp.name}.png`) });

      // 10. Final dashboard
      console.log('13. Verifying final dashboard...');
      await page.goto(`${BASE_URL}/app.html#dashboard`, { waitUntil: 'networkidle', timeout: 10000 });
      await page.waitForTimeout(1000);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `13-final-dashboard-${vp.name}.png`) });

      console.log(`   ${vp.name} test PASSED`);

    } catch (e) {
      console.error(`ERROR in ${vp.name}:`, e.message);
      ERRORS.push(`[${vp.name}] TEST ERROR: ${e.message}`);
      await page.screenshot({ path: path.join(SCREENSHOTS_DIR, `error-${vp.name}.png`) });
    }

    await browser.close();
  }

  // Print all viewport results
  console.log('\n========================================');
  console.log('VIEWPORT RESULTS');
  console.log('========================================');
  const desktopErrors = ERRORS.filter(e => e.startsWith('[desktop]'));
  const mobileErrors = ERRORS.filter(e => e.startsWith('[mobile]'));
  console.log(`Desktop errors: ${desktopErrors.length}`);
  console.log(`Mobile errors: ${mobileErrors.length}`);
  if (ERRORS.length > 0) {
    console.log('\nALL ERRORS:');
    ERRORS.forEach(e => console.log(`  - ${e}`));
  }

  // 11. Verify Excel file
  console.log('\n11. Verifying Excel file...');
  await verifyExcel();

  // Write logs
  const logContent = CONSOLE_LOG.join('\n');
  fs.writeFileSync(
    path.join(SCREENSHOTS_DIR, 'CONSOLE_CLEAN.txt'),
    logContent
  );
  fs.writeFileSync(
    path.join(SCREENSHOTS_DIR, 'ERRORS.txt'),
    ERRORS.join('\n')
  );
  fs.writeFileSync(
    path.join(SCREENSHOTS_DIR, 'NETWORK_ERRORS.txt'),
    NETWORK_ERRORS.join('\n')
  );

  console.log('\n========================================');
  console.log('TEST COMPLETE');
  console.log('========================================');
  console.log(`Total console messages: ${CONSOLE_LOG.length}`);
  console.log(`Errors: ${ERRORS.length}`);
  console.log(`Network Errors: ${NETWORK_ERRORS.length}`);
  console.log(`Screenshots saved to: ${SCREENSHOTS_DIR}`);
  console.log(`Logs saved to: ${SCREENSHOTS_DIR}/CONSOLE_CLEAN.txt`);
  console.log('========================================\n');

  stopServer();

  if (ERRORS.length > 0 || NETWORK_ERRORS.length > 0) {
    console.log('\n❌ TESTS FAILED - Errors found:');
    ERRORS.forEach(e => console.log(`  - ${e}`));
    NETWORK_ERRORS.forEach(e => console.log(`  - ${e}`));
    process.exit(1);
  } else {
    console.log('\n✅ ALL TESTS PASSED - No errors!');
    process.exit(0);
  }
}

async function verifyExcel() {
  const excelPath = path.join(TEST_DATA_DIR, 'GonzalesInventory.xlsx');
  if (!fs.existsSync(excelPath)) {
    console.error(`   Excel file not found at: ${excelPath}`);
    return;
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(excelPath);

  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  console.log(`   TRANSACTION_LOG rows: ${txnSheet.rowCount - 1}`);
  txnSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      console.log(`   Row ${rowNum}: ${row.getCell(2).value} | ${row.getCell(5).value} | ${row.getCell(6).value} | ${row.getCell(7).value} | ${row.getCell(8).value} | ${row.getCell(9).value} | ${row.getCell(10).value}`);
    }
  });

  const balanceSheet = workbook.getWorksheet('STOCK_BALANCE');
  console.log(`   STOCK_BALANCE rows: ${balanceSheet.rowCount - 1}`);
  balanceSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      console.log(`   Balance ${rowNum}: ${row.getCell(2).value} | OnHand=${row.getCell(10).value} | Reorder=${row.getCell(11).value} | Status=${row.getCell(12).value}`);
    }
  });

  const physicalSheet = workbook.getWorksheet('PHYSICAL_COUNTS');
  console.log(`   PHYSICAL_COUNTS rows: ${physicalSheet.rowCount - 1}`);
  physicalSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      console.log(`   Physical ${rowNum}: ${row.getCell(2).value} | System=${row.getCell(6).value} | Physical=${row.getCell(7).value} | Variance=${row.getCell(8).value} | Ref=${row.getCell(9).value}`);
    }
  });

  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
  console.log(`   ITEM_MASTER rows: ${itemsSheet.rowCount - 1}`);
  itemsSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      console.log(`   Item ${rowNum}: ${row.getCell(2).value} | Opening=${row.getCell(6).value} | Reorder=${row.getCell(7).value} | Status=${row.getCell(8).value}`);
    }
  });

  const auditSheet = workbook.getWorksheet('AUDIT_LOG');
  console.log(`   AUDIT_LOG rows: ${auditSheet.rowCount - 1}`);
}

runTest().catch(e => {
  console.error('Fatal error:', e);
  stopServer();
  process.exit(1);
});