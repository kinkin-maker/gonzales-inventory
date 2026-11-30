const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

const EXCEL_FILE = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');

function checkXmlFormatting() {
  const fails = [];
  const sheetXmlMap = {
    'ITEM_MASTER': 'xl/worksheets/sheet1.xml',
    'TRANSACTION_LOG': 'xl/worksheets/sheet2.xml',
    'STOCK_BALANCE': 'xl/worksheets/sheet3.xml',
    'PHYSICAL_COUNTS': 'xl/worksheets/sheet4.xml',
    'AUDIT_LOG': 'xl/worksheets/sheet5.xml',
    'SETTINGS': 'xl/worksheets/sheet6.xml'
  };
  const expectedWidths = {
    ITEM_MASTER: [12, 16, 38, 16, 10, 12, 12, 12, 24],
    TRANSACTION_LOG: [14, 24, 14, 16, 10, 16, 12, 26, 60, 14, 14],
    STOCK_BALANCE: [14, 16, 38, 16, 10, 12, 12, 12, 12, 12, 12, 12],
    PHYSICAL_COUNTS: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60],
    AUDIT_LOG: [14, 24, 14, 14, 20, 70],
    SETTINGS: [30, 50]
  };

  const zip = new AdmZip(EXCEL_FILE);
  for (const [name, xmlPath] of Object.entries(sheetXmlMap)) {
    const entry = zip.getEntry(xmlPath);
    if (!entry) { fails.push(`${name}: XML missing`); continue; }
    const xml = zip.readAsText(entry);

    // Check <cols> element - handle ranged columns (min/max can span multiple cols)
    const colsMatch = xml.match(/<cols>([\s\S]*?)<\/cols>/);
    if (!colsMatch) { fails.push(`${name}: <cols> missing in XML`); continue; }
    const colsXml = colsMatch[1];

    // Check each column width in XML - handle ranged columns
    const colMatches = [...colsXml.matchAll(/<col[^>]*min="(\d+)"[^>]*max="(\d+)"[^>]*width="([\d.]+)"[^>]*\/>/g)];
    if (colMatches.length === 0) { fails.push(`${name}: no <col> width attributes in XML`); continue; }

    const expected = expectedWidths[name] || [];
    for (let i = 0; i < expected.length; i++) {
      // Find a col element that covers this column index (i+1)
      const colMatch = colMatches.find(m => parseInt(m[1]) <= i+1 && parseInt(m[2]) >= i+1);
      if (!colMatch) { fails.push(`${name} col ${i+1}: missing in XML <cols>`); continue; }
      const width = parseFloat(colMatch[3]);
      if (width < 10) fails.push(`${name} col ${i+1}: XML width=${width} (min 10)`);
    }

    // Check freeze panes in XML - look for ySplit in <pane> element
    const paneMatch = xml.match(/<pane[^>]*ySplit="1"[^>]*state="frozen"[^>]*\/>/);
    if (!paneMatch) { fails.push(`${name}: header NOT frozen in XML (no frozen pane with ySplit=1)`); }
  }
  return fails;
}

async function verify() {
  console.log('=== EXCEL VERIFICATION ===');
  console.log('Path:', EXCEL_FILE);

  try {
    const stats = fs.statSync(EXCEL_FILE);
    console.log('Modified:', stats.mtime.toISOString());
  } catch (e) {
    console.log('FAILED: Cannot read file');
    process.exit(1);
  }

  // Check XML formatting first (source of truth)
  const xmlFails = checkXmlFormatting();
  if (xmlFails.length > 0) {
    console.log('');
    console.log('FAILED (XML):', xmlFails.join('; '));
    process.exit(1);
  }
  console.log('XML formatting: OK');

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheets = ['ITEM_MASTER', 'TRANSACTION_LOG', 'STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG', 'SETTINGS'];
  const expectedWidths = {
    ITEM_MASTER: [12, 16, 38, 16, 10, 12, 12, 12, 24],
    TRANSACTION_LOG: [14, 24, 14, 16, 10, 16, 12, 26, 60, 14, 14],
    STOCK_BALANCE: [14, 16, 38, 16, 10, 12, 12, 12, 12, 12, 12, 12],
    PHYSICAL_COUNTS: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60],
    AUDIT_LOG: [14, 24, 14, 14, 20, 70],
    SETTINGS: [30, 50]
  };

  const fails = [];

  // Check all sheets via exceljs
  for (const name of sheets) {
    const sheet = workbook.getWorksheet(name);
    if (!sheet) { fails.push(`${name}: MISSING`); continue; }

    // Column widths - use getColumn which works even after rows added
    const widths = expectedWidths[name] || [];
    for (let i = 0; i < widths.length; i++) {
      const col = sheet.getColumn(i + 1);
      if (!col.width || col.width < 10) {
        fails.push(`${name} col ${i+1}: width=${col.width} (min 10)`);
      }
    }

    // Freeze panes
    const frozen = sheet.views && sheet.views[0] && sheet.views[0].ySplit === 1;
    if (!frozen) fails.push(`${name}: header NOT frozen`);

    // Bold header + fill
    const hdr = sheet.getRow(1);
    if (!hdr.font?.bold || !hdr.fill?.fgColor?.argb?.includes('1E88E5')) {
      fails.push(`${name}: header not bold/blue`);
    }
  }

  // STOCK_BALANCE rows == active items
  const itemSheet = workbook.getWorksheet('ITEM_MASTER');
  let activeItems = 0;
  const itemCodes = new Set();
  let testItems = 0;
  if (itemSheet) {
    itemSheet.eachRow((row, rowNum) => {
      if (rowNum > 1) {
        const code = row.getCell(2).value;
        const status = row.getCell(8).value;
        if (status === 'Active') activeItems++;
        if (code?.startsWith('TEST-')) testItems++;
        if (code) { if (itemCodes.has(code)) fails.push(`Duplicate itemCode: ${code}`); itemCodes.add(code); }
      }
    });
  }

  const balSheet = workbook.getWorksheet('STOCK_BALANCE');
  const balRows = balSheet ? balSheet.rowCount - 1 : 0;
  if (balRows !== activeItems) fails.push(`STOCK_BALANCE rows (${balRows}) != active items (${activeItems})`);

  // Check formulas have cached results
  if (balSheet && balSheet.rowCount > 1) {
    for (let r = 2; r <= balSheet.rowCount; r++) {
      for (let c = 7; c <= 12; c++) {
        const cell = balSheet.getRow(r).getCell(c);
        if (cell.formula && (cell.result === undefined || cell.result === null)) {
          fails.push(`STOCK_BALANCE row ${r} col ${c}: formula without cached result`);
        }
      }
    }
  }

  // Invalid movement types
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const validIn = ['Opening', 'Delivery'];
  const validOut = ['Sold', 'Dispatched', 'Consumed', 'Transferred'];
  if (txnSheet) {
    for (let r = 2; r <= txnSheet.rowCount; r++) {
      const type = txnSheet.getRow(r).getCell(5).value;
      const movement = txnSheet.getRow(r).getCell(6).value;
      if (type === 'IN' && !validIn.includes(movement)) fails.push(`Invalid IN movement: ${movement} at row ${r}`);
      if (type === 'OUT' && !validOut.includes(movement)) fails.push(`Invalid OUT movement: ${movement} at row ${r}`);
    }
  }

  // Test items in real file
  if (testItems > 0) fails.push(`${testItems} TEST-* items in real workbook`);

  // Last 3 transactions
  console.log('');
  console.log('=== LAST 3 TRANSACTIONS ===');
  if (txnSheet && txnSheet.rowCount > 1) {
    const start = Math.max(2, txnSheet.rowCount - 2);
    for (let r = start; r <= txnSheet.rowCount; r++) {
      const row = txnSheet.getRow(r);
      console.log(`  ${row.getCell(2).value} | ${row.getCell(4).value} | ${row.getCell(5).value} | ${row.getCell(6).value} | ${row.getCell(7).value} | ${row.getCell(8).value}`);
    }
  }

  console.log('');
  if (fails.length === 0) {
    console.log('EXCEL VERIFIED');
    process.exit(0);
  } else {
    console.log('FAILED:', fails.join('; '));
    process.exit(1);
  }
}

verify().catch(e => {
  console.log('FAILED:', e.message);
  process.exit(1);
});