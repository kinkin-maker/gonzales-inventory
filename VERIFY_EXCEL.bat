@echo off
cd /d "%~dp0"
echo ========================================
echo VERIFY_EXCEL - Gonzales Inventory
echo ========================================
echo.

node -e "
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const EXCEL_FILE = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');

async function verify() {
  console.log('File:', EXCEL_FILE);
  console.log('');

  try {
    const stats = fs.statSync(EXCEL_FILE);
    console.log('Size:', (stats.size / 1024).toFixed(1), 'KB');
    console.log('Last Modified:', stats.mtime.toLocaleString());
    console.log('');
  } catch (e) {
    console.log('ERROR: File not found or locked by Excel!');
    console.log('Close Excel and try again.');
    process.exit(1);
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(EXCEL_FILE);

  const sheets = ['ITEM_MASTER', 'TRANSACTION_LOG', 'STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG', 'SETTINGS'];

  console.log('=== SHEET ROW COUNTS ===');
  for (const name of sheets) {
    const sheet = workbook.getWorksheet(name);
    if (sheet) {
      console.log(name + ':', sheet.rowCount - 1, 'data rows');
    } else {
      console.log(name + ': MISSING');
    }
  }
  console.log('');

  console.log('=== LAST 5 TRANSACTIONS ===');
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  if (txnSheet && txnSheet.rowCount > 1) {
    const start = Math.max(2, txnSheet.rowCount - 4);
    for (let r = start; r <= txnSheet.rowCount; r++) {
      const row = txnSheet.getRow(r);
      console.log('  Row', r, ':', row.getCell(2).value, '|', row.getCell(5).value, '|', row.getCell(6).value, '| Qty:', row.getCell(7).value, '| Ref:', row.getCell(8).value);
    }
  }
  console.log('');

  console.log('=== LAST 5 AUDIT ENTRIES ===');
  const auditSheet = workbook.getWorksheet('AUDIT_LOG');
  if (auditSheet && auditSheet.rowCount > 1) {
    const start = Math.max(2, auditSheet.rowCount - 4);
    for (let r = start; r <= auditSheet.rowCount; r++) {
      const row = auditSheet.getRow(r);
      console.log('  Row', r, ':', row.getCell(2).value, '|', row.getCell(5).value, '|', row.getCell(6).value);
    }
  }
  console.log('');

  console.log('=== STOCK_BALANCE CHECK ===');
  const balSheet = workbook.getWorksheet('STOCK_BALANCE');
  if (balSheet && balSheet.rowCount > 1) {
    let dupCount = 0;
    const seen = new Set();
    for (let r = 2; r <= balSheet.rowCount; r++) {
      const code = balSheet.getRow(r).getCell(2).value;
      if (seen.has(code)) {
        dupCount++;
        console.log('  DUPLICATE:', code, 'at row', r);
      }
      seen.add(code);

      // Check for formulas
      const totalIn = balSheet.getRow(r).getCell(7);
      const totalOut = balSheet.getRow(r).getCell(8);
      const totalAdj = balSheet.getRow(r).getCell(9);
      const onHand = balSheet.getRow(r).getCell(10);
      const status = balSheet.getRow(r).getCell(12);

      if (totalIn && totalIn.formula) console.log('  Formula found -', code, 'TotalIn:', totalIn.formula);
    }
    console.log('  Unique items:', seen.size);
    console.log('  Duplicate rows:', dupCount);

    // Check for invalid movement types
    console.log('');
    console.log('=== INVALID MOVEMENT TYPES ===');
    const validIn = ['Opening', 'Delivery'];
    const validOut = ['Sold', 'Dispatched', 'Consumed', 'Transferred'];
    let invalid = 0;
    for (let r = 2; r <= txnSheet.rowCount; r++) {
      const type = txnSheet.getRow(r).getCell(5).value;
      const movement = txnSheet.getRow(r).getCell(6).value;
      if (type === 'IN' && !validIn.includes(movement)) {
        console.log('  INVALID IN:', movement, 'at row', r);
        invalid++;
      }
      if (type === 'OUT' && !validOut.includes(movement)) {
        console.log('  INVALID OUT:', movement, 'at row', r);
        invalid++;
      }
    }
    console.log('  Invalid movement types found:', invalid);
  }

  console.log('');
  console.log('=== VERIFICATION COMPLETE ===');
}

verify().catch(e => {
  console.error('ERROR:', e.message);
  process.exit(1);
});
"

echo.
echo ========================================
pause