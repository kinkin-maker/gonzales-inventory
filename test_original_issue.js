const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const AdmZip = require('adm-zip');

// Replicate the EXACT code from cleanup_workbook.js
const columnWidths = {
  ITEM_MASTER: [12, 16, 38, 16, 8, 12, 12, 12, 24],
  TRANSACTION_LOG: [14, 24, 14, 16, 8, 16, 12, 26, 60, 14, 14],
  STOCK_BALANCE: [14, 16, 38, 16, 8, 12, 12, 12, 12, 12, 12, 12],
  PHYSICAL_COUNTS: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60],
  AUDIT_LOG: [14, 24, 14, 14, 20, 70],
  SETTINGS: [30, 50]
};

const SHEETS = {
  ITEM_MASTER: { name: 'ITEM_MASTER', headers: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt'] },
  TRANSACTION_LOG: { name: 'TRANSACTION_LOG', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username'] },
  STOCK_BALANCE: { name: 'STOCK_BALANCE', headers: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status'] },
  PHYSICAL_COUNTS: { name: 'PHYSICAL_COUNTS', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'] },
  AUDIT_LOG: { name: 'AUDIT_LOG', headers: ['id', 'timestamp', 'userId', 'username', 'action', 'details'] },
  SETTINGS: { name: 'SETTINGS', headers: ['key', 'value'] }
};

const wb = new ExcelJS.Workbook();

// This is the EXACT code from cleanup_workbook.js lines 113-122
for (const [key, def] of Object.entries(SHEETS)) {
  const sheet = wb.addWorksheet(def.name);
  // SET COLUMNS BEFORE ADDING ROWS - this forces <cols> in XML
  const widths = columnWidths[def.name] || [];
  const colDefs = widths.map(w => ({ width: w.width, customWidth: true }));  // BUG: w.width is undefined!
  sheet.columns = colDefs;
  sheet.addRow(def.headers);
}

const outputPath = path.join(__dirname, 'test_original_issue.xlsx');
wb.xlsx.writeFile(outputPath).then(() => {
  console.log('Test workbook saved to:', outputPath);

  // Unzip and inspect the XML
  const zip = new AdmZip(outputPath);
  const entries = zip.getEntries();

  // Look at sheet XML files
  entries.forEach(entry => {
    if (entry.entryName.startsWith('xl/worksheets/sheet') && entry.entryName.endsWith('.xml')) {
      const xml = entry.getData().toString('utf8');
      console.log('\n=== ' + entry.entryName + ' ===');
      console.log(xml);
    }
  });
}).catch(err => {
  console.error('Error:', err);
});