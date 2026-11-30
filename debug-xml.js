const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

// Test: Create workbook like cleanup_workbook.js does
const wb = new ExcelJS.Workbook();

// Define all sheets
const SHEETS = {
  ITEM_MASTER: { name: 'ITEM_MASTER', headers: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt'] },
  TRANSACTION_LOG: { name: 'TRANSACTION_LOG', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username'] },
  STOCK_BALANCE: { name: 'STOCK_BALANCE', headers: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status'] },
  PHYSICAL_COUNTS: { name: 'PHYSICAL_COUNTS', headers: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'] },
  AUDIT_LOG: { name: 'AUDIT_LOG', headers: ['id', 'timestamp', 'userId', 'username', 'action', 'details'] },
  SETTINGS: { name: 'SETTINGS', headers: ['key', 'value'] }
};

const columnWidths = {
  ITEM_MASTER: [12, 16, 38, 16, 10, 12, 12, 12, 24],
  TRANSACTION_LOG: [14, 24, 14, 16, 10, 16, 12, 26, 60, 14, 14],
  STOCK_BALANCE: [14, 16, 38, 16, 10, 12, 12, 12, 12, 12, 12, 12],
  PHYSICAL_COUNTS: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60],
  AUDIT_LOG: [14, 24, 14, 14, 20, 70],
  SETTINGS: [30, 50]
};

// Create all sheets with headers - SET COLUMNS FIRST
for (const [key, def] of Object.entries(SHEETS)) {
  const sheet = wb.addWorksheet(def.name);
  const widths = columnWidths[def.name] || [];
  const colDefs = widths.map(w => ({ width: w, customWidth: true }));
  sheet.columns = colDefs;

  sheet.addRow(def.headers);
  sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }];
}

const testFile = path.join(__dirname, 'test-xml.xlsx');
wb.xlsx.writeFile(testFile).then(() => {
  const zip = new AdmZip(testFile);
  const sheets = ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet4.xml', 'xl/worksheets/sheet5.xml', 'xl/worksheets/sheet6.xml'];

  for (const s of sheets) {
    const entry = zip.getEntry(s);
    if (entry) {
      const xml = zip.readAsText(entry);
      console.log('===', s, '===');
      const colsMatch = xml.match(/<cols>[\s\S]*?<\/cols>/);
      console.log('COLS:', colsMatch ? colsMatch[0] : 'MISSING');
      const viewMatch = xml.match(/<sheetView[^>]*>/);
      console.log('SHEETVIEW:', viewMatch ? viewMatch[0] : 'MISSING');
      console.log('');
    }
  }

  fs.unlinkSync(testFile);
});