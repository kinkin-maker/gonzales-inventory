const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const src = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
const ts = new Date().toISOString().replace(/[:.]/g, '-');
const dst = path.join(__dirname, 'data', 'backups', 'before-cleanup-' + ts + '.xlsx');

// Backup first
fs.copyFileSync(src, dst);
console.log('Backed up to:', dst);

// Create BRAND NEW workbook (don't try to clear existing - just start fresh)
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

// Column width configuration per sheet (min 10 for all)
const columnWidths = {
  ITEM_MASTER: [12, 16, 38, 16, 10, 12, 12, 12, 24],
  TRANSACTION_LOG: [14, 24, 14, 16, 10, 16, 12, 26, 60, 14, 14],
  STOCK_BALANCE: [14, 16, 38, 16, 10, 12, 12, 12, 12, 12, 12, 12],
  PHYSICAL_COUNTS: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60],
  AUDIT_LOG: [14, 24, 14, 14, 20, 70],
  SETTINGS: [30, 50]
};

// Apply consistent formatting to all sheets (styling only - columns already set)
function formatSheet(sheet, sheetName) {
  if (!sheet || sheet.rowCount === 0) return;

  const widths = columnWidths[sheetName] || [];

  // Style header row (row 1)
  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  headerRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF1E88E5' }
  };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  headerRow.height = 25;

  // DO NOT set views here - will be set at the very end for proper serialization

  // Auto-filter
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: sheet.columnCount }
  };

  // Format data rows
  for (let r = 2; r <= sheet.rowCount; r++) {
    const row = sheet.getRow(r);
    row.alignment = { vertical: 'top', wrapText: true };
    row.height = 20;

    row.eachCell((cell, colNum) => {
      const headerCell = sheet.getRow(1).getCell(colNum);
      const headerName = headerCell.value ? String(headerCell.value).toLowerCase() : '';

      // Right-align number columns
      const numberHeaders = ['openingqty', 'reorderlevel', 'quantity', 'totalin', 'totalout', 'totaladjust', 'onhand', 'systemqty', 'physicalqty', 'variance'];
      if (numberHeaders.some(h => headerName.includes(h))) {
        cell.alignment = { ...cell.alignment, horizontal: 'right', vertical: 'top', wrapText: true };
        if (cell.value !== null && cell.value !== undefined && !isNaN(Number(cell.value))) {
          cell.numFmt = '#,##0';
        }
      }

      // Wrap text for long text columns
      const wrapHeaders = ['remarks', 'details', 'description'];
      if (wrapHeaders.some(h => headerName.includes(h))) {
        cell.alignment = { ...cell.alignment, wrapText: true, vertical: 'top' };
      }
    });
  }

  // STOCK_BALANCE specific formatting
  if (sheetName === 'STOCK_BALANCE' && sheet.rowCount > 1) {
    for (let r = 2; r <= sheet.rowCount; r++) {
      for (let c = 6; c <= 11; c++) {
        const cell = sheet.getRow(r).getCell(c);
        if (cell.value !== null && cell.value !== undefined) {
          cell.numFmt = '#,##0';
        }
      }
      const statusCell = sheet.getRow(r).getCell(12);
      if (statusCell.value === 'REORDER' || (statusCell.formula && statusCell.formula.includes('REORDER'))) {
        statusCell.font = { bold: true, color: { argb: 'FFE53935' } };
        statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFBE9E7' } };
      } else if (statusCell.value === 'OK' || (statusCell.formula && statusCell.formula.includes('OK'))) {
        statusCell.font = { bold: true, color: { argb: 'FF43A047' } };
        statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5E9' } };
      }
    }
  }
}

// Create all sheets with headers - SET COLUMNS FIRST
for (const [key, def] of Object.entries(SHEETS)) {
  const sheet = wb.addWorksheet(def.name);
  // SET COLUMNS BEFORE ADDING ROWS - this forces <cols> in XML
  // columnWidths arrays contain numbers directly, not objects
  const widths = columnWidths[def.name] || [];
  const colDefs = widths.map(w => ({ width: w, customWidth: true }));
  sheet.columns = colDefs;

  sheet.addRow(def.headers);
  formatSheet(sheet, def.name);
}

// Seed 4 items
const itemSheet = wb.getWorksheet('ITEM_MASTER');
const items = [
  ['ITM-001', '5GAL-PUR', '5-Gallon Purified Water (Filled)', 'Gallons', 'gal', 100, 20, 'Active', new Date().toISOString()],
  ['ITM-002', '5GAL-EMP', '5-Gallon Empty Container (Returned)', 'Containers', 'pcs', 50, 10, 'Active', new Date().toISOString()],
  ['ITM-003', 'CAP-5GAL', '5-Gallon Cap', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
  ['ITM-004', 'SEAL-5GAL', '5-Gallon Seal', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
];
items.forEach(row => itemSheet.addRow(row));
formatSheet(itemSheet, 'ITEM_MASTER');

// Seed 3 transactions
const txnSheet = wb.getWorksheet('TRANSACTION_LOG');
const txns = [
  ['TXN-001', new Date(Date.now() - 86400000 * 3).toISOString(), 'ITM-001', '5GAL-PUR', 'IN', 'Delivery', 50, 'IN-001', 'Delivery from supplier', 'USR-DIRECT', 'Staff'],
  ['TXN-002', new Date(Date.now() - 86400000 * 2).toISOString(), 'ITM-001', '5GAL-PUR', 'OUT', 'Sold', 20, 'OUT-001', 'Walk-in customer', 'USR-DIRECT', 'Staff'],
  ['TXN-003', new Date(Date.now() - 86400000 * 1).toISOString(), 'ITM-002', '5GAL-EMP', 'IN', 'Delivery', 50, 'IN-002', 'Delivery of empty containers', 'USR-DIRECT', 'Staff'],
];
txns.forEach(row => txnSheet.addRow(row));
formatSheet(txnSheet, 'TRANSACTION_LOG');

// Settings
const setSheet = wb.getWorksheet('SETTINGS');
[
  ['businessName', 'Gonzales Drinking Water - Arpili Branch'],
  ['businessAddress', 'Balamban, Cebu'],
  ['businessPhone', ''],
  ['autoBackupEnabled', 'true'],
  ['lowStockAlertEnabled', 'true'],
  ['sessionTimeoutMinutes', '30']
].forEach(r => setSheet.addRow(r));
formatSheet(setSheet, 'SETTINGS');

// Format empty sheets - set columns first
['STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG'].forEach(name => {
  const sheet = wb.getWorksheet(name);
  if (sheet) {
    const widths = columnWidths[name] || [];
    const colDefs = widths.map(w => ({ width: w, customWidth: true }));
    sheet.columns = colDefs;
    formatSheet(sheet, name);
  }
});

// Populate STOCK_BALANCE with formulas and cached results
const balanceSheet = wb.getWorksheet('STOCK_BALANCE');
const itemSheet2 = wb.getWorksheet('ITEM_MASTER');
const txnSheet2 = wb.getWorksheet('TRANSACTION_LOG');

const txnColC = 'C:C'; // itemId
const txnColE = 'E:E'; // type
const txnColG = 'G:G'; // quantity

const items2 = [];
itemSheet2.eachRow((row, rowNum) => {
  if (rowNum > 1) {
    const status = row.getCell(8).value;
    if (status === 'Active') {
      items2.push({
        id: row.getCell(1).value,
        itemCode: row.getCell(2).value,
        description: row.getCell(3).value,
        category: row.getCell(4).value,
        unit: row.getCell(5).value,
        openingQty: Number(row.getCell(6).value) || 0,
        reorderLevel: Number(row.getCell(7).value) || 0
      });
    }
  }
});

// Read transactions for cached results
const transactions2 = [];
txnSheet2.eachRow((row, rowNum) => {
  if (rowNum > 1) {
    transactions2.push({
      itemId: row.getCell(3).value,
      type: row.getCell(5).value,
      quantity: Number(row.getCell(7).value) || 0
    });
  }
});

for (const item of items2) {
  let totalIn = 0, totalOut = 0, totalAdjust = 0;
  for (const t of transactions2) {
    if (t.itemId === item.id) {
      if (t.type === 'IN') totalIn += t.quantity;
      else if (t.type === 'OUT') totalOut += t.quantity;
      else if (t.type === 'ADJUST') totalAdjust += t.quantity;
    }
  }
  const onHand = item.openingQty + totalIn - totalOut + totalAdjust;
  const status = onHand <= item.reorderLevel ? 'REORDER' : 'OK';
  const rowNum = balanceSheet.rowCount + 1;

  balanceSheet.addRow([
    item.id,
    item.itemCode,
    item.description,
    item.category,
    item.unit,
    item.openingQty,
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"IN")`, result: totalIn },
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"OUT")`, result: totalOut },
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"ADJUST")`, result: totalAdjust },
    { formula: `F${rowNum}+G${rowNum}-H${rowNum}+I${rowNum}`, result: onHand },
    item.reorderLevel,
    { formula: `IF(J${rowNum}<=K${rowNum},"REORDER","OK")`, result: status }
  ]);
}
formatSheet(balanceSheet, 'STOCK_BALANCE');

// SET FREEZE PANES AT THE VERY END - after all data populated
// Use topLeftCell which is often required for freeze panes to serialize
['ITEM_MASTER', 'TRANSACTION_LOG', 'STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG', 'SETTINGS'].forEach(name => {
  const sheet = wb.getWorksheet(name);
  if (sheet) {
    sheet.views = [{
      state: 'frozen',
      xSplit: 0,
      ySplit: 1,
      topLeftCell: 'A2',
      activeCell: 'A2',
      tabSelected: true,
      showGridLines: true,
      showRowColHeaders: true
    }];
  }
});

// Save fresh workbook
wb.xlsx.writeFile(src).then(() => {
  console.log('Clean workbook created with 4 items and 3 transactions');
});