@echo off
cd /d "C:\Users\wilki\Refilling station\web"

echo ========================================
echo FIXING FREEZE PANES AND RUNNING TESTS
echo ========================================

echo.
echo [1/4] Running freeze pane fix...
node -e "
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const src = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
const ts = new Date().toISOString().replace(/[:.]/g, '-');
const dst = path.join(__dirname, 'data', 'backups', 'before-cleanup-' + ts + '.xlsx');

fs.copyFileSync(src, dst);
console.log('Backed up to:', dst);

const wb = new ExcelJS.Workbook();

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

function formatSheet(sheet, sheetName) {
  if (!sheet || sheet.rowCount === 0) return;
  const widths = columnWidths[sheetName] || [];
  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E88E5' } };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  headerRow.height = 25;
  sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: sheet.columnCount } };
  for (let r = 2; r <= sheet.rowCount; r++) {
    const row = sheet.getRow(r);
    row.alignment = { vertical: 'top', wrapText: true };
    row.height = 20;
    row.eachCell((cell, colNum) => {
      const headerCell = sheet.getRow(1).getCell(colNum);
      const headerName = headerCell.value ? String(headerCell.value).toLowerCase() : '';
      const numberHeaders = ['openingqty', 'reorderlevel', 'quantity', 'totalin', 'totalout', 'totaladjust', 'onhand', 'systemqty', 'physicalqty', 'variance'];
      if (numberHeaders.some(h => headerName.includes(h))) {
        cell.alignment = { ...cell.alignment, horizontal: 'right', vertical: 'top', wrapText: true };
        if (cell.value !== null && cell.value !== undefined && !isNaN(Number(cell.value))) cell.numFmt = '#,##0';
      }
      const wrapHeaders = ['remarks', 'details', 'description'];
      if (wrapHeaders.some(h => headerName.includes(h))) cell.alignment = { ...cell.alignment, wrapText: true, vertical: 'top' };
    });
  }
  if (sheet.rowCount > 1 && sheetName === 'STOCK_BALANCE') {
    for (let r = 2; r <= sheet.rowCount; r++) {
      for (let c = 6; c <= 11; c++) {
        const cell = sheet.getRow(r).getCell(c);
        if (cell.value !== null && cell.value !== undefined) cell.numFmt = '#,##0';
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

const wb = new ExcelJS.Workbook();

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

const wb = new ExcelJS.Workbook();

for (const [key, def] of Object.entries(SHEETS)) {
  const sheet = wb.addWorksheet(def.name);
  const widths = columnWidths[def.name] || [];
  const colDefs = widths.map(w => ({ width: w, customWidth: true }));
  sheet.columns = colDefs;
  sheet.addRow(def.headers);
  sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' }];
}

const itemSheet = wb.getWorksheet('ITEM_MASTER');
const items = [
  ['ITM-001', '5GAL-PUR', '5-Gallon Purified Water (Filled)', 'Gallons', 'gal', 100, 20, 'Active', new Date().toISOString()],
  ['ITM-002', '5GAL-EMP', '5-Gallon Empty Container (Returned)', 'Containers', 'pcs', 50, 10, 'Active', new Date().toISOString()],
  ['ITM-003', 'CAP-5GAL', '5-Gallon Cap', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
  ['ITM-004', 'SEAL-5GAL', '5-Gallon Seal', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
];
items.forEach(row => itemSheet.addRow(row));

const txnSheet = wb.getWorksheet('TRANSACTION_LOG');
const txns = [
  ['TXN-001', new Date(Date.now() - 86400000 * 3).toISOString(), 'ITM-001', '5GAL-PUR', 'IN', 'Delivery', 50, 'IN-001', 'Delivery from supplier', 'USR-DIRECT', 'Staff'],
  ['TXN-002', new Date(Date.now() - 86400000 * 2).toISOString(), 'ITM-001', '5GAL-PUR', 'OUT', 'Sold', 20, 'OUT-001', 'Walk-in customer', 'USR-DIRECT', 'Staff'],
  ['TXN-003', new Date(Date.now() - 86400000 * 1).toISOString(), 'ITM-002', '5GAL-EMP', 'IN', 'Delivery', 50, 'IN-002', 'Delivery of empty containers', 'USR-DIRECT', 'Staff'],
];
txns.forEach(row => txnSheet.addRow(row));

const setSheet = wb.getWorksheet('SETTINGS');
[['businessName', 'Gonzales Drinking Water - Arpili Branch'], ['businessAddress', 'Balamban, Cebu'], ['businessPhone', ''], ['autoBackupEnabled', 'true'], ['lowStockAlertEnabled', 'true'], ['sessionTimeoutMinutes', '30']].forEach(r => setSheet.addRow(r));

['STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG'].forEach(name => {
  const sheet = wb.getWorksheet(name);
  if (sheet) {
    const widths = columnWidths[name] || [];
    const colDefs = widths.map(w => ({ width: w, customWidth: true }));
    sheet.columns = colDefs;
  }
});

const balanceSheet = wb.getWorksheet('STOCK_BALANCE');
const itemSheet2 = wb.getWorksheet('ITEM_MASTER');
const txnSheet2 = wb.getWorksheet('TRANSACTION_LOG');
const txnColC = 'C:C'; const txnColE = 'E:E'; const txnColG = 'G:G';
const items2 = [];
itemSheet2.eachRow((row, rowNum) => {
  if (rowNum > 1) {
    const status = row.getCell(8).value;
    if (status === 'Active') {
      items2.push({ id: row.getCell(1).value, itemCode: row.getCell(2).value, description: row.getCell(3).value, category: row.getCell(4).value, unit: row.getCell(5).value, openingQty: Number(row.getCell(6).value) || 0, reorderLevel: Number(row.getCell(7).value) || 0 });
    }
  }
});
const transactions2 = [];
txnSheet2.eachRow((row, rowNum) => {
  if (rowNum > 1) {
    transactions2.push({ itemId: row.getCell(3).value, type: row.getCell(5).value, quantity: Number(row.getCell(7).value) || 0 });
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
  balanceSheet.addRow([item.id, item.itemCode, item.description, item.category, item.unit, item.openingQty,
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},'IN')`, result: totalIn },
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},'OUT')`, result: totalOut },
    { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},'ADJUST')`, result: totalAdjust },
    { formula: `F${rowNum}+G${rowNum}-H${rowNum}+I${rowNum}`, result: onHand },
    item.reorderLevel,
    { formula: `IF(J${rowNum}<=K${rowNum},'REORDER','OK')`, result: status }
  ]);
})

['ITEM_MASTER', 'TRANSACTION_LOG', 'STOCK_BALANCE', 'PHYSICAL_COUNTS', 'AUDIT_LOG', 'SETTINGS'].forEach(name => {
  const sheet = wb.getWorksheet(name);
  if (sheet) {
    const widths = columnWidths[name] || [];
    const headerRow = sheet.getRow(1);
    headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E88E5' } };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    headerRow.height = 25;
    sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: sheet.columnCount } };
    for (let r = 2; r <= sheet.rowCount; r++) {
      const row = sheet.getRow(r);
      row.alignment = { vertical: 'top', wrapText: true };
      row.height = 20;
      row.eachCell((cell, colNum) => {
        const headerCell = sheet.getRow(1).getCell(colNum);
        const headerName = headerCell.value ? String(headerCell.value).toLowerCase() : '';
        const numberHeaders = ['openingqty', 'reorderlevel', 'quantity', 'totalin', 'totalout', 'totaladjust', 'onhand', 'systemqty', 'physicalqty', 'variance'];
        if (numberHeaders.some(h => headerName.includes(h))) {
          cell.alignment = { ...cell.alignment, horizontal: 'right', vertical: 'top', wrapText: true };
          if (cell.value !== null && cell.value !== undefined && !isNaN(Number(cell.value))) cell.numFmt = '#,##0';
        }
        const wrapHeaders = ['remarks', 'details', 'description'];
        if (wrapHeaders.some(h => headerName.includes(h))) cell.alignment = { ...cell.alignment, wrapText: true, vertical: 'top' };
      });
    }
    if (sheet.rowCount > 1 && name === 'STOCK_BALANCE') {
      for (let r = 2; r <= sheet.rowCount; r++) {
        for (let c = 6; c <= 11; c++) {
          const cell = sheet.getRow(r).getCell(c);
          if (cell.value !== null && cell.value !== undefined) cell.numFmt = '#,##0';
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
    sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2', tabSelected: true, showGridLines: true, showRowColHeaders: true }];
  }
});

wb.views = [{ xWindow: 240, yWindow: 105, windowWidth: 19020, windowHeight: 11340, firstSheet: 0, activeTab: 0 }];

const src = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
wb.xlsx.writeFile(src).then(() => {
  console.log('Clean workbook created with 4 items and 3 transactions');
});
"