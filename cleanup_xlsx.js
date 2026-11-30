const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const src = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
const ts = new Date().toISOString().replace(/[:.]/g, '-');
const dst = path.join(__dirname, 'data', 'backups', 'before-cleanup-' + ts + '.xlsx');

// Backup first
fs.copyFileSync(src, dst);
console.log('Backed up to:', dst);

// Create workbook with xlsx (SheetJS) - it properly handles freeze panes
const wb = XLSX.utils.book_new();

// Define all sheets
const SHEETS = {
  ITEM_MASTER: {
    headers: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt'],
    widths: [12, 16, 38, 16, 10, 12, 12, 12, 24]
  },
  TRANSACTION_LOG: {
    headers: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username'],
    widths: [14, 24, 14, 16, 10, 16, 12, 26, 60, 14, 14]
  },
  STOCK_BALANCE: {
    headers: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status'],
    widths: [14, 16, 38, 16, 10, 12, 12, 12, 12, 12, 12, 12]
  },
  PHYSICAL_COUNTS: {
    headers: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks'],
    widths: [14, 24, 14, 16, 16, 12, 12, 12, 26, 14, 60]
  },
  AUDIT_LOG: {
    headers: ['id', 'timestamp', 'userId', 'username', 'action', 'details'],
    widths: [14, 24, 14, 14, 20, 70]
  },
  SETTINGS: {
    headers: ['key', 'value'],
    widths: [30, 50]
  }
};

// Seed data
const items = [
  ['ITM-001', '5GAL-PUR', '5-Gallon Purified Water (Filled)', 'Gallons', 'gal', 100, 20, 'Active', new Date().toISOString()],
  ['ITM-002', '5GAL-EMP', '5-Gallon Empty Container (Returned)', 'Containers', 'pcs', 50, 10, 'Active', new Date().toISOString()],
  ['ITM-003', 'CAP-5GAL', '5-Gallon Cap', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
  ['ITM-004', 'SEAL-5GAL', '5-Gallon Seal', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
];

const txns = [
  ['TXN-001', new Date(Date.now() - 86400000 * 3).toISOString(), 'ITM-001', '5GAL-PUR', 'IN', 'Delivery', 50, 'IN-001', 'Delivery from supplier', 'USR-DIRECT', 'Staff'],
  ['TXN-002', new Date(Date.now() - 86400000 * 2).toISOString(), 'ITM-001', '5GAL-PUR', 'OUT', 'Sold', 20, 'OUT-001', 'Walk-in customer', 'USR-DIRECT', 'Staff'],
  ['TXN-003', new Date(Date.now() - 86400000 * 1).toISOString(), 'ITM-002', '5GAL-EMP', 'IN', 'Delivery', 50, 'IN-002', 'Delivery of empty containers', 'USR-DIRECT', 'Staff'],
];

const settings = [
  ['businessName', 'Gonzales Drinking Water - Arpili Branch'],
  ['businessAddress', 'Balamban, Cebu'],
  ['businessPhone', ''],
  ['autoBackupEnabled', 'true'],
  ['lowStockAlertEnabled', 'true'],
  ['sessionTimeoutMinutes', '30']
];

// Add sheets with data
const itemData = [SHEETS.ITEM_MASTER.headers, ...items];
const itemSheet = XLSX.utils.aoa_to_sheet(itemData);
itemSheet['!cols'] = SHEETS.ITEM_MASTER.widths.map(w => ({ wch: w }));
itemSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, itemSheet, 'ITEM_MASTER');

const txnData = [SHEETS.TRANSACTION_LOG.headers, ...txns];
const txnSheet = XLSX.utils.aoa_to_sheet(txnData);
txnSheet['!cols'] = SHEETS.TRANSACTION_LOG.widths.map(w => ({ wch: w }));
txnSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, txnSheet, 'TRANSACTION_LOG');

const settingsData = [SHEETS.SETTINGS.headers, ...settings];
const setSheet = XLSX.utils.aoa_to_sheet(settingsData);
setSheet['!cols'] = SHEETS.SETTINGS.widths.map(w => ({ wch: w }));
setSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, setSheet, 'SETTINGS');

// Empty sheets with freeze panes
const balanceSheet = XLSX.utils.aoa_to_sheet([SHEETS.STOCK_BALANCE.headers]);
balanceSheet['!cols'] = SHEETS.STOCK_BALANCE.widths.map(w => ({ wch: w }));
balanceSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, balanceSheet, 'STOCK_BALANCE');

const pcSheet = XLSX.utils.aoa_to_sheet([SHEETS.PHYSICAL_COUNTS.headers]);
pcSheet['!cols'] = SHEETS.PHYSICAL_COUNTS.widths.map(w => ({ wch: w }));
pcSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, pcSheet, 'PHYSICAL_COUNTS');

const auditSheet = XLSX.utils.aoa_to_sheet([SHEETS.AUDIT_LOG.headers]);
auditSheet['!cols'] = SHEETS.AUDIT_LOG.widths.map(w => ({ wch: w }));
auditSheet['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
XLSX.utils.book_append_sheet(wb, auditSheet, 'AUDIT_LOG');

// Write
XLSX.writeFile(wb, src);
console.log('Clean workbook created with xlsx (SheetJS) - freeze panes should work');