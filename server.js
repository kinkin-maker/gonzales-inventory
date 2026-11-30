/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * server.js - Express server with ExcelJS backend
 * Data stored in web/data/GonzalesInventory.xlsx
 */

const express = require('express');
const path = require('path');
const fs = require('fs').promises;
const fsSync = require('fs');
const ExcelJS = require('exceljs');
const cors = require('cors');

const app = express();

// Support --data-dir CLI arg or DATA_DIR env var for test isolation
const CLI_DATA_DIR = process.argv.find(arg => arg.startsWith('--data-dir='))?.split('=')[1];
const ENV_DATA_DIR = process.env.DATA_DIR;
const DATA_DIR = CLI_DATA_DIR || ENV_DATA_DIR || path.join(__dirname, 'data');
const BACKUP_DIR = path.join(DATA_DIR, 'backups');
const EXCEL_FILE = path.join(DATA_DIR, 'GonzalesInventory.xlsx');
const TEMP_FILE = path.join(DATA_DIR, 'GonzalesInventory.tmp.xlsx');

// Support --port CLI arg for test isolation
const CLI_PORT = process.argv.find(arg => arg.startsWith('--port='))?.split('=')[1];
const PORT = parseInt(CLI_PORT) || 8000;

// Middleware
app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(__dirname));

// ============================================================
// EXCEL WORKBOOK MANAGEMENT
// ============================================================

let workbook = null;
let isSaving = false;

// Sheet definitions matching the paper scope
const SHEETS = {
  ITEM_MASTER: {
    name: 'ITEM_MASTER',
    headers: ['id', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'reorderLevel', 'status', 'createdAt']
  },
  TRANSACTION_LOG: {
    name: 'TRANSACTION_LOG',
    headers: ['id', 'timestamp', 'itemId', 'itemCode', 'type', 'movementType', 'quantity', 'reference', 'remarks', 'userId', 'username']
  },
  STOCK_BALANCE: {
    name: 'STOCK_BALANCE',
    headers: ['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status']
  },
  PHYSICAL_COUNTS: {
    name: 'PHYSICAL_COUNTS',
    headers: ['id', 'timestamp', 'itemId', 'itemCode', 'countDate', 'systemQty', 'physicalQty', 'variance', 'adjustmentRef', 'adjustedBy', 'remarks']
  },
  AUDIT_LOG: {
    name: 'AUDIT_LOG',
    headers: ['id', 'timestamp', 'userId', 'username', 'action', 'details']
  },
  SETTINGS: {
    name: 'SETTINGS',
    headers: ['key', 'value']
  }
};

// Default settings
const DEFAULT_SETTINGS = {
  businessName: 'Gonzales Drinking Water - Arpili Branch',
  businessAddress: 'Balamban, Cebu',
  businessPhone: '',
  autoBackupEnabled: 'true',
  lowStockAlertEnabled: 'true',
  sessionTimeoutMinutes: '30'
};

// ============================================================
// WORKBOOK INITIALIZATION
// ============================================================

async function ensureDirectories() {
  await fs.mkdir(DATA_DIR, { recursive: true });
  await fs.mkdir(BACKUP_DIR, { recursive: true });
}

async function createBackupCopy() {
  const timestamp = new Date().toISOString().replace(/[:.]/g, '-');
  const backupFile = path.join(BACKUP_DIR, `GonzalesInventory-backup-${timestamp}.xlsx`);
  try {
    await fs.copyFile(EXCEL_FILE, backupFile);
    console.log(`[BACKUP] Created: ${backupFile}`);
  } catch (e) {
    if (e.code !== 'ENOENT') console.error('[BACKUP] Failed:', e.message);
  }
}

async function initializeWorkbook() {
  await ensureDirectories();

  // Create backup on startup
  await createBackupCopy();

  workbook = new ExcelJS.Workbook();

  try {
    // Try to load existing workbook
    await workbook.xlsx.readFile(EXCEL_FILE);
    console.log('[EXCEL] Loaded existing workbook');

    // Validate and repair sheets
    await validateAndRepairSheets();
  } catch (e) {
    if (e.code === 'ENOENT' || e.message.includes('not found')) {
      console.log('[EXCEL] Creating new workbook');
      await createNewWorkbook();
    } else {
      console.error('[EXCEL] Error loading workbook:', e.message);
      throw e;
    }
  }

  return workbook;
}

async function createNewWorkbook() {
  workbook = new ExcelJS.Workbook();

  // Create all sheets
  for (const [key, def] of Object.entries(SHEETS)) {
    const sheet = workbook.addWorksheet(def.name);
    sheet.addRow(def.headers);
    formatSheet(sheet, def.name);
  }

  // Add default settings
  const settingsSheet = workbook.getWorksheet('SETTINGS');
  for (const [key, value] of Object.entries(DEFAULT_SETTINGS)) {
    settingsSheet.addRow([key, value]);
  }
  formatSheet(settingsSheet, 'SETTINGS');

  // Add sample items
  await addSampleItems();

  await saveWorkbook();
}

// Apply consistent formatting to all sheets
function formatSheet(sheet, sheetName) {
  if (!sheet || sheet.rowCount === 0) return;

  // Column width configuration per sheet
  const columnWidths = {
    ITEM_MASTER: [
      { width: 12 },    // id
      { width: 16 },    // itemCode
      { width: 38 },    // description
      { width: 16 },    // category
      { width: 8 },     // unit
      { width: 12 },    // openingQty
      { width: 12 },    // reorderLevel
      { width: 12 },    // status
      { width: 24 }     // createdAt
    ],
    TRANSACTION_LOG: [
      { width: 14 },    // id
      { width: 24 },    // timestamp
      { width: 14 },    // itemId
      { width: 16 },    // itemCode
      { width: 8 },     // type
      { width: 16 },    // movementType
      { width: 12 },    // quantity
      { width: 26 },    // reference
      { width: 60 },    // remarks
      { width: 14 },    // userId
      { width: 14 }     // username
    ],
    STOCK_BALANCE: [
      { width: 14 },    // itemId
      { width: 16 },    // itemCode
      { width: 38 },    // description
      { width: 16 },    // category
      { width: 8 },     // unit
      { width: 12 },    // openingQty
      { width: 12 },    // totalIn
      { width: 12 },    // totalOut
      { width: 12 },    // totalAdjust
      { width: 12 },    // onHand
      { width: 12 },    // reorderLevel
      { width: 12 }     // status
    ],
    PHYSICAL_COUNTS: [
      { width: 14 },    // id
      { width: 24 },    // timestamp
      { width: 14 },    // itemId
      { width: 16 },    // itemCode
      { width: 16 },    // countDate
      { width: 12 },    // systemQty
      { width: 12 },    // physicalQty
      { width: 12 },    // variance
      { width: 26 },    // adjustmentRef
      { width: 14 },    // adjustedBy
      { width: 60 }     // remarks
    ],
    AUDIT_LOG: [
      { width: 14 },    // id
      { width: 24 },    // timestamp
      { width: 14 },    // userId
      { width: 14 },    // username
      { width: 20 },    // action
      { width: 70 }     // details
    ],
    SETTINGS: [
      { width: 30 },    // key
      { width: 50 }     // value
    ]
  };

  const widths = columnWidths[sheetName] || [];

  // Apply column widths - define columns array which forces <cols> in XML
  const colDefs = widths.map(w => ({ width: w.width, customWidth: true }));
  // Add defaults for any existing extra columns
  for (let i = widths.length; i < sheet.columnCount; i++) {
    colDefs.push({ width: 15, customWidth: true });
  }
  sheet.columns = colDefs;

  // Also set individual column objects for existing data
  widths.forEach((w, idx) => {
    const col = sheet.getColumn(idx + 1);
    col.width = w.width;
    col.customWidth = true;
  });
  for (let i = widths.length + 1; i <= sheet.columnCount; i++) {
    const col = sheet.getColumn(i);
    col.width = 15;
    col.customWidth = true;
  }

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

  // Freeze header row
  sheet.views = [
    { state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }
  ];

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
        // Format as whole numbers for quantity columns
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
    // Number format for quantity columns (F through J)
    for (let r = 2; r <= sheet.rowCount; r++) {
      for (let c = 6; c <= 11; c++) { // openingQty through reorderLevel
        const cell = sheet.getRow(r).getCell(c);
        if (cell.value !== null && cell.value !== undefined) {
          cell.numFmt = '#,##0';
        }
      }
      // Status column conditional formatting colors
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

// Audit logging function
async function logAudit(action, details, userId = 'system', username = 'system') {
  try {
    const auditSheet = workbook.getWorksheet('AUDIT_LOG');
    if (auditSheet) {
      auditSheet.addRow([
        getNextId('AUD'),
        new Date().toISOString(),
        userId,
        username,
        action,
        details
      ]);
      await saveWorkbook();
    }
  } catch (e) {
    console.error('[AUDIT] Failed to log:', e.message);
  }
}

async function validateAndRepairSheets() {
  for (const [key, def] of Object.entries(SHEETS)) {
    let sheet = workbook.getWorksheet(def.name);
    if (!sheet) {
      console.log(`[REPAIR] Creating missing sheet: ${def.name}`);
      sheet = workbook.addWorksheet(def.name);
      sheet.addRow(def.headers);
      sheet.getRow(1).font = { bold: true };
      continue;
    }

    // Validate headers - ExcelJS eachCell is 1-indexed
    const currentHeaders = [];
    sheet.getRow(1).eachCell((cell, col) => {
      currentHeaders[col - 1] = cell.value;  // Fix: 1-indexed to 0-indexed
    });

    const expectedHeaders = def.headers;
    let headersMatch = true;
    if (currentHeaders.length !== expectedHeaders.length) {
      headersMatch = false;
    } else {
      for (let i = 0; i < expectedHeaders.length; i++) {
        if (currentHeaders[i] !== expectedHeaders[i]) {
          headersMatch = false;
          break;
        }
      }
    }

    if (!headersMatch) {
      console.warn(`[WARN] Sheet ${def.name} has mismatched headers. Expected: ${expectedHeaders.join(',')}, Got: ${currentHeaders.join(',')}`);
    }
  }

  // Recalculate STOCK_BALANCE formulas (does NOT save - caller handles save)
  await recalculateStockBalance();
}

async function recalculateStockBalance() {
  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
  const transactionsSheet = workbook.getWorksheet('TRANSACTION_LOG');

  if (!itemsSheet || !transactionsSheet) return;

  // Get all active items with their computed values
  const items = [];
  itemsSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      const status = row.getCell(8).value;
      if (status === 'Active') {
        items.push({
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

  // Calculate values from transactions (for result)
  const transactions = sheetToJson('TRANSACTION_LOG');

  // Get or create STOCK_BALANCE sheet - clear and reuse (avoid name collision)
  let balanceSheet = workbook.getWorksheet('STOCK_BALANCE');
  if (!balanceSheet) {
    balanceSheet = workbook.addWorksheet('STOCK_BALANCE');
  }
  // Clear all rows including header
  while (balanceSheet.rowCount > 0) {
    balanceSheet.spliceRows(1, 1);
  }

  // Headers
  balanceSheet.addRow(['itemId', 'itemCode', 'description', 'category', 'unit', 'openingQty', 'totalIn', 'totalOut', 'totalAdjust', 'onHand', 'reorderLevel', 'status']);
  balanceSheet.getRow(1).font = { bold: true };
  balanceSheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E88E5' } };
  balanceSheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  balanceSheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 12 } };

  // SUMIFS columns
  const txnColC = 'C:C'; // itemId
  const txnColE = 'E:E'; // type
  const txnColG = 'G:G'; // quantity

  // Pre-calculate for result values
  for (const item of items) {
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of transactions) {
      if (t.itemId === item.id) {
        if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
        else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
        else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
      }
    }
    const onHand = item.openingQty + totalIn - totalOut + totalAdjust;
    const status = onHand <= item.reorderLevel ? 'REORDER' : 'OK';
    const rowNum = balanceSheet.rowCount + 1; // next row number

    balanceSheet.addRow([
      item.id,
      item.itemCode,
      item.description,
      item.category,
      item.unit,
      item.openingQty,
      // TotalIn: SUMIFS formula + result
      { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"IN")`, result: totalIn },
      // TotalOut: SUMIFS formula + result
      { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"OUT")`, result: totalOut },
      // TotalAdjust: SUMIFS formula + result
      { formula: `SUMIFS('TRANSACTION_LOG'!${txnColG},'TRANSACTION_LOG'!${txnColC},"${item.id}",'TRANSACTION_LOG'!${txnColE},"ADJUST")`, result: totalAdjust },
      // OnHand = OpeningQty + TotalIn - TotalOut + TotalAdjust
      { formula: `F${rowNum}+G${rowNum}-H${rowNum}+I${rowNum}`, result: onHand },
      item.reorderLevel,
      // Status: IF(onHand <= reorderLevel, "REORDER", "OK")
      { formula: `IF(J${rowNum}<=K${rowNum},"REORDER","OK")`, result: status }
    ]);
  }

  // Style status column (L)
  balanceSheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      const statusCell = row.getCell(12);
      statusCell.alignment = { horizontal: 'center' };
    }
  });

  // Set fullCalcOnLoad so Excel recalculates on open
  workbook.properties.fullCalcOnLoad = true;
}

async function addSampleItems() {
  const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
  const transactionsSheet = workbook.getWorksheet('TRANSACTION_LOG');

  const items = [
    {
      id: 'ITM-001',
      itemCode: '5GAL-PUR',
      description: '5-Gallon Purified Water (Filled)',
      category: 'Gallons',
      unit: 'gal',
      openingQty: 100,
      reorderLevel: 20,
      status: 'Active'
    },
    {
      id: 'ITM-002',
      itemCode: '5GAL-EMP',
      description: '5-Gallon Empty Container (Returned)',
      category: 'Containers',
      unit: 'pcs',
      openingQty: 50,
      reorderLevel: 10,
      status: 'Active'
    },
    {
      id: 'ITM-003',
      itemCode: 'CAP-5GAL',
      description: '5-Gallon Cap',
      category: 'Accessories',
      unit: 'pcs',
      openingQty: 200,
      reorderLevel: 50,
      status: 'Active'
    },
    {
      id: 'ITM-004',
      itemCode: 'SEAL-5GAL',
      description: '5-Gallon Seal',
      category: 'Accessories',
      unit: 'pcs',
      openingQty: 200,
      reorderLevel: 50,
      status: 'Active'
    }
  ];

  for (const item of items) {
    itemsSheet.addRow([
      item.id, item.itemCode, item.description, item.category,
      item.unit, item.openingQty, item.reorderLevel, item.status,
      new Date().toISOString()
    ]);
  }

  // Sample transactions (NO Opening type - openingQty is in ITEM_MASTER)
  const now = new Date();
  const transactions = [
    {
      id: 'TXN-001',
      timestamp: new Date(now.getTime() - 86400000 * 3).toISOString(),
      itemId: 'ITM-001', itemCode: '5GAL-PUR',
      type: 'IN', movementType: 'Delivery',
      quantity: 50, reference: 'IN-001',
      remarks: 'Delivery from supplier',
      userId: 'USR-DIRECT', username: 'Staff'
    },
    {
      id: 'TXN-002',
      timestamp: new Date(now.getTime() - 86400000 * 2).toISOString(),
      itemId: 'ITM-001', itemCode: '5GAL-PUR',
      type: 'OUT', movementType: 'Sold',
      quantity: 20, reference: 'OUT-001',
      remarks: 'Walk-in customer',
      userId: 'USR-DIRECT', username: 'Staff'
    },
    {
      id: 'TXN-003',
      timestamp: new Date(now.getTime() - 86400000 * 1).toISOString(),
      itemId: 'ITM-002', itemCode: '5GAL-EMP',
      type: 'IN', movementType: 'Delivery',
      quantity: 50, reference: 'IN-002',
      remarks: 'Delivery of empty containers',
      userId: 'USR-DIRECT', username: 'Staff'
    }
  ];

  for (const txn of transactions) {
    transactionsSheet.addRow([
      txn.id, txn.timestamp, txn.itemId, txn.itemCode,
      txn.type, txn.movementType, txn.quantity,
      txn.reference, txn.remarks, txn.userId, txn.username
    ]);
  }

  await saveWorkbook();
}

// ============================================================
// SAVE WITH RETRY & TEMP FILE
// ============================================================

async function saveWorkbook(maxRetries = 5) {
  if (isSaving) {
    // Wait for existing save to complete
    let attempts = 0;
    while (isSaving && attempts < 50) {
      await new Promise(r => setTimeout(r, 100));
      attempts++;
    }
    return;
  }

  isSaving = true;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      // Re-apply formatting to all sheets before saving
      for (const [key, def] of Object.entries(SHEETS)) {
        const sheet = workbook.getWorksheet(def.name);
        if (sheet) formatSheet(sheet, def.name);
      }

      // Write to temp file first
      await workbook.xlsx.writeFile(TEMP_FILE);

      // Atomic rename (replace)
      await fs.rename(TEMP_FILE, EXCEL_FILE);

      console.log('[EXCEL] Saved successfully');
      isSaving = false;
      return;
    } catch (e) {
      if (e.code === 'EBUSY' || e.code === 'EPERM' || e.code === 'EACCES') {
        console.warn(`[EXCEL] File locked (attempt ${attempt}/${maxRetries}), retrying...`);
        await new Promise(r => setTimeout(r, 1000 * attempt));
      } else {
        console.error('[EXCEL] Save error:', e.message);
        isSaving = false;
        throw e;
      }
    }
  }

  isSaving = false;
  throw new Error('Failed to save workbook after retries - file may be open in Excel');
}

// ============================================================
// API HELPERS
// ============================================================

function sheetToJson(sheetName) {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) return [];

  const headers = [];
  sheet.getRow(1).eachCell((cell, col) => {
    headers[col - 1] = cell.value;
  });

  const rows = [];
  sheet.eachRow((row, rowNum) => {
    if (rowNum > 1) {
      const obj = {};
      row.eachCell((cell, col) => {
        obj[headers[col - 1]] = cell.value;
      });
      rows.push(obj);
    }
  });
  return rows;
}

function findRow(sheetName, id) {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) return null;

  let foundRow = null;
  sheet.eachRow((row, rowNum) => {
    if (rowNum > 1 && row.getCell(1).value === id) {
      foundRow = { row, rowNum };
    }
  });
  return foundRow;
}

function getNextId(prefix) {
  return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase();
}

// ============================================================
// API ROUTES
// ============================================================

// Health check
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// Get all items
app.get('/api/items', async (req, res) => {
  try {
    const items = sheetToJson('ITEM_MASTER');
    res.json({ success: true, data: items });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Get single item
app.get('/api/items/:id', async (req, res) => {
  try {
    const items = sheetToJson('ITEM_MASTER');
    const item = items.find(i => i.id === req.params.id);
    if (!item) return res.status(404).json({ success: false, message: 'Item not found' });
    res.json({ success: true, data: item });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Create item
app.post('/api/items', async (req, res) => {
  try {
    const { itemCode, description, category, unit, openingQty, reorderLevel, status } = req.body;

    // Validation
    if (!itemCode || !description || !category || !unit || openingQty === undefined || reorderLevel === undefined) {
      return res.status(400).json({ success: false, message: 'All required fields must be filled' });
    }
    if (!Number.isInteger(Number(openingQty)) || Number(openingQty) < 0) {
      return res.status(400).json({ success: false, message: 'Opening quantity must be a non-negative integer' });
    }
    if (!Number.isInteger(Number(reorderLevel)) || Number(reorderLevel) < 1) {
      return res.status(400).json({ success: false, message: 'Reorder level must be a positive integer' });
    }

    const sheet = workbook.getWorksheet('ITEM_MASTER');
    const existing = sheetToJson('ITEM_MASTER').find(i => i.itemCode === itemCode.toUpperCase());
    if (existing) {
      return res.status(400).json({ success: false, message: 'Item code already exists' });
    }

    const id = getNextId('ITM');
    sheet.addRow([id, itemCode.toUpperCase(), description, category, unit, Number(openingQty), Number(reorderLevel), status || 'Active', new Date().toISOString()]);

    // No opening transaction - openingQty is in ITEM_MASTER only

    await saveWorkbook();
    await recalculateStockBalance();

    // Log audit
    await logAudit('ITEM_CREATED', `Item created: ${itemCode.toUpperCase()} - ${description}, Opening: ${openingQty}, Reorder: ${reorderLevel}`, 'USR-DIRECT', 'Staff');

    res.json({ success: true, data: { id, itemCode, description, category, unit, openingQty, reorderLevel, status }, savedAt: new Date().toISOString() });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Update item
app.put('/api/items/:id', async (req, res) => {
  try {
    const { description, category, unit, reorderLevel, status } = req.body;
    const row = findRow('ITEM_MASTER', req.params.id);

    if (!row) return res.status(404).json({ success: false, message: 'Item not found' });

    // Check if transactions exist
    const transactions = sheetToJson('TRANSACTION_LOG').filter(t => t.itemId === req.params.id);
    const hasTransactions = transactions.length > 0;

    if (hasTransactions) {
      // Cannot change itemCode or openingQty
    }

    const changes = [];
    if (reorderLevel !== undefined) {
      if (!Number.isInteger(Number(reorderLevel)) || Number(reorderLevel) < 1) {
        return res.status(400).json({ success: false, message: 'Reorder level must be a positive integer' });
      }
      row.row.getCell(7).value = Number(reorderLevel);
      changes.push(`Reorder: ${reorderLevel}`);
    }
    if (description) { row.row.getCell(3).value = description; changes.push(`Desc: ${description}`); }
    if (category) { row.row.getCell(4).value = category; changes.push(`Cat: ${category}`); }
    if (unit) { row.row.getCell(5).value = unit; changes.push(`Unit: ${unit}`); }
    if (status) { row.row.getCell(8).value = status; changes.push(`Status: ${status}`); }

    await saveWorkbook();
    await recalculateStockBalance();

    // Log audit
    const itemCode = row.row.getCell(2).value;
    await logAudit('ITEM_UPDATED', `Item updated: ${itemCode} - ${changes.join(', ')}`, 'USR-DIRECT', 'Staff');

    res.json({ success: true, savedAt: new Date().toISOString() });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Deactivate/Delete item
app.delete('/api/items/:id', async (req, res) => {
  try {
    const row = findRow('ITEM_MASTER', req.params.id);
    if (!row) return res.status(404).json({ success: false, message: 'Item not found' });

    // Always set to Inactive - never delete (preserves history)
    row.row.getCell(8).value = 'Inactive';
    await saveWorkbook();
    await recalculateStockBalance();
    res.json({ success: true, message: 'Item marked inactive' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Get transactions
app.get('/api/transactions', async (req, res) => {
  try {
    let transactions = sheetToJson('TRANSACTION_LOG');

    // Apply filters
    if (req.query.itemId) transactions = transactions.filter(t => t.itemId === req.query.itemId);
    if (req.query.type) transactions = transactions.filter(t => t.type === req.query.type);
    if (req.query.movementType) transactions = transactions.filter(t => t.movementType === req.query.movementType);
    if (req.query.dateFrom) transactions = transactions.filter(t => new Date(t.timestamp) >= new Date(req.query.dateFrom));
    if (req.query.dateTo) {
      const to = new Date(req.query.dateTo);
      to.setHours(23, 59, 59, 999);
      transactions = transactions.filter(t => new Date(t.timestamp) <= to);
    }
    if (req.query.reference) {
      const ref = req.query.reference.toLowerCase();
      transactions = transactions.filter(t => String(t.reference).toLowerCase().includes(ref));
    }
    if (req.query.limit) transactions = transactions.slice(0, parseInt(req.query.limit));

    res.json({ success: true, data: transactions });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Stock In
app.post('/api/stock-in', async (req, res) => {
  try {
    const { itemId, quantity, movementType, reference, remarks } = req.body;

    if (!itemId || !quantity || !reference) {
      return res.status(400).json({ success: false, message: 'Item, quantity, and reference are required' });
    }
    if (!Number.isInteger(Number(quantity)) || Number(quantity) <= 0) {
      return res.status(400).json({ success: false, message: 'Quantity must be a positive integer' });
    }
    // Validate movement type for IN
    const validInMovements = ['Opening', 'Delivery'];
    if (movementType && !validInMovements.includes(movementType)) {
      return res.status(400).json({ success: false, message: `Invalid movement type for Stock In. Allowed: ${validInMovements.join(', ')}` });
    }

    const itemRow = findRow('ITEM_MASTER', itemId);
    if (!itemRow) return res.status(404).json({ success: false, message: 'Item not found' });
    if (itemRow.row.getCell(8).value !== 'Active') {
      return res.status(400).json({ success: false, message: 'Item is not active' });
    }

    // Check duplicate reference
    const transactions = sheetToJson('TRANSACTION_LOG');
    if (transactions.find(t => t.reference === reference)) {
      return res.status(400).json({ success: false, message: 'Duplicate reference number' });
    }

    const itemCode = itemRow.row.getCell(2).value;
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    const txnId = getNextId('TXN');

    const username = req.body.username || 'Staff';

    txnSheet.addRow([
      txnId,
      new Date().toISOString(),
      itemId, itemCode,
      'IN', movementType || 'Delivery',
      Number(quantity),
      reference, remarks || '',
      'USR-DIRECT', username
    ]);

    await saveWorkbook();
    await recalculateStockBalance();

    // Log audit
    await logAudit('STOCK_IN', `Stock IN: ${itemCode} - Qty: ${quantity}, Ref: ${reference}, Movement: ${movementType || 'Delivery'}`, 'USR-DIRECT', username);

    res.json({ success: true, transaction: { id: txnId, itemId, quantity: Number(quantity), reference }, savedAt: new Date().toISOString() });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Stock Out
app.post('/api/stock-out', async (req, res) => {
  try {
    const { itemId, quantity, movementType, reference, remarks, overrideReason } = req.body;

    if (!itemId || !quantity || !movementType || !reference) {
      return res.status(400).json({ success: false, message: 'All fields required' });
    }
    if (!Number.isInteger(Number(quantity)) || Number(quantity) <= 0) {
      return res.status(400).json({ success: false, message: 'Quantity must be a positive integer' });
    }
    // Validate movement type for OUT
    const validOutMovements = ['Sold', 'Dispatched', 'Consumed', 'Transferred'];
    if (!validOutMovements.includes(movementType)) {
      return res.status(400).json({ success: false, message: `Invalid movement type for Stock Out. Allowed: ${validOutMovements.join(', ')}` });
    }

    const itemRow = findRow('ITEM_MASTER', itemId);
    if (!itemRow) return res.status(404).json({ success: false, message: 'Item not found' });
    if (itemRow.row.getCell(8).value !== 'Active') {
      return res.status(400).json({ success: false, message: 'Item is not active' });
    }

    // Check duplicate reference
    const transactions = sheetToJson('TRANSACTION_LOG');
    if (transactions.find(t => t.reference === reference)) {
      return res.status(400).json({ success: false, message: 'Duplicate reference number' });
    }

    // Calculate on-hand
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of transactions) {
      if (t.itemId === itemId) {
        if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
        else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
        else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
      }
    }
    const item = itemRow.row;
    const openingQty = Number(item.getCell(6).value) || 0;
    const onHand = openingQty + totalIn - totalOut + totalAdjust;

    const qty = Number(quantity);
    let override = false;

    if (qty > onHand) {
      if (overrideReason && overrideReason.trim()) {
        override = true;
      } else {
        return res.status(400).json({ success: false, message: `Insufficient stock. Available: ${onHand}, Requested: ${qty}` });
      }
    }

    const itemCode = itemRow.row.getCell(2).value;
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    const txnId = getNextId('TXN');

    const username = req.body.username || 'Staff';

    txnSheet.addRow([
      txnId,
      new Date().toISOString(),
      itemId, itemCode,
      'OUT', movementType,
      qty,
      reference,
      (remarks || '') + (override ? ` [OVERRIDE: ${overrideReason}]` : ''),
      'USR-DIRECT', username
    ]);

    await saveWorkbook();
    await recalculateStockBalance();

    // Log audit
    await logAudit(override ? 'STOCK_OUT_OVERRIDE' : 'STOCK_OUT', `Stock OUT: ${itemCode} - Qty: ${qty}, Ref: ${reference}, Movement: ${movementType}${override ? ` [OVERRIDE: ${overrideReason}]` : ''}`, 'USR-DIRECT', username);

    res.json({ success: true, transaction: { id: txnId, itemId, quantity: qty, reference }, override, savedAt: new Date().toISOString() });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Physical Count / Adjustment
app.post('/api/adjustment', async (req, res) => {
  try {
    const { itemId, quantity, reference, remarks, isPhysicalCount, physicalQty, countDate } = req.body;

    // For physical count, quantity is the variance (calculated server-side)
    if (!isPhysicalCount) {
      if (!itemId || quantity === undefined || !reference) {
        return res.status(400).json({ success: false, message: 'Item, quantity, and reference required' });
      }
      if (!Number.isInteger(Number(quantity)) || Number(quantity) === 0) {
        return res.status(400).json({ success: false, message: 'Quantity must be a non-zero integer' });
      }
    } else {
      // Physical count - validate physicalQty and countDate instead
      if (!itemId || physicalQty === undefined || !countDate || !reference) {
        return res.status(400).json({ success: false, message: 'Physical count requires itemId, physicalQty, countDate, and reference' });
      }
      if (!Number.isInteger(Number(physicalQty)) || Number(physicalQty) < 0) {
        return res.status(400).json({ success: false, message: 'Physical quantity must be a non-negative integer' });
      }
    }

    const itemRow = findRow('ITEM_MASTER', itemId);
    if (!itemRow) return res.status(404).json({ success: false, message: 'Item not found' });
    if (itemRow.row.getCell(8).value !== 'Active') {
      return res.status(400).json({ success: false, message: 'Item is not active' });
    }

    // Check duplicate reference
    const transactions = sheetToJson('TRANSACTION_LOG');
    if (transactions.find(t => t.reference === reference)) {
      return res.status(400).json({ success: false, message: 'Duplicate reference number' });
    }

    const itemCode = itemRow.row.getCell(2).value;

    if (isPhysicalCount) {
      if (!physicalQty || !countDate) {
        return res.status(400).json({ success: false, message: 'Physical count requires physicalQty and countDate' });
      }
      if (!Number.isInteger(Number(physicalQty)) || Number(physicalQty) < 0) {
        return res.status(400).json({ success: false, message: 'Physical quantity must be a non-negative integer' });
      }

      // Calculate system qty
      let totalIn = 0, totalOut = 0, totalAdjust = 0;
      for (const t of transactions) {
        if (t.itemId === itemId) {
          if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
          else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
          else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
        }
      }
      const openingQty = Number(itemRow.row.getCell(6).value) || 0;
      const systemQty = openingQty + totalIn - totalOut + totalAdjust;
      const physicalQtyNum = Number(physicalQty);
      const variance = physicalQtyNum - systemQty;

      if (variance === 0) {
        return res.status(400).json({ success: false, message: 'No variance - physical count matches system' });
      }

      const adjRemarks = `Physical count reconciliation - Count Date: ${countDate}, System: ${systemQty}, Physical: ${physicalQtyNum}, Variance: ${variance > 0 ? '+' : ''}${variance}. ${remarks || ''}`;

      const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
      const txnId = getNextId('TXN');

      const username = req.body.username || 'Staff';

      txnSheet.addRow([
        txnId,
        new Date().toISOString(),
        itemId, itemCode,
        'ADJUST', 'Adjustment',
        variance,
        reference,
        adjRemarks,
        'USR-DIRECT', username
      ]);

      // Also write to PHYSICAL_COUNTS sheet
      const physicalSheet = workbook.getWorksheet('PHYSICAL_COUNTS');
      const physicalId = getNextId('PC');
      physicalSheet.addRow([
        physicalId,
        new Date().toISOString(),
        itemId, itemCode,
        countDate,
        systemQty,
        physicalQtyNum,
        variance,
        reference,
        username,
        remarks || ''
      ]);

      await saveWorkbook();
      await recalculateStockBalance();

      // Log audit
      await logAudit('PHYSICAL_COUNT', `Physical count: ${itemCode} - System: ${systemQty}, Physical: ${physicalQtyNum}, Variance: ${variance > 0 ? '+' : ''}${variance}, Ref: ${reference}`, 'USR-DIRECT', username);

      res.json({ success: true, transaction: { id: txnId }, systemQty, physicalQty: physicalQtyNum, variance });
    } else {
      // Regular adjustment
      const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
      const txnId = getNextId('TXN');

      const username = req.body.username || 'Staff';

      txnSheet.addRow([
        txnId,
        new Date().toISOString(),
        itemId, itemCode,
        'ADJUST', 'Adjustment',
        Number(quantity),
        reference,
        remarks || '',
        'USR-DIRECT', username
      ]);

      await saveWorkbook();
      await recalculateStockBalance();

      // Log audit
      await logAudit('ADJUSTMENT', `Adjustment: ${itemCode} - Qty: ${quantity}, Ref: ${reference}`, 'USR-DIRECT', username);

      res.json({ success: true, transaction: { id: txnId }, savedAt: new Date().toISOString() });
    }
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Stock Balance
app.get('/api/balance', async (req, res) => {
  try {
    const balances = sheetToJson('STOCK_BALANCE');
    res.json({ success: true, data: balances });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Dashboard data
// Health check endpoint
app.get('/api/health', async (req, res) => {
  try {
    const stats = await fs.stat(EXCEL_FILE);
    const sheetCounts = {};
    for (const [key, def] of Object.entries(SHEETS)) {
      const sheet = workbook.getWorksheet(def.name);
      sheetCounts[key] = sheet ? sheet.rowCount - 1 : 0;
    }
    res.json({
      success: true,
      file: EXCEL_FILE,
      size: stats.size,
      lastModified: stats.mtime.toISOString(),
      sheetRowCounts: sheetCounts,
      serverTime: new Date().toISOString()
    });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Dashboard data
app.get('/api/dashboard', async (req, res) => {
  try {
    const items = sheetToJson('ITEM_MASTER').filter(i => i.status === 'Active');
    const balances = sheetToJson('STOCK_BALANCE');
    const lowStock = balances.filter(b => b.status === 'REORDER');
    const recentMovements = sheetToJson('TRANSACTION_LOG').slice(0, 10).reverse();

    res.json({
      success: true,
      data: {
        totalItems: items.length,
        lowStockCount: lowStock.length,
        totalOnHand: balances.reduce((sum, b) => sum + (Number(b.onHand) || 0), 0),
        lastRefresh: new Date().toISOString(),
        recentMovements,
        lowStockItems: lowStock.slice(0, 10)
      }
    });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Reports
app.get('/api/reports/balance', async (req, res) => {
  try {
    const balances = sheetToJson('STOCK_BALANCE');
    res.json({ success: true, data: balances });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.get('/api/reports/movement', async (req, res) => {
  try {
    let transactions = sheetToJson('TRANSACTION_LOG');
    if (req.query.itemId) transactions = transactions.filter(t => t.itemId === req.query.itemId);
    if (req.query.movementType) transactions = transactions.filter(t => t.movementType === req.query.movementType);
    if (req.query.dateFrom) transactions = transactions.filter(t => new Date(t.timestamp) >= new Date(req.query.dateFrom));
    if (req.query.dateTo) {
      const to = new Date(req.query.dateTo);
      to.setHours(23, 59, 59, 999);
      transactions = transactions.filter(t => new Date(t.timestamp) <= to);
    }

    // Enrich with item details
    const items = sheetToJson('ITEM_MASTER');
    const data = transactions.map(t => {
      const item = items.find(i => i.id === t.itemId);
      return { ...t, description: item?.description || '', category: item?.category || '', unit: item?.unit || '' };
    });

    res.json({ success: true, data });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.get('/api/reports/reorder', async (req, res) => {
  try {
    const balances = sheetToJson('STOCK_BALANCE').filter(b => b.status === 'REORDER');
    res.json({ success: true, data: balances });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.get('/api/reports/variance', async (req, res) => {
  try {
    const transactions = sheetToJson('TRANSACTION_LOG').filter(t =>
      t.type === 'ADJUST' && t.remarks && t.remarks.includes('Physical count reconciliation')
    );

    const items = sheetToJson('ITEM_MASTER');
    const data = transactions.map(t => {
      const item = items.find(i => i.id === t.itemId);
      const remarks = t.remarks || '';
      const countDateMatch = remarks.match(/Count Date: ([^,]+)/);
      const systemMatch = remarks.match(/System: (\d+)/);
      const physicalMatch = remarks.match(/Physical: (\d+)/);
      const varianceMatch = remarks.match(/Variance: ([^,]+)/);

      return {
        id: t.id,
        timestamp: t.timestamp,
        itemCode: t.itemCode,
        description: item?.description || '',
        category: item?.category || '',
        unit: item?.unit || '',
        countDate: countDateMatch ? countDateMatch[1] : '',
        systemQty: systemMatch ? parseInt(systemMatch[1]) : 0,
        physicalQty: physicalMatch ? parseInt(physicalMatch[1]) : 0,
        variance: varianceMatch ? parseInt(varianceMatch[1]) : 0,
        adjustmentRef: t.reference,
        adjustedBy: t.username
      };
    }).sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));

    res.json({ success: true, data });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Export CSV
app.get('/api/export/csv/:type', async (req, res) => {
  try {
    let data, filename;
    const type = req.params.type;

    switch (type) {
      case 'items': data = sheetToJson('ITEM_MASTER'); filename = 'items'; break;
      case 'transactions': data = sheetToJson('TRANSACTION_LOG'); filename = 'transactions'; break;
      case 'balance': data = sheetToJson('STOCK_BALANCE'); filename = 'stock-balance'; break;
      case 'activity': data = sheetToJson('AUDIT_LOG'); filename = 'activity-log'; break;
      default: return res.status(400).json({ success: false, message: 'Invalid export type' });
    }

    if (!data.length) return res.status(400).json({ success: false, message: 'No data to export' });

    const headers = Object.keys(data[0]);
    const rows = data.map(obj => headers.map(h => {
      const val = obj[h];
      if (val === null || val === undefined) return '';
      if (typeof val === 'object') return JSON.stringify(val);
      return String(val).includes(',') ? `"${String(val).replace(/"/g, '""')}"` : val;
    }).join(','));

    const csv = [headers.join(','), ...rows].join('\n');

    res.setHeader('Content-Type', 'text/csv');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}-${new Date().toISOString().split('T')[0]}.csv"`);
    res.send(csv);
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Backup/Restore
app.get('/api/backup', async (req, res) => {
  try {
    const backup = {
      version: '1.0',
      exportDate: new Date().toISOString(),
      items: sheetToJson('ITEM_MASTER'),
      transactions: sheetToJson('TRANSACTION_LOG'),
      balances: sheetToJson('STOCK_BALANCE'),
      activityLog: sheetToJson('AUDIT_LOG'),
      settings: sheetToJson('SETTINGS')
    };

    res.setHeader('Content-Type', 'application/json');
    res.setHeader('Content-Disposition', `attachment; filename="gwi-backup-${new Date().toISOString().split('T')[0]}.json"`);
    res.json(backup);
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.post('/api/restore', async (req, res) => {
  try {
    const backup = req.body;

    if (!backup || !backup.version) {
      return res.status(400).json({ success: false, message: 'Invalid backup format' });
    }

    // Validate structure
    const requiredKeys = ['items', 'transactions', 'balances', 'activityLog', 'settings'];
    for (const key of requiredKeys) {
      if (!Array.isArray(backup[key])) {
        return res.status(400).json({ success: false, message: `Missing or invalid ${key} in backup` });
      }
    }

    // Clear and restore
    for (const [key, def] of Object.entries(SHEETS)) {
      const sheet = workbook.getWorksheet(def.name);
      sheet.spliceRows(2, sheet.rowCount - 1);
    }

    // Restore items
    const itemsSheet = workbook.getWorksheet('ITEM_MASTER');
    for (const item of backup.items) {
      itemsSheet.addRow([
        item.id, item.itemCode, item.description, item.category,
        item.unit, item.openingQty, item.reorderLevel, item.status, item.createdAt
      ]);
    }

    // Restore transactions
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    for (const txn of backup.transactions) {
      txnSheet.addRow([
        txn.id, txn.timestamp, txn.itemId, txn.itemCode,
        txn.type, txn.movementType, txn.quantity,
        txn.reference, txn.remarks, txn.userId, txn.username
      ]);
    }

    // Restore settings
    const settingsSheet = workbook.getWorksheet('SETTINGS');
    for (const setting of backup.settings) {
      settingsSheet.addRow([setting.key, setting.value]);
    }

    // Restore activity log
    const activitySheet = workbook.getWorksheet('AUDIT_LOG');
    for (const log of backup.activityLog) {
      activitySheet.addRow([log.id, log.timestamp, log.userId, log.username, log.action, log.details]);
    }

    await saveWorkbook();
    await recalculateStockBalance();

    res.json({ success: true, message: 'Backup restored successfully' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Settings
app.get('/api/settings', async (req, res) => {
  try {
    const settings = sheetToJson('SETTINGS');
    const obj = {};
    for (const s of settings) obj[s.key] = s.value;
    res.json({ success: true, data: { ...DEFAULT_SETTINGS, ...obj } });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.put('/api/settings', async (req, res) => {
  try {
    const settings = req.body;
    const sheet = workbook.getWorksheet('SETTINGS');
    sheet.spliceRows(2, sheet.rowCount - 1);
    for (const [key, value] of Object.entries(settings)) {
      sheet.addRow([key, value]);
    }
    await saveWorkbook();
    res.json({ success: true });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Activity Log
app.get('/api/activity', async (req, res) => {
  try {
    let logs = sheetToJson('AUDIT_LOG');
    if (req.query.action) logs = logs.filter(l => l.action === req.query.action);
    if (req.query.dateFrom) logs = logs.filter(l => new Date(l.timestamp) >= new Date(req.query.dateFrom));
    if (req.query.dateTo) {
      const to = new Date(req.query.dateTo);
      to.setHours(23, 59, 59, 999);
      logs = logs.filter(l => new Date(l.timestamp) <= to);
    }
    if (req.query.search) {
      const s = req.query.search.toLowerCase();
      logs = logs.filter(l => l.username.toLowerCase().includes(s) || l.details.toLowerCase().includes(s));
    }
    res.json({ success: true, data: logs.slice(0, 500) });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// ============================================================
// EXCEL FILE DOWNLOAD
// ============================================================

// Download the actual Excel file
app.get('/api/excel/download', async (req, res) => {
  try {
    // Ensure workbook is saved
    await saveWorkbook();

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="GonzalesInventory.xlsx"`);

    // Stream the file
    const fileStream = fsSync.createReadStream(EXCEL_FILE);
    fileStream.pipe(res);
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Offline queue sync endpoint
app.post('/api/sync/offline', async (req, res) => {
  try {
    const { queue } = req.body; // Array of offline operations
    if (!Array.isArray(queue)) {
      return res.status(400).json({ success: false, message: 'Invalid queue format' });
    }

    let synced = 0;
    let failed = 0;
    const errors = [];

    for (const op of queue) {
      try {
        // Each op has: { type, endpoint, method, data, clientId }
        // We process each based on type
        switch (op.type) {
          case 'stock-in':
            // Process stock-in
            const stockInRes = await processStockIn(op.data);
            if (stockInRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: stockInRes.message }); }
            break;
          case 'stock-out':
            const stockOutRes = await processStockOut(op.data);
            if (stockOutRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: stockOutRes.message }); }
            break;
          case 'adjustment':
            const adjRes = await processAdjustment(op.data);
            if (adjRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: adjRes.message }); }
            break;
          case 'physical-count':
            const pcRes = await processPhysicalCount(op.data);
            if (pcRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: pcRes.message }); }
            break;
          case 'item-create':
            const itemRes = await processItemCreate(op.data);
            if (itemRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: itemRes.message }); }
            break;
          case 'item-update':
            const itemUpdRes = await processItemUpdate(op.data);
            if (itemUpdRes.success) synced++;
            else { failed++; errors.push({ clientId: op.clientId, error: itemUpdRes.message }); }
            break;
          default:
            failed++;
            errors.push({ clientId: op.clientId, error: `Unknown operation type: ${op.type}` });
        }
      } catch (e) {
        failed++;
        errors.push({ clientId: op.clientId, error: e.message });
      }
    }

    res.json({ success: true, synced, failed, errors });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Helper functions for offline sync
async function processStockIn(data) {
  const { itemId, quantity, movementType, reference, remarks } = data;
  if (!itemId || !quantity || !reference) return { success: false, message: 'Missing required fields' };
  if (!Number.isInteger(Number(quantity)) || Number(quantity) <= 0) return { success: false, message: 'Invalid quantity' };

  const itemRow = findRow('ITEM_MASTER', itemId);
  if (!itemRow) return { success: false, message: 'Item not found' };
  if (itemRow.row.getCell(8).value !== 'Active') return { success: false, message: 'Item not active' };

  const transactions = sheetToJson('TRANSACTION_LOG');
  if (transactions.find(t => t.reference === reference)) return { success: false, message: 'Duplicate reference' };

  const itemCode = itemRow.row.getCell(2).value;
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const txnId = getNextId('TXN');

  txnSheet.addRow([txnId, new Date().toISOString(), itemId, itemCode, 'IN', movementType || 'Delivery', Number(quantity), reference, remarks || '', 'USR-DIRECT', 'Staff']);
  await saveWorkbook();
  await recalculateStockBalance();
  await logAudit('STOCK_IN', `Stock IN: ${itemCode} - Qty: ${quantity}, Ref: ${reference}`, 'USR-DIRECT', 'Staff');

  return { success: true, transaction: { id: txnId } };
}

async function processStockOut(data) {
  const { itemId, quantity, movementType, reference, remarks, overrideReason } = data;
  if (!itemId || !quantity || !movementType || !reference) return { success: false, message: 'Missing required fields' };
  if (!Number.isInteger(Number(quantity)) || Number(quantity) <= 0) return { success: false, message: 'Invalid quantity' };

  const itemRow = findRow('ITEM_MASTER', itemId);
  if (!itemRow) return { success: false, message: 'Item not found' };
  if (itemRow.row.getCell(8).value !== 'Active') return { success: false, message: 'Item not active' };

  const transactions = sheetToJson('TRANSACTION_LOG');
  if (transactions.find(t => t.reference === reference)) return { success: false, message: 'Duplicate reference' };

  // Calculate on-hand
  let totalIn = 0, totalOut = 0, totalAdjust = 0;
  for (const t of transactions) {
    if (t.itemId === itemId) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
  }
  const openingQty = Number(itemRow.row.getCell(6).value) || 0;
  const onHand = openingQty + totalIn - totalOut + totalAdjust;
  const qty = Number(quantity);

  if (qty > onHand) {
    if (!overrideReason || !overrideReason.trim()) return { success: false, message: `Insufficient stock. Available: ${onHand}, Requested: ${qty}` };
  }

  const itemCode = itemRow.row.getCell(2).value;
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const txnId = getNextId('TXN');
  const override = qty > onHand;

  txnSheet.addRow([txnId, new Date().toISOString(), itemId, itemCode, 'OUT', movementType, qty, reference, (remarks || '') + (override ? ` [OVERRIDE: ${overrideReason}]` : ''), 'USR-DIRECT', 'Staff']);
  await saveWorkbook();
  await recalculateStockBalance();
  await logAudit(override ? 'STOCK_OUT_OVERRIDE' : 'STOCK_OUT', `Stock OUT: ${itemCode} - Qty: ${qty}, Ref: ${reference}`, 'USR-DIRECT', 'Staff');

  return { success: true, transaction: { id: txnId }, override };
}

async function processAdjustment(data) {
  const { itemId, quantity, reference, remarks } = data;
  if (!itemId || quantity === undefined || !reference) return { success: false, message: 'Missing required fields' };
  if (!Number.isInteger(Number(quantity)) || Number(quantity) === 0) return { success: false, message: 'Invalid quantity' };

  const itemRow = findRow('ITEM_MASTER', itemId);
  if (!itemRow) return { success: false, message: 'Item not found' };
  if (itemRow.row.getCell(8).value !== 'Active') return { success: false, message: 'Item not active' };

  const transactions = sheetToJson('TRANSACTION_LOG');
  if (transactions.find(t => t.reference === reference)) return { success: false, message: 'Duplicate reference' };

  const itemCode = itemRow.row.getCell(2).value;
  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const txnId = getNextId('TXN');

  txnSheet.addRow([txnId, new Date().toISOString(), itemId, itemCode, 'ADJUST', 'Adjustment', Number(quantity), reference, remarks || '', 'USR-DIRECT', 'Staff']);
  await saveWorkbook();
  await recalculateStockBalance();
  await logAudit('ADJUSTMENT', `Adjustment: ${itemCode} - Qty: ${quantity}, Ref: ${reference}`, 'USR-DIRECT', 'Staff');

  return { success: true, transaction: { id: txnId } };
}

async function processPhysicalCount(data) {
  const { itemId, physicalQty, countDate, reference, remarks } = data;
  if (!itemId || physicalQty === undefined || !countDate || !reference) return { success: false, message: 'Missing required fields' };
  if (!Number.isInteger(Number(physicalQty)) || Number(physicalQty) < 0) return { success: false, message: 'Invalid physical quantity' };

  const itemRow = findRow('ITEM_MASTER', itemId);
  if (!itemRow) return { success: false, message: 'Item not found' };
  if (itemRow.row.getCell(8).value !== 'Active') return { success: false, message: 'Item not active' };

  const transactions = sheetToJson('TRANSACTION_LOG');
  if (transactions.find(t => t.reference === reference)) return { success: false, message: 'Duplicate reference' };

  // Calculate system qty
  let totalIn = 0, totalOut = 0, totalAdjust = 0;
  for (const t of transactions) {
    if (t.itemId === itemId) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
  }
  const openingQty = Number(itemRow.row.getCell(6).value) || 0;
  const systemQty = openingQty + totalIn - totalOut + totalAdjust;
  const physicalQtyNum = Number(physicalQty);
  const variance = physicalQtyNum - systemQty;

  if (variance === 0) return { success: false, message: 'No variance' };

  const itemCode = itemRow.row.getCell(2).value;
  const adjRemarks = `Physical count reconciliation - Count Date: ${countDate}, System: ${systemQty}, Physical: ${physicalQtyNum}, Variance: ${variance > 0 ? '+' : ''}${variance}. ${remarks || ''}`;

  const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
  const txnId = getNextId('TXN');
  txnSheet.addRow([txnId, new Date().toISOString(), itemId, itemCode, 'ADJUST', 'Adjustment', variance, reference, adjRemarks, 'USR-DIRECT', 'Staff']);

  const physicalSheet = workbook.getWorksheet('PHYSICAL_COUNTS');
  const physicalId = getNextId('PC');
  physicalSheet.addRow([physicalId, new Date().toISOString(), itemId, itemCode, countDate, systemQty, physicalQtyNum, variance, reference, 'Staff', remarks || '']);

  await saveWorkbook();
  await recalculateStockBalance();
  await logAudit('PHYSICAL_COUNT', `Physical count: ${itemCode} - System: ${systemQty}, Physical: ${physicalQtyNum}, Variance: ${variance}`, 'USR-DIRECT', 'Staff');

  return { success: true, transaction: { id: txnId }, systemQty, physicalQty: physicalQtyNum, variance };
}

async function processItemCreate(data) {
  const { itemCode, description, category, unit, openingQty, reorderLevel, status } = data;
  if (!itemCode || !description || !category || !unit || openingQty === undefined || reorderLevel === undefined) return { success: false, message: 'Missing required fields' };

  const items = sheetToJson('ITEM_MASTER');
  if (items.find(i => i.itemCode === itemCode.toUpperCase())) return { success: false, message: 'Item code exists' };

  const sheet = workbook.getWorksheet('ITEM_MASTER');
  const id = getNextId('ITM');
  sheet.addRow([id, itemCode.toUpperCase(), description, category, unit, Number(openingQty), Number(reorderLevel), status || 'Active', new Date().toISOString()]);

  await saveWorkbook();
  await recalculateStockBalance();
  await logAudit('ITEM_CREATED', `Item created: ${itemCode.toUpperCase()} - ${description}`, 'USR-DIRECT', 'Staff');

  return { success: true, data: { id, itemCode } };
}

async function processItemUpdate(data) {
  const { id, description, category, unit, reorderLevel, status } = data;
  const row = findRow('ITEM_MASTER', id);
  if (!row) return { success: false, message: 'Item not found' };

  const changes = [];
  if (reorderLevel !== undefined) { row.row.getCell(7).value = Number(reorderLevel); changes.push(`Reorder: ${reorderLevel}`); }
  if (description) { row.row.getCell(3).value = description; changes.push(`Desc: ${description}`); }
  if (category) { row.row.getCell(4).value = category; changes.push(`Cat: ${category}`); }
  if (unit) { row.row.getCell(5).value = unit; changes.push(`Unit: ${unit}`); }
  if (status) { row.row.getCell(8).value = status; changes.push(`Status: ${status}`); }

  await saveWorkbook();
  await recalculateStockBalance();

  const itemCode = row.row.getCell(2).value;
  await logAudit('ITEM_UPDATED', `Item updated: ${itemCode} - ${changes.join(', ')}`, 'USR-DIRECT', 'Staff');

  return { success: true };
}

// ============================================================
// START SERVER
// ============================================================

// Download Excel file
app.get('/api/download-excel', async (req, res) => {
  try {
    const stats = await fs.stat(EXCEL_FILE);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="GonzalesInventory.xlsx"`);
    res.setHeader('Content-Length', stats.size);
    const fileStream = fsSync.createReadStream(EXCEL_FILE);
    fileStream.pipe(res);
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

async function start() {
  try {
    await initializeWorkbook();
    app.listen(PORT, () => {
      console.log(`\n========================================`);
      console.log(`Gonzales Inventory Server Running`);
      console.log(`========================================`);
      console.log(`URL: http://localhost:${PORT}`);
      console.log(`Excel: ${EXCEL_FILE}`);
      console.log(`========================================\n`);
    });
  } catch (e) {
    console.error('Failed to start server:', e);
    process.exit(1);
  }
}

start();

// Handle graceful shutdown
process.on('SIGINT', async () => {
  console.log('\nShutting down...');
  if (workbook) {
    await saveWorkbook();
  }
  process.exit(0);
});