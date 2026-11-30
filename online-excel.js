/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * online-excel.js - Excel file handling for online mode using File System Access API
 * Uses ExcelJS browser build from CDN
 */

const OnlineExcel = (function() {
  'use strict';

  const EXCELJS_VERSION = '4.4.0';
  const EXCELJS_CDN = `https://cdn.jsdelivr.net/npm/exceljs@${EXCELJS_VERSION}/dist/exceljs.min.js`;

  let ExcelJS = null;
  let fileHandle = null;
  let fileName = '';
  let isSaving = false;
  let saveQueue = [];
  let savePromise = Promise.resolve();

  // Sheet definitions matching server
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

  // Load ExcelJS from CDN
  function loadExcelJS() {
    if (ExcelJS) return Promise.resolve(ExcelJS);

    return new Promise((resolve, reject) => {
      if (window.exceljs) {
        ExcelJS = window.exceljs;
        resolve(ExcelJS);
        return;
      }

      const script = document.createElement('script');
      script.src = EXCELJS_CDN;
      script.integrity = 'sha384-placeholder'; // Will be updated with actual hash
      script.crossOrigin = 'anonymous';
      script.onload = () => {
        ExcelJS = window.exceljs;
        resolve(ExcelJS);
      };
      script.onerror = () => reject(new Error('Failed to load ExcelJS from CDN'));
      document.head.appendChild(script);
    });
  }

  // Check if File System Access API is supported
  function isFileSystemAccessSupported() {
    return 'showOpenFilePicker' in window && 'showSaveFilePicker' in window;
  }

  // Check if we're in a browser that supports File System Access API
  function getBrowserSupport() {
    const isChrome = navigator.userAgent.includes('Chrome') || navigator.userAgent.includes('Edg');
    const isFirefox = navigator.userAgent.includes('Firefox');
    const isSafari = navigator.userAgent.includes('Safari') && !navigator.userAgent.includes('Chrome');

    return {
      hasFileSystemAccess: isFileSystemAccessSupported(),
      isChrome,
      isFirefox,
      isSafari,
      canAutoSave: isFileSystemAccessSupported() && (navigator.userAgent.includes('Chrome') || navigator.userAgent.includes('Edg'))
    };
  }

  // Request file permission
  async function requestFilePermission(mode = 'readwrite') {
    if (!fileHandle) return false;

    try {
      const permission = await fileHandle.requestPermission({ mode });
      return permission === 'granted';
    } catch (e) {
      console.error('Permission request failed:', e);
      return false;
    }
  }

  // Open existing Excel file
  async function openFile() {
    if (!isFileSystemAccessSupported()) {
      throw new Error('File System Access API not supported in this browser');
    }

    await loadExcelJS();

    const options = {
      types: [{
        description: 'Excel Files',
        accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
      }],
      excludeAcceptAllOption: true,
      multiple: false
    };

    const [handle] = await window.showOpenFilePicker(options);
    fileHandle = handle;
    fileName = handle.name;

    // Request permission
    const hasPermission = await requestFilePermission('readwrite');
    if (!hasPermission) {
      throw new Error('Permission denied to access the file');
    }

    // Read and parse the file
    const file = await handle.getFile();
    const arrayBuffer = await file.arrayBuffer();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);

    return { workbook, fileName: handle.name };
  }

  // Create new Excel file
  async function createFile(suggestedName = 'GonzalesInventory.xlsx') {
    if (!isFileSystemAccessSupported()) {
      throw new Error('File System Access API not supported in this browser');
    }

    await loadExcelJS();

    const options = {
      suggestedName,
      types: [{
        description: 'Excel Files',
        accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
      }]
    };

    const handle = await window.showSaveFilePicker(options);
    fileHandle = handle;
    fileName = handle.name;

    const hasPermission = await requestFilePermission('readwrite');
    if (!hasPermission) {
      throw new Error('Permission denied to create the file');
    }

    // Create new workbook with proper structure
    const workbook = new ExcelJS.Workbook();
    createSheets(workbook);

    return { workbook, fileName: handle.name };
  }

  // Create all sheets with proper formatting
  function createSheets(workbook) {
    for (const [key, def] of Object.entries(SHEETS)) {
      const sheet = workbook.addWorksheet(def.name);
      sheet.columns = columnWidths[def.name].map(w => ({ width: w, customWidth: true }));
      sheet.addRow(def.headers);

      // Style header row
      const headerRow = sheet.getRow(1);
      headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E88E5' } };
      headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      headerRow.height = 25;

      // Freeze header row
      sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' }];

      // Auto-filter
      sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: def.headers.length } };
    }

    // Seed default settings
    const settingsSheet = workbook.getWorksheet('SETTINGS');
    const DEFAULT_SETTINGS = {
      businessName: 'Gonzales Drinking Water - Arpili Branch',
      businessAddress: 'Balamban, Cebu',
      businessPhone: '',
      autoBackupEnabled: 'true',
      lowStockAlertEnabled: 'true',
      sessionTimeoutMinutes: '30'
    };
    for (const [key, value] of Object.entries(DEFAULT_SETTINGS)) {
      settingsSheet.addRow([key, value]);
    }

    // Seed sample items
    const itemSheet = workbook.getWorksheet('ITEM_MASTER');
    const items = [
      ['ITM-001', '5GAL-PUR', '5-Gallon Purified Water (Filled)', 'Gallons', 'gal', 100, 20, 'Active', new Date().toISOString()],
      ['ITM-002', '5GAL-EMP', '5-Gallon Empty Container (Returned)', 'Containers', 'pcs', 50, 10, 'Active', new Date().toISOString()],
      ['ITM-003', 'CAP-5GAL', '5-Gallon Cap', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()],
      ['ITM-004', 'SEAL-5GAL', '5-Gallon Seal', 'Accessories', 'pcs', 200, 50, 'Active', new Date().toISOString()]
    ];
    items.forEach(row => itemSheet.addRow(row));
  }

  // Apply formatting to all sheets (called after load or create)
  function applyFormatting(workbook) {
    for (const [key, def] of Object.entries(SHEETS)) {
      const sheet = workbook.getWorksheet(def.name);
      if (!sheet) continue;

      const widths = columnWidths[def.name] || [];

      // Style header row
      const headerRow = sheet.getRow(1);
      headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E88E5' } };
      headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      headerRow.height = 25;

      // Freeze header row
      sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' }];

      // Auto-filter
      sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: def.headers.length } };

      // Format data rows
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
            if (cell.value !== null && cell.value !== undefined && !isNaN(Number(cell.value))) {
              cell.numFmt = '#,##0';
            }
          }

          const wrapHeaders = ['remarks', 'details', 'description'];
          if (wrapHeaders.some(h => headerName.includes(h))) {
            cell.alignment = { ...cell.alignment, wrapText: true, vertical: 'top' };
          }
        });
      }

      // STOCK_BALANCE specific formatting
      if (def.name === 'STOCK_BALANCE' && sheet.rowCount > 1) {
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

    // Set workbook views
    workbook.views = [{ xWindow: 240, yWindow: 105, windowWidth: 19020, windowHeight: 11340, firstSheet: 0, activeTab: 0 }];
  }

  // Save workbook to file handle
  async function saveWorkbook(workbook) {
    if (!fileHandle) {
      throw new Error('No file connected');
    }

    // Queue saves to prevent concurrent writes
    const saveOperation = async () => {
      if (isSaving) {
        // Wait for current save to complete
        await savePromise;
      }

      isSaving = true;
      try {
        // Apply formatting before save
        applyFormatting(workbook);

        const buffer = await workbook.xlsx.writeBuffer();
        const writable = await fileHandle.createWritable();
        await writable.write(new Uint8Array(buffer));
        await writable.close();

        fileName = fileHandle.name;
        console.log('[ONLINE EXCEL] Saved successfully:', fileName);
      } catch (e) {
        // If file is locked, queue for retry
        if (e.name === 'AbortError' || e.message.includes('locked')) {
          console.warn('[ONLINE EXCEL] File locked, queuing retry...');
          setTimeout(() => saveWorkbook(workbook), 1000);
        } else {
          throw e;
        }
      } finally {
        isSaving = false;
      }
    };

    savePromise = saveOperation();
    return savePromise;
  }

  // Connect to existing file or create new
  async function connectFile(options = {}) {
    const support = getBrowserSupport();

    if (!support.hasFileSystemAccess) {
      // Fallback: download only
      return { canAutoSave: false, reason: 'File System Access API not supported' };
    }

    if (options.createNew) {
      const result = await createFile(options.suggestedName || 'GonzalesInventory.xlsx');
      return { canAutoSave: true, ...result };
    } else {
      const result = await openFile();
      return { canAutoSave: true, ...result };
    }
  }

  // Disconnect file
  async function disconnectFile() {
    if (fileHandle) {
      await savePromise; // Wait for any pending saves
      fileHandle = null;
      fileName = '';
    }
  }

  // Get current file status
  function getFileStatus() {
    return {
      connected: !!fileHandle,
      fileName,
      canAutoSave: !!fileHandle && getBrowserSupport().canAutoSave,
      browserSupport: getBrowserSupport()
    };
  }

  // Re-request permission
  async function regrantPermission() {
    if (!fileHandle) return false;
    return await requestFilePermission('readwrite');
  }

  // Download file (for Firefox/Safari or manual download)
  async function downloadFile(workbook) {
    applyFormatting(workbook);
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName || 'GonzalesInventory.xlsx';
    a.click();
    URL.revokeObjectURL(url);
  }

  // Public API
  return {
    // Constants
    SHEETS,
    columnWidths,
    SHEETS: SHEETS, // for compatibility

    // Core functions
    loadExcelJS,
    isFileSystemAccessSupported,
    getBrowserSupport,
    connectFile,
    openFile,
    createFile,
    saveWorkbook,
    disconnectFile,
    getFileStatus,
    regrantPermission,
    downloadFile,
    applyFormatting,
    createSheets,
    getFileHandle: () => fileHandle,
    getFileName: () => fileName,

    // ExcelJS access
    getExcelJS: () => ExcelJS
  };
})();

// Export for Node.js testing
if (typeof module !== 'undefined' && module.exports) {
  module.exports = OnlineExcel;
}

// Expose globally for browser
if (typeof window !== 'undefined') {
  window.OnlineExcel = OnlineExcel;
}