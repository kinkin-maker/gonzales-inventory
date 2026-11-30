/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * app-online.js - Main entry point for online mode
 * Handles mode detection, storage initialization, and Excel connection
 */

const AppOnline = (function() {
  'use strict';

  // ============================================================
  // MODE DETECTION & INITIALIZATION
  // ============================================================

  let isOnlineMode = false;
  let storage = null;
  let inventory = null;
  let excelConnected = false;
  let currentWorkbook = null;
  let modeDetected = false;

  // Check if we're in online mode (no backend)
  async function detectMode() {
    try {
      // Try to reach the server health endpoint
      const response = await fetch('/api/health', { method: 'GET', cache: 'no-cache', timeout: 3000 });
      if (response.ok) {
        console.log('[ONLINE] Server detected - using SERVER mode');
        return false; // Server mode
      }
    } catch (e) {
      console.log('[ONLINE] No server detected - using ONLINE mode');
    }
    return true; // Online mode
  }

  // Initialize the appropriate storage and inventory
  async function initialize() {
    console.log('[ONLINE] Initializing...');

    // Don't run if already initialized
    if (modeDetected) {
      return { mode: isOnlineMode ? 'online' : 'server' };
    }

    isOnlineMode = await detectMode();
    modeDetected = true;

    if (!isOnlineMode) {
      console.log('[ONLINE] Using SERVER mode - NOT loading online components');
      // In server mode, do NOT load any online components, do NOT replace window.App
      // Server mode uses app.js + inventory.js + api-client.js + localStorage
      return { mode: 'server' };
    }

    console.log('[ONLINE] ONLINE MODE - Initializing IndexedDB + Excel');

    // Load online storage
    if (!window.OnlineStorage) {
      await loadScript('storage-online.js');
    }
    storage = window.OnlineStorage;
    await storage.init();

    // Initialize online inventory (adapt inventory.js to use online storage)
    if (!window.Inventory) {
      await loadScript('inventory.js');
    }
    inventory = window.Inventory;

    // Replace App with OnlineStorage for inventory.js (ONLY in online mode)
    window.App = createOnlineAppAdapter();

    // Initialize inventory (which will seed data if empty)
    await inventory.initializeSeedData();

    // Initialize Excel handling
    if (!window.OnlineExcel) {
      await loadScript('online-excel.js');
    }
    window.OnlineExcel = window.OnlineExcel; // Already exposed

    // Initialize UI
    setupExcelUI();
    updateExcelBanner();

    // Restore Excel connection if previously granted
    await restoreExcelConnection();

    console.log('[ONLINE] Online mode initialized successfully');
    return { mode: 'online' };
  }

  // Create an adapter that makes OnlineStorage look like App
  function createOnlineAppAdapter() {
    const adapter = {
      STORAGE_KEYS: OnlineStorage.STORAGE_KEYS,

      // Storage operations (async versions)
      getAll: async (key) => {
        const storeMap = {
          'gwi_users': 'users',
          'gwi_items': 'items',
          'gwi_transactions': 'transactions',
          'gwi_activity_log': 'activityLog',
          'gwi_settings': 'settings',
          'gwi_session': 'session'
        };
        return await OnlineStorage.getAll(OnlineStorage.STORAGE_KEYS[key] || key);
      },

      saveAll: async (key, array) => {
        const storeMap = {
          'gwi_users': 'users',
          'gwi_items': 'items',
          'gwi_transactions': 'transactions',
          'gwi_activity_log': 'activityLog',
          'gwi_settings': 'settings',
          'gwi_session': 'session'
        };
        return await OnlineStorage.saveAll(OnlineStorage.STORAGE_KEYS[key] || key, array);
      },

      findById: async (key, id) => {
        return await OnlineStorage.getById(key, id);
      },

      findByField: async (key, field, value) => {
        return await OnlineStorage.findByField(key, field, value);
      },

      filterBy: async (key, predicate) => {
        return await OnlineStorage.filterBy(key, predicate);
      },

      addItem: async (key, item) => {
        return await OnlineStorage.addItem(key, item);
      },

      updateItem: async (key, id, updates) => {
        return await OnlineStorage.updateItem(key, id, updates);
      },

      deleteItem: async (key, id) => {
        return await OnlineStorage.deleteItem(key, id);
      },

      // Synchronous wrappers for compatibility (inventory.js expects sync)
      getAll: (key) => {
        // This is tricky - inventory.js expects sync. We'll need to make inventory.js async.
        // For now, return empty and log warning
        console.warn('[ADAPTER] Synchronous getAll called - not implemented');
        return [];
      },

      // Generate ID
      generateId: (prefix = 'ID') => {
        return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase();
      },

      // Current user (always admin in online mode)
      getCurrentUser: () => ({ id: 'USR-DIRECT', username: 'Admin', role: 'admin' }),

      // Activity logging
      logActivity: async (action, details, userId = null) => {
        const session = { userId: 'USR-DIRECT', username: 'Admin' };
        const log = {
          id: generateId('LOG'),
          timestamp: new Date().toISOString(),
          userId: userId || 'USR-DIRECT',
          username: 'Admin',
          action,
          details
        };
        const logs = await OnlineStorage.getAll('activityLog');
        logs.unshift(log);
        if (logs.length > 5000) logs.length = 5000;
        await OnlineStorage.saveAll('activityLog', logs);
      },

      // Settings
      getSettings: async () => {
        const settings = await OnlineStorage.getAll('settings');
        if (settings.length === 0) return { ...DEFAULT_SETTINGS };
        const obj = {};
        for (const s of settings) obj[s.key] = s.value;
        return { ...DEFAULT_SETTINGS, ...obj };
      },

      saveSettings: async (settings) => {
        const arr = Object.entries(settings).map(([key, value]) => ({ key, value }));
        await OnlineStorage.saveAll('settings', arr);
      },

      // Seed data
      initializeSeedData: async () => {
        // Check if already initialized
        const users = await OnlineStorage.getAll('users');
        if (users.length > 0) return;

        // Create default admin
        const salt = generateSalt();
        const hash = await hashPassword('admin123', salt);
        await OnlineStorage.addItem('users', {
          id: generateId('USR'),
          username: 'admin',
          passwordHash: hash,
          salt: salt,
          role: 'admin',
          status: 'Active',
          failedAttempts: 0,
          forcePasswordChange: false,
          createdAt: new Date().toISOString()
        });

        // Seed items
        const items = [
          { id: generateId('ITM'), itemCode: '5GAL-PUR', description: '5-Gallon Purified Water (Filled)', category: 'Gallons', unit: 'gal', openingQty: 100, reorderLevel: 20, status: 'Active', createdAt: new Date().toISOString() },
          { id: generateId('ITM'), itemCode: '5GAL-EMP', description: '5-Gallon Empty Container (Returned)', category: 'Containers', unit: 'pcs', openingQty: 50, reorderLevel: 10, status: 'Active', createdAt: new Date().toISOString() },
          { id: generateId('ITM'), itemCode: 'CAP-5GAL', description: '5-Gallon Cap', category: 'Accessories', unit: 'pcs', openingQty: 200, reorderLevel: 50, status: 'Active', createdAt: new Date().toISOString() },
          { id: generateId('ITM'), itemCode: 'SEAL-5GAL', description: '5-Gallon Seal', category: 'Accessories', unit: 'pcs', openingQty: 200, reorderLevel: 50, status: 'Active', createdAt: new Date().toISOString() }
        ];
        await OnlineStorage.saveAll('items', items);

        // Sample transactions
        const now = new Date();
        const transactions = [
          { id: generateId('TXN'), timestamp: new Date(Date.now() - 86400000 * 5).toISOString(), itemId: 'ITM-001', itemCode: '5GAL-PUR', type: 'IN', movementType: 'Opening', quantity: 100, reference: 'OPENING-001', remarks: 'Opening balance', userId: 'USR-DIRECT', username: 'Admin' },
          { id: generateId('TXN'), timestamp: new Date(Date.now() - 86400000 * 3).toISOString(), itemId: 'ITM-001', itemCode: '5GAL-PUR', type: 'IN', movementType: 'Opening', quantity: 50, reference: 'IN-001', remarks: 'Delivery from supplier', userId: 'USR-DIRECT', username: 'Admin' },
          { id: generateId('TXN'), timestamp: new Date(Date.now() - 86400000 * 2).toISOString(), itemId: 'ITM-001', itemCode: '5GAL-PUR', type: 'OUT', movementType: 'Sold', quantity: 20, reference: 'OUT-001', remarks: 'Walk-in customer', userId: 'USR-DIRECT', username: 'Admin' },
          { id: generateId('TXN'), timestamp: new Date(Date.now() - 86400000 * 1).toISOString(), itemId: 'ITM-002', itemCode: '5GAL-EMP', type: 'IN', movementType: 'Opening', quantity: 50, reference: 'OPENING-002', remarks: 'Opening balance - returned containers', userId: 'USR-DIRECT', username: 'Admin' }
        ];
        await OnlineStorage.saveAll('transactions', transactions);

        // Settings
        await OnlineStorage.saveAll('settings', [
          { key: 'businessName', value: 'Gonzales Drinking Water - Arpili Branch' },
          { key: 'businessAddress', value: 'Balamban, Cebu' },
          { key: 'businessPhone', value: '' },
          { key: 'autoBackupEnabled', value: 'true' },
          { key: 'lowStockAlertEnabled', value: 'true' },
          { key: 'sessionTimeoutMinutes', value: '30' }
        ]);

        await OnlineStorage.saveAll('activityLog', []);
      },

      // Crypto
      generateId: (prefix = 'ID') => prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase(),
      formatDate: (date) => date ? new Date(date).toISOString().split('T')[0] : '',
      formatDateTime: (date) => date ? new Date(date).toLocaleString('en-PH') : '',

      // Settings defaults
      DEFAULT_SETTINGS: {
        businessName: 'Gonzales Drinking Water - Arpili Branch',
        businessAddress: 'Balamban, Cebu',
        businessPhone: '',
        autoBackupEnabled: 'true',
        lowStockAlertEnabled: 'true',
        sessionTimeoutMinutes: '30'
      }
    };

    return adapter;
  }

  // Load script dynamically
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      if (document.querySelector(`script[src="${src}"]`)) {
        resolve();
        return;
      }
      const script = document.createElement('script');
      script.src = src;
      script.onload = resolve;
      script.onerror = reject;
      document.head.appendChild(script);
    });
  }

  // Setup Excel connection UI
  function setupExcelUI() {
    // Add Excel connection banner to the page
    const banner = document.createElement('div');
    banner.id = 'excel-banner';
    banner.style.cssText = `
      position: fixed;
      bottom: 0;
      left: 0;
      right: 0;
      padding: 8px 16px;
      background: #f5f5f5;
      border-top: 1px solid #ddd;
      font-size: 12px;
      z-index: 1000;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    `;
    banner.innerHTML = `
      <span id="excel-status">Checking Excel connection...</span>
      <div style="display: flex; gap: 8px; align-items: center;">
        <button id="btn-connect-excel" style="padding: 4px 12px; font-size: 11px;">Connect Excel File</button>
        <button id="btn-create-excel" style="padding: 4px 12px; font-size: 11px; display: none;">Create Excel File</button>
        <button id="btn-regrant" style="padding: 4px 12px; font-size: 11px; display: none;">Re-grant Permission</button>
      </div>
    `;
    document.body.appendChild(banner);

    // Event listeners
    document.getElementById('btn-connect-excel').addEventListener('click', async () => {
      await connectExcelFile();
    });

    document.getElementById('btn-create-excel').addEventListener('click', async () => {
      await createExcelFile();
    });

    document.getElementById('btn-regrant').addEventListener('click', async () => {
      await regrantExcelPermission();
    });
  }

  // Update Excel connection banner
  async function updateExcelBanner() {
    const statusEl = document.getElementById('excel-status');
    const connectBtn = document.getElementById('btn-connect-excel');
    const createBtn = document.getElementById('btn-create-excel');
    const regrantBtn = document.getElementById('btn-regrant');

    if (!window.OnlineExcel) return;

    const status = window.OnlineExcel.getFileStatus();

    if (status.connected) {
      document.getElementById('excel-status').textContent = `Excel: ${status.fileName}, last saved ${new Date().toLocaleTimeString()}`;
      document.getElementById('excel-status').style.color = 'green';
      document.getElementById('btn-connect-excel').style.display = 'none';
      document.getElementById('btn-create-excel').style.display = 'none';
      document.getElementById('btn-regrant').style.display = 'inline-block';
    } else {
      const support = OnlineExcel.getBrowserSupport();
      if (support.canAutoSave) {
        document.getElementById('excel-status').textContent = 'NOT CONNECTED - click to connect Excel file';
        document.getElementById('excel-status').style.color = 'red';
        document.getElementById('btn-connect-excel').style.display = 'inline-block';
        document.getElementById('btn-create-excel').style.display = 'inline-block';
        document.getElementById('btn-regrant').style.display = 'none';
      } else {
        document.getElementById('excel-status').textContent = 'Excel auto-save not supported - download only';
        document.getElementById('excel-status').style.color = 'orange';
        document.getElementById('btn-connect-excel').style.display = 'none';
        document.getElementById('btn-create-excel').style.display = 'none';
        document.getElementById('btn-regrant').style.display = 'none';
      }
    }
  }

  // Connect to existing Excel file
  async function connectExcelFile() {
    try {
      const result = await OnlineExcel.connectFile({ createNew: false });
      if (result.workbook) {
        window.currentWorkbook = result.workbook;
        excelConnected = true;
        await readWorkbookToIndexedDB(result.workbook);
        await updateExcelBanner();
        App.showToast(`Connected to ${result.fileName}`, 'success');
      }
    } catch (e) {
      App.showToast('Failed to connect: ' + e.message, 'error');
    }
  }

  // Create new Excel file
  async function createExcelFile() {
    try {
      const result = await OnlineExcel.connectFile({ createNew: true });
      if (result.workbook) {
        window.currentWorkbook = result.workbook;
        excelConnected = true;
        await saveWorkbookToIndexedDB(result.workbook);
        await updateExcelBanner();
        App.showToast(`Created ${result.fileName}`, 'success');
      }
    } catch (e) {
      App.showToast('Failed to create: ' + e.message, 'error');
    }
  }

  // Re-grant permission
  async function regrantExcelPermission() {
    if (!window.OnlineExcel) return;
    const success = await OnlineExcel.regrantPermission();
    if (success) {
      App.showToast('Permission re-granted', 'success');
      await updateExcelBanner();
    } else {
      App.showToast('Permission denied', 'error');
    }
  }

  // Restore Excel connection from previous session
  async function restoreExcelConnection() {
    if (!window.OnlineExcel || !window.OnlineExcel.isFileSystemAccessSupported()) return;

    try {
      // Try to restore previous file handle
      const handle = await navigator.storage.getDirectory().then(dir => dir.getFileHandle('GonzalesInventory.xlsx', { create: false }));
      if (handle) {
        const file = await handle.getFile();
        const arrayBuffer = await file.arrayBuffer();
        await OnlineExcel.loadExcelJS();
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(arrayBuffer);
        window.currentWorkbook = result.workbook;
        excelConnected = true;
        await readWorkbookToIndexedDB(workbook);
        await updateExcelBanner();
      }
    } catch (e) {
      console.log('[ONLINE] No previous file handle to restore');
    }
  }

  // Read workbook data into IndexedDB
  async function readWorkbookToIndexedDB(workbook) {
    // Read ITEM_MASTER
    const itemSheet = workbook.getWorksheet('ITEM_MASTER');
    const items = [];
    itemSheet.eachRow((row, rowNum) => {
      if (rowNum > 1) {
        items.push({
          id: row.getCell(1).value,
          itemCode: row.getCell(2).value,
          description: row.getCell(3).value,
          category: row.getCell(4).value,
          unit: row.getCell(5).value,
          openingQty: Number(row.getCell(6).value) || 0,
          reorderLevel: Number(row.getCell(7).value) || 0,
          status: row.getCell(8).value,
          createdAt: row.getCell(9).value
        });
      }
    });
    await OnlineStorage.saveAll('items', items);

    // Read TRANSACTION_LOG
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    const transactions = [];
    txnSheet.eachRow((row, rowNum) => {
      if (rowNum > 1) {
        transactions.push({
          id: row.getCell(1).value,
          timestamp: row.getCell(2).value,
          itemId: row.getCell(3).value,
          itemCode: row.getCell(4).value,
          type: row.getCell(5).value,
          movementType: row.getCell(6).value,
          quantity: Number(row.getCell(7).value) || 0,
          reference: row.getCell(8).value,
          remarks: row.getCell(9).value,
          userId: row.getCell(10).value,
          username: row.getCell(11).value
        });
      }
    });
    await OnlineStorage.saveAll('transactions', transactions);

    // Read SETTINGS
    const settingsSheet = workbook.getWorksheet('SETTINGS');
    const settings = [];
    settingsSheet.eachRow((row, rowNum) => {
      if (rowNum > 1) {
        settings.push({ key: row.getCell(1).value, value: row.getCell(2).value });
      }
    });
    await OnlineStorage.saveAll('settings', settings);

    // AUDIT_LOG
    const auditSheet = workbook.getWorksheet('AUDIT_LOG');
    const logs = [];
    auditSheet.eachRow((row, rowNum) => {
      if (rowNum > 1) {
        logs.push({
          id: row.getCell(1).value,
          timestamp: row.getCell(2).value,
          userId: row.getCell(3).value,
          username: row.getCell(4).value,
          action: row.getCell(5).value,
          details: row.getCell(6).value
        });
      }
    });
    await OnlineStorage.saveAll('activityLog', logs);

    console.log('[ONLINE] Workbook data loaded into IndexedDB');
  }

  // Save current IndexedDB data to workbook
  async function saveWorkbookToIndexedDB(workbook) {
    // Update ITEM_MASTER
    const items = await OnlineStorage.getAll('items');
    const itemSheet = workbook.getWorksheet('ITEM_MASTER');
    // Clear data rows
    while (itemSheet.rowCount > 1) itemSheet.spliceRows(2, 1);
    for (const item of items) {
      itemSheet.addRow([item.id, item.itemCode, item.description, item.category, item.unit, item.openingQty, item.reorderLevel, item.status, item.createdAt]);
    }

    // Update TRANSACTION_LOG
    const transactions = await OnlineStorage.getAll('transactions');
    const txnSheet = workbook.getWorksheet('TRANSACTION_LOG');
    while (txnSheet.rowCount > 1) txnSheet.spliceRows(2, 1);
    for (const t of transactions) {
      txnSheet.addRow([t.id, t.timestamp, t.itemId, t.itemCode, t.type, t.movementType, t.quantity, t.reference, t.remarks, t.userId, t.username]);
    }

    // Update SETTINGS
    const settings = await OnlineStorage.getAll('settings');
    const setSheet = workbook.getWorksheet('SETTINGS');
    while (setSheet.rowCount > 1) setSheet.spliceRows(2, 1);
    for (const s of settings) {
      setSheet.addRow([s.key, s.value]);
    }

    // AUDIT_LOG
    const logs = await OnlineStorage.getAll('activityLog');
    const auditSheet = workbook.getWorksheet('AUDIT_LOG');
    while (auditSheet.rowCount > 1) auditSheet.spliceRows(2, 1);
    for (const log of logs) {
      auditSheet.addRow([log.id, log.timestamp, log.userId, log.username, log.action, log.details]);
    }

    // Recalculate STOCK_BALANCE
    const Inventory = window.Inventory;
    if (Inventory) {
      const balances = await Inventory.getAllStockBalances(true);
      const balSheet = workbook.getWorksheet('STOCK_BALANCE');
      while (balSheet.rowCount > 1) balSheet.spliceRows(2, 1);
      for (const b of balances) {
        balSheet.addRow([b.itemId, b.itemCode, b.description, b.category, b.unit, b.openingQty, b.totalIn, b.totalOut, b.totalAdjust, b.onHand, b.reorderLevel, b.status]);
      }
    }

    // PHYSICAL_COUNTS - read from transactions
    const pcTransactions = (await OnlineStorage.getAll('transactions')).filter(t => t.type === 'ADJUST' && t.remarks?.includes('Physical count'));
    const pcSheet = workbook.getWorksheet('PHYSICAL_COUNTS');
    while (pcSheet.rowCount > 1) pcSheet.spliceRows(2, 1);
    for (const t of pcTransactions) {
      // Parse remarks for details
      const remarks = t.remarks || '';
      const countDateMatch = remarks.match(/Count Date: ([^,]+)/);
      const systemMatch = remarks.match(/System: (\d+)/);
      const physicalMatch = remarks.match(/Physical: (\d+)/);
      const varianceMatch = remarks.match(/Variance: ([^,]+)/);
      pcSheet.addRow([
        t.id, t.timestamp, t.itemId, t.itemCode,
        countDateMatch ? countDateMatch[1] : '',
        systemMatch ? parseInt(systemMatch[1]) : 0,
        physicalMatch ? parseInt(physicalMatch[1]) : 0,
        varianceMatch ? parseInt(varianceMatch[1]) : 0,
        t.reference, t.username, t.remarks
      ]);
    }
  }

  // Save workbook to file
  async function saveWorkbookToFile() {
    if (!window.currentWorkbook) return;
    await OnlineExcel.saveWorkbook(window.currentWorkbook);
    document.getElementById('excel-status').textContent = `Excel: ${OnlineExcel.getFileName()}, last saved ${new Date().toLocaleTimeString()}`;
    document.getElementById('excel-status').style.color = 'green';
  }

  // Generate ID
  function generateId(prefix = 'ID') {
    return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase();
  }

  // Public API
  return {
    initialize,
    getMode: () => isOnlineMode ? 'online' : 'server',
    connectExcelFile,
    createExcelFile,
    regrantExcelPermission,
    saveWorkbookToFile,
    updateExcelBanner
  };
})();

// Auto-initialize on load
document.addEventListener('DOMContentLoaded', async () => {
  await AppOnline.initialize();
});

// Export for testing
if (typeof module !== 'undefined' && module.exports) {
  module.exports = AppOnline;
}