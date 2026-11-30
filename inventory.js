/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * inventory.js - Pure inventory logic (no DOM access)
 * Works in both browser and Node.js for testing
 */

const Inventory = (function() {
  'use strict';

  // Import App utilities (in browser, App is global; in Node, we'll mock)
  let App = null;
  if (typeof window !== 'undefined' && window.App) {
    App = window.App;
  } else if (typeof global !== 'undefined' && global.App) {
    App = global.App;
  }

  // Constants (duplicated for Node compatibility)
  const MOVEMENT_TYPES = {
    SOLD: 'Sold',
    DISPATCHED: 'Dispatched',
    CONSUMED: 'Consumed',
    TRANSFERRED: 'Transferred',
    ADJUSTMENT: 'Adjustment',
    OPENING: 'Opening'
  };

  const TRANSACTION_TYPES = {
    IN: 'IN',
    OUT: 'OUT',
    ADJUST: 'ADJUST'
  };

  const ITEM_STATUS = {
    ACTIVE: 'Active',
    INACTIVE: 'Inactive',
    DISCONTINUED: 'Discontinued'
  };

  // ============================================================
  // VALIDATION HELPERS
  // ============================================================

  function validateRequired(fields) {
    for (const [name, value] of Object.entries(fields)) {
      if (value === undefined || value === null || String(value).trim() === '') {
        return { valid: false, message: `${name} is required` };
      }
    }
    return { valid: true };
  }

  function validatePositiveNumber(value, fieldName) {
    const num = Number(value);
    if (isNaN(num) || !Number.isInteger(num) || num <= 0) {
      return { valid: false, message: `${fieldName} must be a positive whole number` };
    }
    return { valid: true, value: num };
  }

  function validateItemExists(itemId) {
    const item = App.findById(App.STORAGE_KEYS.ITEMS, itemId);
    if (!item) return { valid: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { valid: false, message: 'Item is not active' };
    return { valid: true, item };
  }

  function validateDuplicateReference(reference, excludeId = null) {
    if (!reference || !reference.trim()) return { valid: true };
    const transactions = App.getAll(App.STORAGE_KEYS.TRANSACTIONS);
    const duplicate = transactions.find(t =>
      t.reference === reference.trim() && t.id !== excludeId
    );
    if (duplicate) return { valid: false, message: 'Duplicate reference number' };
    return { valid: true };
  }

  function validateOverIssue(itemId, quantity, isAdmin, overrideReason = '') {
    const item = App.findById(App.STORAGE_KEYS.ITEMS, itemId);
    if (!item) return { valid: false, message: 'Item not found' };

    const onHand = calculateOnHand(itemId);
    if (quantity > onHand) {
      if (isAdmin && overrideReason && overrideReason.trim()) {
        return { valid: true, override: true, onHand, message: `Over-issue override: ${onHand} available, ${quantity} requested` };
      }
      return { valid: false, message: `Insufficient stock. Available: ${onHand}, Requested: ${quantity}` };
    }
    return { valid: true, onHand };
  }

  // ============================================================
  // ITEM MASTER OPERATIONS
  // ============================================================

  function getAllItems(activeOnly = true) {
    let items = App.getAll(App.STORAGE_KEYS.ITEMS);
    if (activeOnly) {
      items = items.filter(i => i.status === ITEM_STATUS.ACTIVE);
    }
    return items.sort((a, b) => (a.itemCode || '').localeCompare(b.itemCode || ''));
  }

  function getItemById(itemId) {
    return App.findById(App.STORAGE_KEYS.ITEMS, itemId);
  }

  function getItemByCode(itemCode) {
    return App.findByField(App.STORAGE_KEYS.ITEMS, 'itemCode', itemCode);
  }

  function createItem(data) {
    // Validate
    const required = validateRequired({
      'Item Code': data.itemCode,
      'Description': data.description,
      'Category': data.category,
      'Unit': data.unit,
      'Opening Quantity': data.openingQty,
      'Reorder Level': data.reorderLevel
    });
    if (!required.valid) return { success: false, message: required.message };

    const itemCode = String(data.itemCode).trim().toUpperCase();
    if (getItemByCode(itemCode)) {
      return { success: false, message: 'Item code already exists' };
    }

    const qtyCheck = validatePositiveNumber(data.openingQty, 'Opening Quantity');
    if (!qtyCheck.valid) return { success: false, message: qtyCheck.message };

    const reorderCheck = validatePositiveNumber(data.reorderLevel, 'Reorder Level');
    if (!reorderCheck.valid) return { success: false, message: reorderCheck.message };

    const now = new Date().toISOString();
    const item = {
      id: App.generateId('ITM'),
      itemCode,
      description: String(data.description).trim(),
      category: data.category,
      unit: data.unit,
      openingQty: qtyCheck.value,
      reorderLevel: reorderCheck.value,
      status: data.status || ITEM_STATUS.ACTIVE,
      createdAt: now
    };

    App.addItem(App.STORAGE_KEYS.ITEMS, item);

    // Create opening transaction if openingQty > 0
    if (item.openingQty > 0) {
      recordTransaction({
        itemId: item.id,
        itemCode: item.itemCode,
        type: TRANSACTION_TYPES.IN,
        movementType: MOVEMENT_TYPES.OPENING,
        quantity: item.openingQty,
        reference: 'OPENING-' + item.itemCode,
        remarks: 'Opening balance'
      });
    }

    App.logActivity('ITEM_CREATED', `Item created: ${item.itemCode} - ${item.description}`, item.id);
    return { success: true, item };
  }

  function updateItem(itemId, data) {
    const item = getItemById(itemId);
    if (!item) return { success: false, message: 'Item not found' };

    // Cannot change itemCode or openingQty if transactions exist
    const transactions = App.filterBy(App.STORAGE_KEYS.TRANSACTIONS, t => t.itemId === itemId);
    if (transactions.length > 0) {
      delete data.itemCode;
      delete data.openingQty;
    }

    if (data.reorderLevel !== undefined) {
      const reorderCheck = validatePositiveNumber(data.reorderLevel, 'Reorder Level');
      if (!reorderCheck.valid) return { success: false, message: reorderCheck.message };
      data.reorderLevel = reorderCheck.value;
    }

    const updated = App.updateItem(App.STORAGE_KEYS.ITEMS, itemId, data);
    if (updated) {
      App.logActivity('ITEM_UPDATED', `Item updated: ${item.itemCode}`, itemId);
      return { success: true };
    }
    return { success: false, message: 'Update failed' };
  }

  function deactivateItem(itemId) {
    const item = getItemById(itemId);
    if (!item) return { success: false, message: 'Item not found' };

    const transactions = App.filterBy(App.STORAGE_KEYS.TRANSACTIONS, t => t.itemId === itemId);
    if (transactions.length > 0) {
      // Mark as discontinued instead of deleting
      App.updateItem(App.STORAGE_KEYS.ITEMS, itemId, { status: ITEM_STATUS.DISCONTINUED });
      App.logActivity('ITEM_DISCONTINUED', `Item discontinued: ${item.itemCode}`, itemId);
      return { success: true, message: 'Item marked as discontinued' };
    } else {
      App.deleteItem(App.STORAGE_KEYS.ITEMS, itemId);
      App.logActivity('ITEM_DELETED', `Item deleted: ${item.itemCode}`, itemId);
      return { success: true, message: 'Item deleted' };
    }
  }

  // ============================================================
  // STOCK CALCULATIONS
  // ============================================================

  function calculateOnHand(itemId) {
    const item = getItemById(itemId);
    if (!item) return 0;

    const transactions = App.filterBy(App.STORAGE_KEYS.TRANSACTIONS, t => t.itemId === itemId);

    let totalIn = 0;
    let totalOut = 0;
    let totalAdjust = 0;

    for (const t of transactions) {
      if (t.type === TRANSACTION_TYPES.IN) totalIn += Number(t.quantity) || 0;
      else if (t.type === TRANSACTION_TYPES.OUT) totalOut += Number(t.quantity) || 0;
      else if (t.type === TRANSACTION_TYPES.ADJUST) totalAdjust += Number(t.quantity) || 0;
    }

    return (Number(item.openingQty) || 0) + totalIn - totalOut + totalAdjust;
  }

  function calculateStockBalance(item) {
    const onHand = calculateOnHand(item.id);
    const totalIn = getTotalMovement(item.id, TRANSACTION_TYPES.IN);
    const totalOut = getTotalMovement(item.id, TRANSACTION_TYPES.OUT);
    const totalAdjust = getTotalMovement(item.id, TRANSACTION_TYPES.ADJUST);
    const status = onHand <= (Number(item.reorderLevel) || 0) ? 'REORDER' : 'OK';

    return {
      itemId: item.id,
      itemCode: item.itemCode,
      description: item.description,
      category: item.category,
      unit: item.unit,
      openingQty: Number(item.openingQty) || 0,
      totalIn,
      totalOut,
      totalAdjust,
      onHand,
      reorderLevel: Number(item.reorderLevel) || 0,
      status
    };
  }

  function getTotalMovement(itemId, type) {
    const transactions = App.filterBy(App.STORAGE_KEYS.TRANSACTIONS, t => t.itemId === itemId && t.type === type);
    return transactions.reduce((sum, t) => sum + (Number(t.quantity) || 0), 0);
  }

  function getAllStockBalances(activeOnly = true) {
    const items = getAllItems(activeOnly);
    return items.map(calculateStockBalance);
  }

  function getLowStockItems() {
    const balances = getAllStockBalances(true);
    return balances.filter(b => b.status === 'REORDER');
  }

  // ============================================================
  // TRANSACTION OPERATIONS
  // ============================================================

  function recordTransaction(data) {
    const transaction = {
      id: App.generateId('TXN'),
      timestamp: new Date().toISOString(),
      itemId: data.itemId,
      itemCode: data.itemCode,
      type: data.type,
      movementType: data.movementType,
      quantity: Number(data.quantity),
      reference: String(data.reference || '').trim(),
      remarks: String(data.remarks || '').trim(),
      userId: data.userId || (App.getCurrentUser()?.id || 'system'),
      username: data.username || (App.getCurrentUser()?.username || 'system')
    };

    App.addItem(App.STORAGE_KEYS.TRANSACTIONS, transaction);
    return transaction;
  }

  function doStockIn(data, user) {
    // Validate
    const required = validateRequired({
      'Item': data.itemId,
      'Quantity': data.quantity,
      'Reference': data.reference
    });
    if (!required.valid) return { success: false, message: required.message };

    const itemCheck = validateItemExists(data.itemId);
    if (!itemCheck.valid) return { success: false, message: itemCheck.message };
    const item = itemCheck.item;

    const qtyCheck = validatePositiveNumber(data.quantity, 'Quantity');
    if (!qtyCheck.valid) return { success: false, message: qtyCheck.message };

    const dupCheck = validateDuplicateReference(data.reference);
    if (!dupCheck.valid) return { success: false, message: dupCheck.message };

    const transaction = recordTransaction({
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: TRANSACTION_TYPES.IN,
      movementType: data.movementType || MOVEMENT_TYPES.OPENING,
      quantity: qtyCheck.value,
      reference: data.reference,
      remarks: data.remarks,
      userId: user?.id,
      username: user?.username
    });

    App.logActivity('STOCK_IN', `Stock IN: ${item.itemCode} - Qty: ${qtyCheck.value}, Ref: ${data.reference}`, transaction.id);
    return { success: true, transaction };
  }

  function doStockOut(data, user, isAdmin = false) {
    // Validate
    const required = validateRequired({
      'Item': data.itemId,
      'Quantity': data.quantity,
      'Reference': data.reference,
      'Movement Type': data.movementType
    });
    if (!required.valid) return { success: false, message: required.message };

    const itemCheck = validateItemExists(data.itemId);
    if (!itemCheck.valid) return { success: false, message: itemCheck.message };
    const item = itemCheck.item;

    const qtyCheck = validatePositiveNumber(data.quantity, 'Quantity');
    if (!qtyCheck.valid) return { success: false, message: qtyCheck.message };

    const dupCheck = validateDuplicateReference(data.reference);
    if (!dupCheck.valid) return { success: false, message: dupCheck.message };

    const overCheck = validateOverIssue(data.itemId, qtyCheck.value, isAdmin, data.overrideReason);
    if (!overCheck.valid) return { success: false, message: overCheck.message };

    const transaction = recordTransaction({
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: TRANSACTION_TYPES.OUT,
      movementType: data.movementType,
      quantity: qtyCheck.value,
      reference: data.reference,
      remarks: data.remarks + (overCheck.override ? ` [ADMIN OVERRIDE: ${data.overrideReason}]` : ''),
      userId: user?.id,
      username: user?.username
    });

    if (overCheck.override) {
      App.logActivity('STOCK_OUT_OVERRIDE', `Stock OUT override: ${item.itemCode} - Qty: ${qtyCheck.value}, Available: ${overCheck.onHand}, Reason: ${data.overrideReason}`, transaction.id);
    } else {
      App.logActivity('STOCK_OUT', `Stock OUT: ${item.itemCode} - Qty: ${qtyCheck.value}, Ref: ${data.reference}`, transaction.id);
    }

    return { success: true, transaction, override: overCheck.override || false };
  }

  function doAdjustment(data, user) {
    const required = validateRequired({
      'Item': data.itemId,
      'Quantity': data.quantity,
      'Reference': data.reference
    });
    if (!required.valid) return { success: false, message: required.message };

    const itemCheck = validateItemExists(data.itemId);
    if (!itemCheck.valid) return { success: false, message: itemCheck.message };
    const item = itemCheck.item;

    const qty = Number(data.quantity);
    if (isNaN(qty) || qty === 0) {
      return { success: false, message: 'Quantity must be a non-zero number' };
    }

    const dupCheck = validateDuplicateReference(data.reference);
    if (!dupCheck.valid) return { success: false, message: dupCheck.message };

    const transaction = recordTransaction({
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: TRANSACTION_TYPES.ADJUST,
      movementType: MOVEMENT_TYPES.ADJUSTMENT,
      quantity: qty,
      reference: data.reference,
      remarks: data.remarks,
      userId: user?.id,
      username: user?.username
    });

    App.logActivity('ADJUSTMENT', `Adjustment: ${item.itemCode} - Qty: ${qty > 0 ? '+' : ''}${qty}, Ref: ${data.reference}`, transaction.id);
    return { success: true, transaction };
  }

  function reconcilePhysicalCount(data, user) {
    const required = validateRequired({
      'Item': data.itemId,
      'Physical Quantity': data.physicalQty,
      'Count Date': data.countDate,
      'Reference': data.reference
    });
    if (!required.valid) return { success: false, message: required.message };

    const itemCheck = validateItemExists(data.itemId);
    if (!itemCheck.valid) return { success: false, message: itemCheck.message };
    const item = itemCheck.item;

    const physicalQty = Number(data.physicalQty);
    if (isNaN(physicalQty) || physicalQty < 0) {
      return { success: false, message: 'Physical quantity must be a non-negative number' };
    }

    const systemQty = calculateOnHand(data.itemId);
    const variance = physicalQty - systemQty;

    if (variance === 0) {
      return { success: false, message: 'No variance - physical count matches system' };
    }

    const dupCheck = validateDuplicateReference(data.reference);
    if (!dupCheck.valid) return { success: false, message: dupCheck.message };

    const remarks = `Physical count reconciliation - Count Date: ${data.countDate}, System: ${systemQty}, Physical: ${physicalQty}, Variance: ${variance > 0 ? '+' : ''}${variance}. ${data.remarks || ''}`;

    const transaction = recordTransaction({
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: TRANSACTION_TYPES.ADJUST,
      movementType: MOVEMENT_TYPES.ADJUSTMENT,
      quantity: variance,
      reference: data.reference,
      remarks,
      userId: user?.id,
      username: user?.username
    });

    App.logActivity('PHYSICAL_COUNT', `Physical count: ${item.itemCode} - System: ${systemQty}, Physical: ${physicalQty}, Variance: ${variance > 0 ? '+' : ''}${variance}, Ref: ${data.reference}`, transaction.id);
    return { success: true, transaction, systemQty, physicalQty, variance };
  }

  // ============================================================
  // TRANSACTION LOG QUERIES
  // ============================================================

  function getTransactionHistory(filters = {}) {
    let transactions = [...App.getAll(App.STORAGE_KEYS.TRANSACTIONS)];

    // Sort by timestamp descending
    transactions.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));

    if (filters.itemId) {
      transactions = transactions.filter(t => t.itemId === filters.itemId);
    }
    if (filters.type) {
      transactions = transactions.filter(t => t.type === filters.type);
    }
    if (filters.movementType) {
      transactions = transactions.filter(t => t.movementType === filters.movementType);
    }
    if (filters.dateFrom) {
      const from = new Date(filters.dateFrom);
      transactions = transactions.filter(t => new Date(t.timestamp) >= from);
    }
    if (filters.dateTo) {
      const to = new Date(filters.dateTo);
      to.setHours(23, 59, 59, 999);
      transactions = transactions.filter(t => new Date(t.timestamp) <= to);
    }
    if (filters.reference) {
      const ref = filters.reference.toLowerCase();
      transactions = transactions.filter(t => t.reference.toLowerCase().includes(ref));
    }
    if (filters.limit) {
      transactions = transactions.slice(0, filters.limit);
    }

    return transactions;
  }

  function getRecentMovements(limit = 10) {
    return getTransactionHistory({ limit });
  }

  // ============================================================
  // REPORTS
  // ============================================================

  function getItemBalanceReport(filters = {}) {
    let balances = getAllStockBalances(true);

    if (filters.category) {
      balances = balances.filter(b => b.category === filters.category);
    }
    if (filters.status) {
      balances = balances.filter(b => b.status === filters.status);
    }

    return balances;
  }

  function getStockMovementReport(filters = {}) {
    let transactions = getTransactionHistory(filters);

    // Enrich with item details
    return transactions.map(t => {
      const item = getItemById(t.itemId);
      return {
        ...t,
        description: item?.description || '',
        category: item?.category || '',
        unit: item?.unit || ''
      };
    });
  }

  function getReorderReport() {
    return getLowStockItems();
  }

  function getVarianceReport() {
    // Get all ADJUST transactions that look like physical count reconciliations
    const transactions = App.filterBy(App.STORAGE_KEYS.TRANSACTIONS, t =>
      t.type === TRANSACTION_TYPES.ADJUST &&
      t.remarks &&
      t.remarks.includes('Physical count reconciliation')
    );

    return transactions.map(t => {
      const item = getItemById(t.itemId);
      // Parse remarks for details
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
  }

  // ============================================================
  // DASHBOARD DATA
  // ============================================================

  function getDashboardData() {
    const items = getAllItems(true);
    const balances = getAllStockBalances(true);
    const lowStock = balances.filter(b => b.status === 'REORDER');
    const recentMovements = getRecentMovements(10);

    const totalItems = items.length;
    const lowStockCount = lowStock.length;
    const totalOnHand = balances.reduce((sum, b) => sum + b.onHand, 0);
    const lastRefresh = new Date().toISOString();

    return {
      totalItems,
      lowStockCount,
      totalOnHand,
      lastRefresh,
      recentMovements,
      lowStockItems: lowStock.slice(0, 10)
    };
  }

  // ============================================================
  // PUBLIC API
  // ============================================================

  const api = {
    // Constants
    MOVEMENT_TYPES,
    TRANSACTION_TYPES,
    ITEM_STATUS,

    // Items
    getAllItems,
    getItemById,
    getItemByCode,
    createItem,
    updateItem,
    deactivateItem,

    // Stock
    calculateOnHand,
    calculateStockBalance,
    getAllStockBalances,
    getLowStockItems,

    // Transactions
    recordTransaction,
    doStockIn,
    doStockOut,
    doAdjustment,
    reconcilePhysicalCount,
    getTransactionHistory,
    getRecentMovements,

    // Reports
    getItemBalanceReport,
    getStockMovementReport,
    getReorderReport,
    getVarianceReport,

    // Dashboard
    getDashboardData
  };

  // Export for Node.js testing
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }

  // Expose globally for browser
  if (typeof window !== 'undefined') {
    window.Inventory = api;
  }

  return api;
})();