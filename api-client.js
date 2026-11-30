/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * api-client.js - Server-first API client with localStorage fallback
 * Uses fetch + ExcelJS backend, falls back to localStorage when offline
 */

const API = (function() {
  'use strict';

  // ============================================================
  // CONFIG & STATE
  // ============================================================
  const STORAGE_KEYS = {
    items: 'gwi_items',
    transactions: 'gwi_transactions',
    activityLog: 'gwi_activity_log',
    settings: 'gwi_settings',
    theme: 'gwi_theme',
    recorder: 'gwi_recorder',
    offlineQueue: 'gwi_offline_queue'
  };

  let offlineMode = false;
  let useLocalStorage = false;

  // Role hierarchy (kept for compatibility, but all access allowed)
  const ROLES = { admin: 3, staff: 2, viewer: 1 };
  const ROLE_HIERARCHY = { admin: 3, staff: 2, viewer: 1 };

  const MOVEMENT_TYPES = ['Sold', 'Dispatched', 'Consumed', 'Transferred', 'Adjustment', 'Delivery', 'Opening'];
  const TRANSACTION_TYPES = ['IN', 'OUT', 'ADJUST'];
  const ITEM_STATUS = { ACTIVE: 'Active', INACTIVE: 'Inactive', DISCONTINUED: 'Discontinued' };
  const CATEGORIES = ['Gallons', 'Containers', 'Accessories', 'Supplies', 'Others'];
  const UNITS = ['pcs', 'gal', 'L', 'box', 'pack', 'set'];

  const DEFAULT_SETTINGS = {
    businessName: 'Gonzales Drinking Water - Arpili Branch',
    businessAddress: 'Balamban, Cebu',
    businessPhone: '',
    autoBackupEnabled: 'true',
    lowStockAlertEnabled: 'true',
    sessionTimeoutMinutes: '30'
  };

  // ============================================================
  // UTILITIES
  // ============================================================

  function generateId(prefix) {
    return prefix + Date.now().toString(36).toUpperCase() + Math.random().toString(36).substr(2, 4).toUpperCase();
  }

  function formatDate(date) {
    if (!date) return '';
    const d = new Date(date);
    return d.toISOString().split('T')[0];
  }

  function formatDateTime(date) {
    if (!date) return '';
    const d = new Date(date);
    return d.toLocaleString();
  }

  function formatNumber(num) {
    if (num === null || num === undefined) return '';
    return Number(num).toLocaleString();
  }

  function debounce(fn, delay) {
    let timeoutId;
    return (...args) => {
      clearTimeout(timeoutId);
      timeoutId = setTimeout(() => fn.apply(this, args), delay);
    };
  }

  function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  // ============================================================
  // LOCALSTORAGE FALLBACK
  // ============================================================

  function getAll(key) {
    try {
      return JSON.parse(localStorage.getItem(key) || '[]');
    } catch {
      return [];
    }
  }

  function saveAll(key, data) {
    localStorage.setItem(key, JSON.stringify(data));
  }

  function findById(key, id) {
    return getAll(key).find(item => item.id === id);
  }

  function findByField(key, field, value) {
    return getAll(key).find(item => item[field] === value);
  }

  function filterBy(key, filterFn) {
    return getAll(key).filter(filterFn);
  }

  // --- ITEMS (local) ---
  function createItemLocal(data) {
    const items = getAll(STORAGE_KEYS.items);
    if (items.find(i => i.itemCode === data.itemCode.toUpperCase())) {
      return { success: false, message: 'Item code already exists' };
    }
    const item = {
      id: generateId('ITM'),
      ...data,
      itemCode: data.itemCode.toUpperCase(),
      status: data.status || ITEM_STATUS.ACTIVE,
      createdAt: new Date().toISOString()
    };
    items.push(item);
    saveAll(STORAGE_KEYS.items, items);
    return { success: true, item };
  }

  function updateItemLocal(itemId, data) {
    const items = getAll(STORAGE_KEYS.items);
    const idx = items.findIndex(i => i.id === itemId);
    if (idx === -1) return { success: false, message: 'Item not found' };
    const updated = { ...items[idx], ...data };
    if (data.itemCode) updated.itemCode = data.itemCode.toUpperCase();
    items[idx] = updated;
    saveAll(STORAGE_KEYS.items, items);
    return { success: true };
  }

  function deactivateItemLocal(itemId) {
    const items = getAll(STORAGE_KEYS.items);
    const item = items.find(i => i.id === itemId);
    if (!item) return { success: false, message: 'Item not found' };
    // Always set to Inactive - never delete (preserves history)
    item.status = ITEM_STATUS.INACTIVE;
    saveAll(STORAGE_KEYS.items, items);
    return { success: true, message: 'Item marked inactive' };
  }

  // --- TRANSACTIONS (local) ---
  function getTransactionsLocal(filters = {}) {
    let txns = getAll(STORAGE_KEYS.transactions);
    if (filters.itemId) txns = txns.filter(t => t.itemId === filters.itemId);
    if (filters.type) txns = txns.filter(t => t.type === filters.type);
    if (filters.movementType) txns = txns.filter(t => t.movementType === filters.movementType);
    if (filters.dateFrom) txns = txns.filter(t => new Date(t.timestamp) >= new Date(filters.dateFrom));
    if (filters.dateTo) {
      const to = new Date(filters.dateTo);
      to.setHours(23, 59, 59, 999);
      txns = txns.filter(t => new Date(t.timestamp) <= to);
    }
    if (filters.reference) {
      const ref = filters.reference.toLowerCase();
      txns = txns.filter(t => String(t.reference).toLowerCase().includes(ref));
    }
    if (filters.limit) txns = txns.slice(0, parseInt(filters.limit));
    return txns;
  }

  function recordTransactionLocal(txn) {
    const txns = getAll(STORAGE_KEYS.transactions);
    if (txns.find(t => t.reference === txn.reference)) {
      return { success: false, message: 'Duplicate reference number' };
    }
    txns.push({ ...txn, id: generateId('TXN'), timestamp: new Date().toISOString() });
    saveAll(STORAGE_KEYS.transactions, txns);
    return { success: true, transaction: txns[txns.length - 1] };
  }

  function doStockInLocal(data) {
    const item = findById(STORAGE_KEYS.items, data.itemId);
    if (!item) return { success: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { success: false, message: 'Item is not active' };
    if (!Number.isInteger(Number(data.quantity)) || Number(data.quantity) <= 0) {
      return { success: false, message: 'Quantity must be a positive integer' };
    }
    if (!data.reference || !data.reference.trim()) {
      return { success: false, message: 'Reference is required' };
    }
    const txn = {
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: 'IN',
      movementType: data.movementType || 'Delivery',
      quantity: Number(data.quantity),
      reference: data.reference,
      remarks: data.remarks || '',
      userId: 'USR-DIRECT',
      username: data.username || 'Staff'
    };
    return recordTransactionLocal(txn);
  }

  function doStockOutLocal(data) {
    const item = findById(STORAGE_KEYS.items, data.itemId);
    if (!item) return { success: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { success: false, message: 'Item is not active' };
    if (!Number.isInteger(Number(data.quantity)) || Number(data.quantity) <= 0) {
      return { success: false, message: 'Quantity must be a positive integer' };
    }
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === data.itemId);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    const openingQty = Number(item.openingQty) || 0;
    const onHand = openingQty + totalIn - totalOut + totalAdjust;
    const qty = Number(data.quantity);
    const isOverride = !!(qty > onHand && data.overrideReason && data.overrideReason.trim());
    if (qty > onHand && !isOverride) {
      return { success: false, message: `Insufficient stock. Available: ${onHand}, Requested: ${qty}` };
    }
    const txn = {
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: 'OUT',
      movementType: data.movementType,
      quantity: qty,
      reference: data.reference,
      remarks: (data.remarks || '') + (isOverride ? ` [OVERRIDE: ${data.overrideReason}]` : ''),
      userId: 'USR-DIRECT',
      username: data.username || 'Staff'
    };
    const result = recordTransactionLocal(txn);
    if (result.success) {
      result.override = isOverride;
    }
    return result;
  }

  function doAdjustmentLocal(data) {
    const item = findById(STORAGE_KEYS.items, data.itemId);
    if (!item) return { success: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { success: false, message: 'Item is not active' };
    if (!Number.isInteger(Number(data.quantity)) || Number(data.quantity) === 0) {
      return { success: false, message: 'Quantity must be a non-zero integer' };
    }
    const txn = {
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: 'ADJUST',
      movementType: 'Adjustment',
      quantity: Number(data.quantity),
      reference: data.reference,
      remarks: data.remarks || '',
      userId: 'USR-DIRECT',
      username: data.username || 'Staff'
    };
    return recordTransactionLocal(txn);
  }

  function reconcilePhysicalCountLocal(data) {
    const item = findById(STORAGE_KEYS.items, data.itemId);
    if (!item) return { success: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { success: false, message: 'Item is not active' };
    if (!Number.isInteger(Number(data.physicalQty)) || Number(data.physicalQty) < 0) {
      return { success: false, message: 'Physical quantity must be a non-negative integer' };
    }
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === data.itemId);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    const openingQty = Number(item.openingQty) || 0;
    const systemQty = openingQty + totalIn - totalOut + totalAdjust;
    const physicalQty = Number(data.physicalQty);
    const variance = physicalQty - systemQty;
    if (variance === 0) return { success: false, message: 'No variance - physical count matches system' };
    const adjRemarks = `Physical count reconciliation - Count Date: ${data.countDate}, System: ${systemQty}, Physical: ${physicalQty}, Variance: ${variance > 0 ? '+' : ''}${variance}. ${data.remarks || ''}`;
    const adjTxn = {
      itemId: data.itemId,
      itemCode: item.itemCode,
      type: 'ADJUST',
      movementType: 'Adjustment',
      quantity: variance,
      reference: data.reference,
      remarks: adjRemarks,
      userId: 'USR-DIRECT',
      username: data.username || 'Staff'
    };
    recordTransactionLocal(adjTxn);
    return { success: true, transaction: adjTxn, systemQty, physicalQty, variance };
  }

  // --- STOCK BALANCES (local) ---
  function calculateOnHandLocal(item) {
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === item.id);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    return (Number(item.openingQty) || 0) + totalIn - totalOut + totalAdjust;
  }

  function calculateStockBalanceLocal(item) {
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === item.id);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    const openingQty = Number(item.openingQty) || 0;
    const onHand = openingQty + totalIn - totalOut + totalAdjust;
    const reorderLevel = Number(item.reorderLevel) || 0;
    return {
      itemId: item.id,
      itemCode: item.itemCode,
      description: item.description,
      category: item.category,
      unit: item.unit,
      openingQty,
      totalIn,
      totalOut,
      totalAdjust,
      onHand,
      reorderLevel,
      status: onHand <= reorderLevel ? 'REORDER' : 'OK'
    };
  }

  function getAllStockBalancesLocal() {
    return getAll(STORAGE_KEYS.items)
      .filter(i => i.status === ITEM_STATUS.ACTIVE)
      .map(calculateStockBalanceLocal);
  }

  function getDashboardDataLocal() {
    const items = getAll(STORAGE_KEYS.items).filter(i => i.status === ITEM_STATUS.ACTIVE);
    const balances = getAllStockBalancesLocal();
    const lowStock = balances.filter(b => b.status === 'REORDER');
    const recentMovements = getAll(STORAGE_KEYS.transactions).slice(-10).reverse();
    return {
      totalItems: items.length,
      lowStockCount: lowStock.length,
      totalOnHand: balances.reduce((sum, b) => sum + (Number(b.onHand) || 0), 0),
      lastRefresh: new Date().toISOString(),
      recentMovements,
      lowStockItems: lowStock.slice(0, 10)
    };
  }

  function getItemBalanceReportLocal() {
    return getAllStockBalancesLocal();
  }

  function getStockMovementReportLocal(filters = {}) {
    let txns = getTransactionsLocal(filters);
    const items = getAll(STORAGE_KEYS.items);
    return txns.map(t => {
      const item = items.find(i => i.id === t.itemId);
      return { ...t, description: item?.description || '', category: item?.category || '', unit: item?.unit || '' };
    });
  }

  function getReorderReportLocal() {
    return getAllStockBalancesLocal().filter(b => b.status === 'REORDER');
  }

  function getVarianceReportLocal() {
    const txns = getAll(STORAGE_KEYS.transactions).filter(t =>
      t.type === 'ADJUST' && t.remarks && t.remarks.includes('Physical count reconciliation')
    );
    const items = getAll(STORAGE_KEYS.items);
    return txns.map(t => {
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
  }

  function getRecentMovementsLocal(limit = 10) {
    return getAll(STORAGE_KEYS.transactions).slice(-limit).reverse();
  }

  function getAllUsersLocal() {
    return [];
  }

  function createUserLocal() { return { success: false, message: 'Not available in local mode' }; }
  function updateUserLocal() { return { success: false, message: 'Not available in local mode' }; }
  function resetUserPasswordLocal() { return { success: false, message: 'Not available in local mode' }; }

  function getSettingsLocal() {
    try {
      const stored = JSON.parse(localStorage.getItem(STORAGE_KEYS.settings) || '{}');
      return { ...DEFAULT_SETTINGS, ...stored };
    } catch {
      return { ...DEFAULT_SETTINGS };
    }
  }

  function saveSettingsLocal(settings) {
    localStorage.setItem(STORAGE_KEYS.settings, JSON.stringify(settings));
    return { success: true };
  }

  function downloadBackupLocal() {
    return {
      version: '1.0',
      exportDate: new Date().toISOString(),
      items: getAll(STORAGE_KEYS.items),
      transactions: getAll(STORAGE_KEYS.transactions),
      balances: getAllStockBalancesLocal(),
      activityLog: getAll(STORAGE_KEYS.activityLog),
      settings: getSettingsLocal()
    };
  }

  function importBackupLocal(backup) {
    if (!backup || !backup.version) return { success: false, message: 'Invalid backup format' };
    if (backup.items) saveAll(STORAGE_KEYS.items, backup.items);
    if (backup.transactions) saveAll(STORAGE_KEYS.transactions, backup.transactions);
    if (backup.activityLog) saveAll(STORAGE_KEYS.activityLog, backup.activityLog);
    if (backup.settings) saveSettingsLocal(backup.settings);
    return { success: true };
  }

  function getActivityLogLocal() {
    return getAll(STORAGE_KEYS.activityLog);
  }

  function logActivityLocal(action, details) {
    const log = {
      id: generateId('AUD'),
      timestamp: new Date().toISOString(),
      userId: 'USR-DIRECT',
      username: 'Staff',
      action,
      details
    };
    const logs = getAll(STORAGE_KEYS.activityLog);
    logs.push(log);
    saveAll(STORAGE_KEYS.activityLog, logs);
  }

  // ============================================================
  // SERVER-FIRST API
  // ============================================================

  async function apiRequest(url, options = {}) {
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 10000);
    try {
      const response = await fetch(url, {
        ...options,
        headers: { 'Content-Type': 'application/json', ...options.headers },
        signal: controller.signal
      });
      clearTimeout(timeoutId);
      if (!response.ok) {
        const err = await response.json().catch(() => ({ message: 'Request failed' }));
        throw new Error(err.message || `HTTP ${response.status}`);
      }
      return await response.json();
    } catch (e) {
      clearTimeout(timeoutId);
      throw e;
    }
  }

  // --- ITEMS ---
  async function getItems(activeOnly = true) {
    try {
      const result = await apiRequest('/api/items');
      let items = result.data || [];
      if (activeOnly) items = items.filter(i => i.status === ITEM_STATUS.ACTIVE);
      return items;
    } catch (e) {
      return getAll(STORAGE_KEYS.items).filter(i => !activeOnly || i.status === ITEM_STATUS.ACTIVE);
    }
  }

  async function getItemById(id) {
    try {
      const result = await apiRequest(`/api/items/${id}`);
      return result.data;
    } catch (e) {
      return findById(STORAGE_KEYS.items, id);
    }
  }

  async function getItemByCode(code) {
    const items = await getItems(false);
    return items.find(i => i.itemCode === code.toUpperCase());
  }

  async function createItem(data) {
    try {
      const result = await apiRequest('/api/items', {
        method: 'POST',
        body: JSON.stringify(data)
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      // Don't fallback to localStorage for validation errors (400)
      if (e.message && (e.message.includes('already exists') || e.message.includes('required') || e.message.includes('must be') || e.message.includes('Item code'))) {
        return { success: false, message: e.message };
      }
      const localResult = createItemLocal(data);
      if (localResult.success) {
        addToOfflineQueue({ type: 'item-create', endpoint: '/api/items', method: 'POST', data });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  async function updateItemServer(itemId, data) {
    try {
      const result = await apiRequest(`/api/items/${itemId}`, {
        method: 'PUT',
        body: JSON.stringify(data)
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      const localResult = updateItemLocal(itemId, data);
      if (localResult.success) {
        addToOfflineQueue({ type: 'item-update', endpoint: `/api/items/${itemId}`, method: 'PUT', data: { ...data, id: itemId } });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  async function deactivateItemServer(itemId) {
    try {
      const result = await apiRequest(`/api/items/${itemId}`, { method: 'DELETE' });
      return result;
    } catch (e) {
      return deactivateItemLocal(itemId);
    }
  }

  // --- TRANSACTIONS ---
  async function getTransactions(filters = {}) {
    try {
      const params = new URLSearchParams();
      Object.entries(filters).forEach(([k, v]) => { if (v !== undefined) params.append(k, v); });
      const result = await apiRequest(`/api/transactions?${params.toString()}`);
      return result.data || [];
    } catch (e) {
      return getTransactionsLocal(filters);
    }
  }

  async function getRecentMovements(limit = 10) {
    return getTransactions({ limit });
  }

  // --- STOCK OPERATIONS ---
  async function doStockIn(data, user) {
    try {
      const result = await apiRequest('/api/stock-in', {
        method: 'POST',
        body: JSON.stringify({ ...data, username: user })
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      // Don't fallback to localStorage for validation errors (400)
      if (e.message && (e.message.includes('Duplicate reference') || e.message.includes('not found') || e.message.includes('not active') || e.message.includes('Quantity must') || e.message.includes('Reference is required'))) {
        return { success: false, message: e.message };
      }
      const localResult = doStockInLocal({ ...data, username: user });
      if (localResult.success) {
        addToOfflineQueue({ type: 'stock-in', endpoint: '/api/stock-in', method: 'POST', data: { ...data, username: user } });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  async function doStockOut(data, user) {
    try {
      const result = await apiRequest('/api/stock-out', {
        method: 'POST',
        body: JSON.stringify({ ...data, username: user })
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      // Don't fallback to localStorage for validation errors (400) - server is authoritative
      if (e.message && (e.message.includes('Insufficient stock') || e.message.includes('Duplicate reference') || e.message.includes('not found') || e.message.includes('not active'))) {
        return { success: false, message: e.message };
      }
      const localResult = doStockOutLocal({ ...data, username: user });
      if (localResult.success) {
        addToOfflineQueue({ type: 'stock-out', endpoint: '/api/stock-out', method: 'POST', data: { ...data, username: user } });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  async function doAdjustment(data, user) {
    try {
      const result = await apiRequest('/api/adjustment', {
        method: 'POST',
        body: JSON.stringify({ ...data, username: user })
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      const localResult = doAdjustmentLocal({ ...data, username: user });
      if (localResult.success) {
        addToOfflineQueue({ type: 'adjustment', endpoint: '/api/adjustment', method: 'POST', data: { ...data, username: user } });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  async function reconcilePhysicalCount(data, user) {
    try {
      const result = await apiRequest('/api/adjustment', {
        method: 'POST',
        body: JSON.stringify({ ...data, isPhysicalCount: true, username: user })
      });
      if (result.savedAt) showToast(`Saved to Excel at ${formatDateTime(result.savedAt)}`, 'success');
      return result;
    } catch (e) {
      // Don't fallback to localStorage for validation errors (400)
      if (e.message && (e.message.includes('No variance') || e.message.includes('Duplicate reference') || e.message.includes('not found') || e.message.includes('not active') || e.message.includes('Physical quantity') || e.message.includes('countDate'))) {
        return { success: false, message: e.message };
      }
      const localResult = reconcilePhysicalCountLocal({ ...data, username: user });
      if (localResult.success) {
        addToOfflineQueue({ type: 'physical-count', endpoint: '/api/adjustment', method: 'POST', data: { ...data, isPhysicalCount: true, username: user } });
        showToast('Saved locally (offline) - will sync when online', 'info');
      }
      return localResult;
    }
  }

  // --- BALANCE & REPORTS ---
  async function getStockBalances() {
    try {
      const result = await apiRequest('/api/balance');
      return result.data || [];
    } catch (e) {
      return getAllStockBalancesLocal();
    }
  }

  async function getDashboardData() {
    try {
      const result = await apiRequest('/api/dashboard');
      return result.data;
    } catch (e) {
      return getDashboardDataLocal();
    }
  }

  async function getItemBalanceReport() {
    try {
      const result = await apiRequest('/api/reports/balance');
      return result.data || [];
    } catch (e) {
      return getItemBalanceReportLocal();
    }
  }

  async function getStockMovementReport(filters = {}) {
    try {
      const params = new URLSearchParams();
      Object.entries(filters).forEach(([k, v]) => { if (v !== undefined) params.append(k, v); });
      const result = await apiRequest(`/api/reports/movement?${params.toString()}`);
      return result.data || [];
    } catch (e) {
      return getStockMovementReportLocal(filters);
    }
  }

  async function getReorderReport() {
    try {
      const result = await apiRequest('/api/reports/reorder');
      return result.data || [];
    } catch (e) {
      return getReorderReportLocal();
    }
  }

  async function getVarianceReport() {
    try {
      const result = await apiRequest('/api/reports/variance');
      return result.data || [];
    } catch (e) {
      return getVarianceReportLocal();
    }
  }

  // --- SETTINGS ---
  async function getSettings() {
    try {
      const result = await apiRequest('/api/settings');
      return result.data;
    } catch (e) {
      return getSettingsLocal();
    }
  }

  async function saveSettings(settings) {
    try {
      const result = await apiRequest('/api/settings', {
        method: 'PUT',
        body: JSON.stringify(settings)
      });
      return result;
    } catch (e) {
      return saveSettingsLocal(settings);
    }
  }

  // --- BACKUP ---
  async function downloadBackup() {
    try {
      const result = await apiRequest('/api/backup');
      return result;
    } catch (e) {
      return downloadBackupLocal();
    }
  }

  async function importBackup(backup) {
    try {
      const result = await apiRequest('/api/restore', {
        method: 'POST',
        body: JSON.stringify(backup)
      });
      return result;
    } catch (e) {
      return importBackupLocal(backup);
    }
  }

  async function downloadExcel() {
    try {
      const response = await fetch('/api/excel/download');
      if (!response.ok) throw new Error('Download failed');
      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `GonzalesInventory-${formatDate(new Date())}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
      return { success: true };
    } catch (e) {
      return { success: false, message: e.message };
    }
  }

  // --- ACTIVITY LOG ---
  async function getActivityLog(filters = {}) {
    try {
      const params = new URLSearchParams();
      Object.entries(filters).forEach(([k, v]) => { if (v !== undefined) params.append(k, v); });
      const result = await apiRequest(`/api/activity?${params.toString()}`);
      return result.data || [];
    } catch (e) {
      return getActivityLogLocal();
    }
  }

  async function logActivity(action, details) {
    try {
      await apiRequest('/api/activity', {
        method: 'POST',
        body: JSON.stringify({ action, details })
      });
    } catch (e) {
      logActivityLocal(action, details);
    }
  }

  // ============================================================
  // OFFLINE QUEUE
  // ============================================================

  function addToOfflineQueue(op) {
    const queue = getOfflineQueue();
    const clientId = op.clientId || generateId('OFF');
    const fullOp = { ...op, clientId, timestamp: new Date().toISOString() };
    // Deduplicate by clientId
    const existingIdx = queue.findIndex(q => q.clientId === clientId);
    if (existingIdx >= 0) queue[existingIdx] = fullOp;
    else queue.push(fullOp);
    localStorage.setItem(STORAGE_KEYS.offlineQueue, JSON.stringify(queue));
  }

  function getOfflineQueue() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEYS.offlineQueue) || '[]');
    } catch {
      return [];
    }
  }

  function getOfflineQueueCount() {
    return getOfflineQueue().length;
  }

  async function syncOfflineQueue() {
    const queue = getOfflineQueue();
    if (queue.length === 0) return { synced: 0, failed: 0 };
    if (offlineMode || useLocalStorage) return { synced: 0, failed: 0, message: 'Still offline' };

    let synced = 0, failed = 0;
    const errors = [];
    const remaining = [];

    for (const op of queue) {
      try {
        let success = false;
        switch (op.type) {
          case 'stock-in': success = (await doStockIn(op.data, op.data.username || 'Staff')).success; break;
          case 'stock-out': success = (await doStockOut(op.data, op.data.username || 'Staff')).success; break;
          case 'adjustment': success = (await doAdjustment(op.data, op.data.username || 'Staff')).success; break;
          case 'physical-count': success = (await reconcilePhysicalCount(op.data, op.data.username || 'Staff')).success; break;
          case 'item-create': success = (await createItem(op.data)).success; break;
          case 'item-update': success = (await updateItemServer(op.data.id, op.data)).success; break;
        }
        if (success) synced++;
        else { failed++; errors.push({ clientId: op.clientId, error: 'Sync failed' }); remaining.push(op); }
      } catch (e) {
        failed++; errors.push({ clientId: op.clientId, error: e.message }); remaining.push(op);
      }
    }
    localStorage.setItem(STORAGE_KEYS.offlineQueue, JSON.stringify(remaining));
    return { synced, failed, errors };
  }

  // ============================================================
  // VALIDATION
  // ============================================================

  function validateRequired(data, fields) {
    for (const field of fields) {
      if (data[field] === undefined || data[field] === null || data[field] === '') {
        return { valid: false, message: `${field} is required` };
      }
    }
    return { valid: true };
  }

  function validatePositiveNumber(value, fieldName) {
    if (!Number.isInteger(Number(value)) || Number(value) <= 0) {
      return { valid: false, message: `${fieldName} must be a positive whole number` };
    }
    return { valid: true, value: Number(value) };
  }

  function validateItemExistsLocal(itemId) {
    const item = findById(STORAGE_KEYS.items, itemId);
    if (!item) return { valid: false, message: 'Item not found' };
    if (item.status !== ITEM_STATUS.ACTIVE) return { valid: false, message: 'Item is not active' };
    return { valid: true, item };
  }

  function validateDuplicateReferenceLocal(reference) {
    if (!reference || !reference.trim()) return { valid: true };
    const txns = getAll(STORAGE_KEYS.transactions);
    if (txns.find(t => t.reference === reference)) return { valid: false, message: 'Duplicate reference number' };
    return { valid: true };
  }

  function validateOverIssueLocal(itemId, quantity) {
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === itemId);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    const item = findById(STORAGE_KEYS.items, itemId);
    const openingQty = Number(item?.openingQty) || 0;
    const onHand = openingQty + totalIn - totalOut + totalAdjust;
    if (quantity > onHand) return { valid: false, message: `Insufficient stock. Available: ${onHand}, Requested: ${quantity}` };
    return { valid: true, onHand };
  }

  function getTotalMovementLocal(itemId) {
    const txns = getAll(STORAGE_KEYS.transactions).filter(t => t.itemId === itemId);
    let totalIn = 0, totalOut = 0, totalAdjust = 0;
    for (const t of txns) {
      if (t.type === 'IN') totalIn += Number(t.quantity) || 0;
      else if (t.type === 'OUT') totalOut += Number(t.quantity) || 0;
      else if (t.type === 'ADJUST') totalAdjust += Number(t.quantity) || 0;
    }
    return { totalIn, totalOut, totalAdjust };
  }

  // ============================================================
  // PASSWORD / CRYPTO (kept for compatibility)
  // ============================================================

  async function hashPassword(password, salt) {
    const encoder = new TextEncoder();
    const data = encoder.encode(salt + password);
    const hashBuffer = await crypto.subtle.digest('SHA-256', data);
    return Array.from(new Uint8Array(hashBuffer)).map(b => b.toString(16).padStart(2, '0')).join('');
  }

  function generateSalt() {
    const array = new Uint8Array(16);
    crypto.getRandomValues(array);
    return Array.from(array).map(b => b.toString(16).padStart(2, '0')).join('');
  }

  async function verifyPassword(password, salt, hash) {
    const computed = await hashPassword(password, salt);
    return computed === hash;
  }

  function initializeSeedData() {
    const items = getAll(STORAGE_KEYS.items);
    if (items.length > 0) return;

    const now = new Date();
    const seedItems = [
      { id: generateId('ITM'), itemCode: '5GAL-PUR', description: '5-Gallon Purified Water (Filled)', category: 'Gallons', unit: 'gal', openingQty: 100, reorderLevel: 20, status: ITEM_STATUS.ACTIVE, createdAt: new Date(now.getTime() - 86400000 * 5).toISOString() },
      { id: generateId('ITM'), itemCode: '5GAL-EMP', description: '5-Gallon Empty Container (Returned)', category: 'Containers', unit: 'pcs', openingQty: 50, reorderLevel: 10, status: ITEM_STATUS.ACTIVE, createdAt: new Date(now.getTime() - 86400000 * 4).toISOString() },
      { id: generateId('ITM'), itemCode: 'CAP-5GAL', description: '5-Gallon Cap', category: 'Accessories', unit: 'pcs', openingQty: 200, reorderLevel: 50, status: ITEM_STATUS.ACTIVE, createdAt: new Date(now.getTime() - 86400000 * 3).toISOString() },
      { id: generateId('ITM'), itemCode: 'SEAL-5GAL', description: '5-Gallon Seal', category: 'Accessories', unit: 'pcs', openingQty: 200, reorderLevel: 50, status: ITEM_STATUS.ACTIVE, createdAt: new Date(now.getTime() - 86400000 * 2).toISOString() }
    ];
    saveAll(STORAGE_KEYS.items, seedItems);

    const seedTxns = [
      { id: generateId('TXN'), timestamp: new Date(now.getTime() - 86400000 * 3).toISOString(), itemId: seedItems[0].id, itemCode: seedItems[0].itemCode, type: 'IN', movementType: 'Delivery', quantity: 50, reference: 'IN-001', remarks: 'Delivery from supplier', userId: 'USR-DIRECT', username: 'Staff' },
      { id: generateId('TXN'), timestamp: new Date(now.getTime() - 86400000 * 2).toISOString(), itemId: seedItems[0].id, itemCode: seedItems[0].itemCode, type: 'OUT', movementType: 'Sold', quantity: 20, reference: 'OUT-001', remarks: 'Walk-in customer', userId: 'USR-DIRECT', username: 'Staff' },
      { id: generateId('TXN'), timestamp: new Date(now.getTime() - 86400000 * 1).toISOString(), itemId: seedItems[1].id, itemCode: seedItems[1].itemCode, type: 'IN', movementType: 'Delivery', quantity: 50, reference: 'IN-002', remarks: 'Delivery of empty containers', userId: 'USR-DIRECT', username: 'Staff' }
    ];
    saveAll(STORAGE_KEYS.transactions, seedTxns);
    saveSettingsLocal(DEFAULT_SETTINGS);
    saveAll(STORAGE_KEYS.activityLog, []);
  }

  // ============================================================
  // THEME & UI
  // ============================================================

  function initTheme() {
    const saved = localStorage.getItem('gwi_theme') || 'light';
    document.documentElement.setAttribute('data-theme', saved);
  }

  function toggleTheme() {
    const current = document.documentElement.getAttribute('data-theme') || 'light';
    const next = current === 'light' ? 'dark' : 'light';
    document.documentElement.setAttribute('data-theme', next);
    localStorage.setItem('gwi_theme', next);
  }

  function showToast(message, type = 'info', duration = 4000) {
    const container = document.getElementById('toast-container');
    if (!container) return;
    const icons = { success: '✓', error: '✕', warning: '⚠', info: 'ℹ' };
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.innerHTML = `<span class="icon">${icons[type]}</span><span class="message">${escapeHtml(message)}</span><button class="close" aria-label="Dismiss">&times;</button>`;
    toast.querySelector('.close').addEventListener('click', () => toast.remove());
    container.appendChild(toast);
    setTimeout(() => { if (toast.parentNode) toast.remove(); }, duration);
  }

  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  function getRoleLabel(role) {
    const labels = { admin: 'Admin', staff: 'Staff', viewer: 'Viewer' };
    return labels[role] || role;
  }

  // ============================================================
  // PUBLIC API
  // ============================================================

  return {
    // Constants
    STORAGE_KEYS, ROLES, ROLE_HIERARCHY, MOVEMENT_TYPES, TRANSACTION_TYPES, ITEM_STATUS, CATEGORIES, UNITS, DEFAULT_SETTINGS,

    // Utils
    generateId, formatDate, formatDateTime, formatNumber, debounce, deepClone,

    // Server-first methods
    getItems, getItemById, getItemByCode, createItem, updateItemServer, deactivateItemServer,
    getTransactions, getRecentMovements,
    doStockIn, doStockOut, doAdjustment, reconcilePhysicalCount,
    getStockBalances, getDashboardData,
    getItemBalanceReport, getStockMovementReport, getReorderReport, getVarianceReport,
    getSettings, saveSettings,
    downloadBackup, importBackup,
    downloadExcel, syncOfflineQueue, getOfflineQueueCount, getOfflineQueue,
    getActivityLog, logActivity,
    calculateStockBalance: getStockBalances, // alias for compatibility

    // LocalStorage fallback methods
    getAllLocal: getAll, findByIdLocal: findById, findByFieldLocal: findByField, filterBy,
    createItemLocal, updateItemLocal, deactivateItemLocal,
    getTransactionsLocal, doStockInLocal, doStockOutLocal, doAdjustmentLocal, reconcilePhysicalCountLocal,
    getAllStockBalancesLocal, getDashboardDataLocal,
    getItemBalanceReportLocal, getStockMovementReportLocal, getReorderReportLocal, getVarianceReportLocal,
    getRecentMovementsLocal, getAllUsersLocal, createUserLocal, updateUserLocal, resetUserPasswordLocal,
    getSettingsLocal, saveSettingsLocal, downloadBackupLocal, importBackupLocal,
    getActivityLogLocal, logActivityLocal,

    // Shared
    validateRequired, validatePositiveNumber, validateItemExistsLocal,
    validateDuplicateReferenceLocal, validateOverIssueLocal,
    calculateOnHandLocal, calculateStockBalanceLocal, getTotalMovementLocal,
    getAllStockBalancesLocal, recordTransactionLocal,
    hashPassword, generateSalt, verifyPassword, initializeSeedData,
    initTheme, toggleTheme, showToast, escapeHtml, getRoleLabel,

    // State
    get offlineMode() { return offlineMode; },
    set offlineMode(val) { offlineMode = val; }
  };
})();

// Initialize
document.addEventListener('DOMContentLoaded', () => {
  API.initTheme();
  API.initializeSeedData();
});

// Export for Node.js
if (typeof module !== 'undefined' && module.exports) {
  module.exports = API;
}