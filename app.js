/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * app.js - Storage, Authentication, Utilities
 * Works with localStorage only (no Firebase required)
 * No login page - direct access mode
 */

const App = (function() {
  'use strict';

  // ============================================================
  // CONSTANTS & CONFIGURATION
  // ============================================================
  const STORAGE_KEYS = {
    USERS: 'gwi_users',
    ITEMS: 'gwi_items',
    TRANSACTIONS: 'gwi_transactions',
    ACTIVITY_LOG: 'gwi_activity_log',
    SETTINGS: 'gwi_settings',
    SESSION: 'gwi_session'
  };

  const ROLES = {
    ADMIN: 'admin',
    STAFF: 'staff',
    VIEWER: 'viewer'
  };

  const ROLE_HIERARCHY = {
    [ROLES.ADMIN]: 3,
    [ROLES.STAFF]: 2,
    [ROLES.VIEWER]: 1
  };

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

  const CATEGORIES = [
    'Gallons', 'Containers', 'Accessories', 'Supplies', 'Others'
  ];

  const UNITS = [
    'pcs', 'gal', 'L', 'box', 'pack', 'set'
  ];

  // Default settings (no currency)
  const DEFAULT_SETTINGS = {
    businessName: 'Gonzales Drinking Water - Arpili Branch',
    businessAddress: 'Balamban, Cebu',
    businessPhone: '',
    autoBackupEnabled: true,
    lowStockAlertEnabled: true,
    sessionTimeoutMinutes: 30
  };

  // ============================================================
  // UTILITY FUNCTIONS
  // ============================================================

  function generateId(prefix = 'ID') {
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
    return d.toLocaleString('en-PH', {
      year: 'numeric', month: 'short', day: 'numeric',
      hour: '2-digit', minute: '2-digit', second: '2-digit',
      hour12: false
    });
  }

  function formatNumber(value) {
    const num = Number(value) || 0;
    return num.toLocaleString('en-US');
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
  // STORAGE LAYER (localStorage)
  // ============================================================

  function getStorage(key) {
    try {
      const data = localStorage.getItem(key);
      return data ? JSON.parse(data) : null;
    } catch (e) {
      console.error('Storage read error:', e);
      return null;
    }
  }

  function setStorage(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch (e) {
      console.error('Storage write error:', e);
      return false;
    }
  }

  function getAll(key) {
    return getStorage(key) || [];
  }

  function saveAll(key, array) {
    return setStorage(key, array);
  }

  function findById(key, id) {
    const items = getAll(key);
    return items.find(item => item.id === id) || null;
  }

  function findByField(key, field, value) {
    const items = getAll(key);
    return items.find(item => item[field] === value) || null;
  }

  function filterBy(key, predicate) {
    const items = getAll(key);
    return items.filter(predicate);
  }

  function addItem(key, item) {
    const items = getAll(key);
    items.push(item);
    return saveAll(key, items);
  }

  function updateItem(key, id, updates) {
    const items = getAll(key);
    const index = items.findIndex(item => item.id === id);
    if (index === -1) return false;
    items[index] = { ...items[index], ...updates };
    return saveAll(key, items);
  }

  function deleteItem(key, id) {
    const items = getAll(key).filter(item => item.id !== id);
    return saveAll(key, items);
  }

  // ============================================================
  // CRYPTO / PASSWORD HASHING (kept for user management)
  // ============================================================

  async function hashPassword(password, salt) {
    const encoder = new TextEncoder();
    const data = encoder.encode(salt + password);
    const hashBuffer = await crypto.subtle.digest('SHA-256', data);
    const hashArray = Array.from(new Uint8Array(hashBuffer));
    return hashArray.map(b => b.toString(16).padStart(2, '0')).join('');
  }

  function generateSalt(length = 16) {
    const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
    let result = '';
    const randomValues = new Uint8Array(length);
    crypto.getRandomValues(randomValues);
    for (let i = 0; i < length; i++) {
      result += chars[randomValues[i] % chars.length];
    }
    return result;
  }

  async function verifyPassword(password, salt, storedHash) {
    const computedHash = await hashPassword(password, salt);
    return computedHash === storedHash;
  }

  // Fallback for environments without crypto.subtle (very old browsers)
  function simpleHash(str) {
    let hash = 0;
    for (let i = 0; i < str.length; i++) {
      const char = str.charCodeAt(i);
      hash = ((hash << 5) - hash) + char;
      hash = hash & hash;
    }
    return Math.abs(hash).toString(16);
  }

  // ============================================================
  // USER MANAGEMENT (for admin users section)
  // ============================================================

  // Default user for no-login mode (full admin access)
  const DEFAULT_USER = {
    id: 'USR-DIRECT',
    username: 'Admin',
    role: 'admin'
  };

  function getCurrentUser() {
    return DEFAULT_USER;
  }

  function isAuthenticated() {
    return true; // Always authenticated in direct access mode
  }

  function hasRole(requiredRole) {
    return ROLE_HIERARCHY[DEFAULT_USER.role] >= ROLE_HIERARCHY[requiredRole];
  }

  function getRoleLabel(role) {
    const labels = { admin: 'Admin', staff: 'Staff', viewer: 'Viewer' };
    return labels[role] || role;
  }

  // Login/logout not used in direct access mode, but kept for user management
  async function login(username, password) {
    const users = getAll(STORAGE_KEYS.USERS);
    const user = users.find(u => u.username.toLowerCase() === username.toLowerCase());

    if (!user) {
      await logActivity('LOGIN_FAILED', `Failed login attempt for username: ${username}`);
      return { success: false, message: 'Invalid username or password' };
    }

    if (user.status === 'Locked') {
      return { success: false, message: 'Account is locked. Contact administrator.' };
    }

    if (user.status !== 'Active') {
      return { success: false, message: 'Account is inactive.' };
    }

    const isValid = await verifyPassword(password, user.salt, user.passwordHash);

    if (!isValid) {
      user.failedAttempts = (user.failedAttempts || 0) + 1;
      if (user.failedAttempts >= 3) {
        user.status = 'Locked';
        await logActivity('ACCOUNT_LOCKED', `Account locked after 3 failed attempts: ${username}`);
      }
      saveAll(STORAGE_KEYS.USERS, users);
      await logActivity('LOGIN_FAILED', `Failed login attempt for: ${username}`);
      return { success: false, message: 'Invalid username or password' };
    }

    // Success - reset failed attempts
    user.failedAttempts = 0;
    user.lastLogin = new Date().toISOString();
    saveAll(STORAGE_KEYS.USERS, users);

    // Create session
    const session = {
      userId: user.id,
      username: user.username,
      role: user.role,
      loginTime: new Date().toISOString(),
      forcePasswordChange: user.forcePasswordChange || false
    };
    setStorage(STORAGE_KEYS.SESSION, session);

    await logActivity('LOGIN', `User logged in: ${username}`, user.id);
    return { success: true, user: session };
  }

  function logout() {
    const session = getStorage(STORAGE_KEYS.SESSION);
    if (session) {
      logActivity('LOGOUT', `User logged out: ${session.username}`, session.userId);
    }
    localStorage.removeItem(STORAGE_KEYS.SESSION);
  }

  async function changePassword(userId, currentPassword, newPassword) {
    const user = findById(STORAGE_KEYS.USERS, userId);
    if (!user) return { success: false, message: 'User not found' };

    const isValid = await verifyPassword(currentPassword, user.salt, user.passwordHash);
    if (!isValid) return { success: false, message: 'Current password is incorrect' };

    if (newPassword.length < 6) {
      return { success: false, message: 'Password must be at least 6 characters' };
    }

    const newSalt = generateSalt();
    const newHash = await hashPassword(newPassword, newSalt);

    updateItem(STORAGE_KEYS.USERS, userId, {
      passwordHash: newHash,
      salt: newSalt,
      forcePasswordChange: false
    });

    await logActivity('PASSWORD_CHANGED', 'Password changed by user', userId);
    return { success: true };
  }

  async function adminResetPassword(targetUserId, newPassword, adminId) {
    if (newPassword.length < 6) {
      return { success: false, message: 'Password must be at least 6 characters' };
    }

    const newSalt = generateSalt();
    const newHash = await hashPassword(newPassword, newSalt);

    updateItem(STORAGE_KEYS.USERS, targetUserId, {
      passwordHash: newHash,
      salt: newSalt,
      forcePasswordChange: false,
      status: 'Active',
      failedAttempts: 0
    });

    await logActivity('PASSWORD_RESET', 'Password reset by admin', targetUserId);
    return { success: true };
  }

  async function unlockUser(targetUserId, adminId) {
    updateItem(STORAGE_KEYS.USERS, targetUserId, {
      status: 'Active',
      failedAttempts: 0
    });
    await logActivity('ACCOUNT_UNLOCKED', 'Account unlocked by admin', targetUserId);
    return { success: true };
  }

  // ============================================================
  // ACTIVITY LOG
  // ============================================================

  async function logActivity(action, details, userId = null) {
    const session = getStorage(STORAGE_KEYS.SESSION);
    const log = {
      id: generateId('LOG'),
      timestamp: new Date().toISOString(),
      userId: userId || (session?.userId || 'system'),
      username: session?.username || 'system',
      action,
      details
    };
    const logs = getAll(STORAGE_KEYS.ACTIVITY_LOG);
    logs.unshift(log);
    // Keep only last 5000 entries
    if (logs.length > 5000) logs.length = 5000;
    saveAll(STORAGE_KEYS.ACTIVITY_LOG, logs);
  }

  // ============================================================
  // SETTINGS
  // ============================================================

  function getSettings() {
    const stored = getStorage(STORAGE_KEYS.SETTINGS);
    return { ...DEFAULT_SETTINGS, ...stored };
  }

  function saveSettings(settings) {
    setStorage(STORAGE_KEYS.SETTINGS, settings);
  }

  // ============================================================
  // BACKUP / RESTORE
  // ============================================================

  function exportBackup() {
    const backup = {
      version: '1.0',
      exportDate: new Date().toISOString(),
      users: getAll(STORAGE_KEYS.USERS),
      items: getAll(STORAGE_KEYS.ITEMS),
      transactions: getAll(STORAGE_KEYS.TRANSACTIONS),
      activityLog: getAll(STORAGE_KEYS.ACTIVITY_LOG),
      settings: getSettings()
    };
    return backup;
  }

  function importBackup(backup) {
    if (!backup || !backup.version) return { success: false, message: 'Invalid backup format' };

    // Validate structure
    const requiredKeys = ['users', 'items', 'transactions', 'activityLog', 'settings'];
    for (const key of requiredKeys) {
      if (!Array.isArray(backup[key]) && key !== 'settings') {
        return { success: false, message: `Missing or invalid ${key} in backup` };
      }
    }

    // Import data - ignore price/cost fields from older backups
    saveAll(STORAGE_KEYS.USERS, backup.users);
    // Clean items: remove unitPrice, unitCost if present
    const cleanedItems = (backup.items || []).map(item => {
      const { unitPrice, unitCost, ...clean } = item;
      return clean;
    });
    saveAll(STORAGE_KEYS.ITEMS, cleanedItems);
    // Clean transactions: remove unitCost if present
    const cleanedTransactions = (backup.transactions || []).map(txn => {
      const { unitCost, ...clean } = txn;
      return clean;
    });
    saveAll(STORAGE_KEYS.TRANSACTIONS, cleanedTransactions);
    saveAll(STORAGE_KEYS.ACTIVITY_LOG, backup.activityLog);
    saveSettings(backup.settings);

    logActivity('BACKUP_RESTORED', `Backup restored from ${backup.exportDate}`);
    return { success: true };
  }

  function downloadBackup() {
    const backup = exportBackup();
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `gwi-backup-${formatDate(new Date())}.json`;
    a.click();
    URL.revokeObjectURL(url);
  }

  function exportCSV(data, filename) {
    if (!data || !data.length) return;
    const headers = Object.keys(data[0]);
    const rows = data.map(obj => headers.map(h => {
      const val = obj[h];
      if (val === null || val === undefined) return '';
      if (typeof val === 'object') return JSON.stringify(val);
      return String(val).includes(',') ? `"${String(val).replace(/"/g, '""')}"` : val;
    }).join(','));
    const csv = [headers.join(','), ...rows].join('\n');
    const blob = new Blob([csv], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  }

  // ============================================================
  // SEED DATA
  // ============================================================

  function initializeSeedData() {
    // Check if already initialized
    if (getAll(STORAGE_KEYS.USERS).length > 0) return;

    const salt = generateSalt();
    // Default password: admin123
    hashPassword('admin123', salt).then(hash => {
      const adminUser = {
        id: generateId('USR'),
        username: 'admin',
        passwordHash: hash,
        salt: salt,
        role: ROLES.ADMIN,
        status: 'Active',
        failedAttempts: 0,
        forcePasswordChange: false, // No forced change in direct access mode
        createdAt: new Date().toISOString(),
        lastLogin: null
      };
      saveAll(STORAGE_KEYS.USERS, [adminUser]);

      // Sample items (no price/cost)
      const items = [
        {
          id: generateId('ITM'),
          itemCode: '5GAL-PUR',
          description: '5-Gallon Purified Water (Filled)',
          category: 'Gallons',
          unit: 'gal',
          openingQty: 100,
          reorderLevel: 20,
          status: ITEM_STATUS.ACTIVE,
          createdAt: new Date().toISOString()
        },
        {
          id: generateId('ITM'),
          itemCode: '5GAL-EMP',
          description: '5-Gallon Empty Container (Returned)',
          category: 'Containers',
          unit: 'pcs',
          openingQty: 50,
          reorderLevel: 10,
          status: ITEM_STATUS.ACTIVE,
          createdAt: new Date().toISOString()
        },
        {
          id: generateId('ITM'),
          itemCode: 'CAP-5GAL',
          description: '5-Gallon Cap',
          category: 'Accessories',
          unit: 'pcs',
          openingQty: 200,
          reorderLevel: 50,
          status: ITEM_STATUS.ACTIVE,
          createdAt: new Date().toISOString()
        },
        {
          id: generateId('ITM'),
          itemCode: 'SEAL-5GAL',
          description: '5-Gallon Seal',
          category: 'Accessories',
          unit: 'pcs',
          openingQty: 200,
          reorderLevel: 50,
          status: ITEM_STATUS.ACTIVE,
          createdAt: new Date().toISOString()
        }
      ];
      saveAll(STORAGE_KEYS.ITEMS, items);

      // Sample transactions (no unitCost)
      const now = new Date();
      const transactions = [
        {
          id: generateId('TXN'),
          timestamp: new Date(now.getTime() - 86400000 * 5).toISOString(),
          itemId: items[0].id,
          itemCode: items[0].itemCode,
          type: TRANSACTION_TYPES.IN,
          movementType: MOVEMENT_TYPES.OPENING,
          quantity: 100,
          reference: 'OPENING-001',
          remarks: 'Opening balance',
          userId: adminUser.id,
          username: adminUser.username
        },
        {
          id: generateId('TXN'),
          timestamp: new Date(now.getTime() - 86400000 * 3).toISOString(),
          itemId: items[0].id,
          itemCode: items[0].itemCode,
          type: TRANSACTION_TYPES.IN,
          movementType: MOVEMENT_TYPES.OPENING,
          quantity: 50,
          reference: 'IN-001',
          remarks: 'Delivery from supplier',
          userId: adminUser.id,
          username: adminUser.username
        },
        {
          id: generateId('TXN'),
          timestamp: new Date(now.getTime() - 86400000 * 2).toISOString(),
          itemId: items[0].id,
          itemCode: items[0].itemCode,
          type: TRANSACTION_TYPES.OUT,
          movementType: MOVEMENT_TYPES.SOLD,
          quantity: 20,
          reference: 'OUT-001',
          remarks: 'Walk-in customer',
          userId: adminUser.id,
          username: adminUser.username
        },
        {
          id: generateId('TXN'),
          timestamp: new Date(now.getTime() - 86400000 * 1).toISOString(),
          itemId: items[1].id,
          itemCode: items[1].itemCode,
          type: TRANSACTION_TYPES.IN,
          movementType: MOVEMENT_TYPES.OPENING,
          quantity: 50,
          reference: 'OPENING-002',
          remarks: 'Opening balance - returned containers',
          userId: adminUser.id,
          username: adminUser.username
        }
      ];
      saveAll(STORAGE_KEYS.TRANSACTIONS, transactions);

      // Settings
      saveSettings(DEFAULT_SETTINGS);

      // Activity log
      saveAll(STORAGE_KEYS.ACTIVITY_LOG, []);
    });
  }

  // ============================================================
  // THEME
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

  // ============================================================
  // TOAST NOTIFICATIONS
  // ============================================================

  function showToast(message, type = 'info', duration = 4000) {
    const container = document.getElementById('toast-container');
    if (!container) return;

    const icons = {
      success: '✓',
      error: '✕',
      warning: '⚠',
      info: 'ℹ'
    };

    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.innerHTML = `
      <span class="icon">${icons[type]}</span>
      <span class="message">${escapeHtml(message)}</span>
      <button class="close" aria-label="Dismiss">&times;</button>
    `;

    toast.querySelector('.close').addEventListener('click', () => toast.remove());
    container.appendChild(toast);

    setTimeout(() => {
      if (toast.parentNode) toast.remove();
    }, duration);
  }

  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  // ============================================================
  // PUBLIC API
  // ============================================================

  return {
    // Constants
    STORAGE_KEYS,
    ROLES,
    ROLE_HIERARCHY,
    MOVEMENT_TYPES,
    TRANSACTION_TYPES,
    ITEM_STATUS,
    CATEGORIES,
    UNITS,
    DEFAULT_SETTINGS,

    // Utils
    generateId,
    formatDate,
    formatDateTime,
    formatNumber,
    debounce,
    deepClone,

    // Storage
    getStorage,
    setStorage,
    getAll,
    saveAll,
    findById,
    findByField,
    filterBy,
    addItem,
    updateItem,
    deleteItem,

    // Crypto
    hashPassword,
    generateSalt,
    verifyPassword,

    // Auth (for user management)
    getCurrentUser,
    isAuthenticated,
    hasRole,
    getRoleLabel,
    login,
    logout,
    changePassword,
    adminResetPassword,
    unlockUser,

    // Activity
    logActivity,

    // Settings
    getSettings,
    saveSettings,

    // Backup
    exportBackup,
    importBackup,
    downloadBackup,
    exportCSV,

    // Seed
    initializeSeedData,

    // Theme
    initTheme,
    toggleTheme,

    // UI
    showToast,
    escapeHtml
  };
})();

// Initialize on load
document.addEventListener('DOMContentLoaded', () => {
  App.initTheme();
  App.initializeSeedData();
});

// Export for Node.js testing
if (typeof module !== 'undefined' && module.exports) {
  module.exports = App;
}