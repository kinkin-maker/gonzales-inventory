/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * storage-online.js - IndexedDB storage layer for online mode
 * Provides the same API as app.js localStorage but using IndexedDB
 */

const OnlineStorage = (function() {
  'use strict';

  const DB_NAME = 'GonzalesInventoryDB';
  const DB_VERSION = 1;
  const STORES = [
    'users', 'items', 'transactions', 'activityLog', 'settings', 'session'
  ];

  let db = null;
  let initPromise = null;

  // Initialize IndexedDB
  function init() {
    if (initPromise) return initPromise;

    initPromise = new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, DB_VERSION);

      request.onerror = () => reject(request.error);
      request.onsuccess = () => {
        db = request.result;
        resolve(db);
      };

      request.onupgradeneeded = (event) => {
        const database = event.target.result;

        // Create object stores
        if (!database.objectStoreNames.contains('users')) {
          const userStore = database.createObjectStore('users', { keyPath: 'id' });
          userStore.createIndex('username', 'username', { unique: true });
        }
        if (!database.objectStoreNames.contains('items')) {
          const itemStore = database.createObjectStore('items', { keyPath: 'id' });
          itemStore.createIndex('itemCode', 'itemCode', { unique: true });
          itemStore.createIndex('status', 'status', { unique: false });
        }
        if (!database.objectStoreNames.contains('transactions')) {
          const txnStore = database.createObjectStore('transactions', { keyPath: 'id' });
          txnStore.createIndex('itemId', 'itemId', { unique: false });
          txnStore.createIndex('timestamp', 'timestamp', { unique: false });
          txnStore.createIndex('reference', 'reference', { unique: false });
        }
        if (!database.objectStoreNames.contains('activityLog')) {
          const logStore = database.createObjectStore('activityLog', { keyPath: 'id' });
          logStore.createIndex('timestamp', 'timestamp', { unique: false });
        }
        if (!database.objectStoreNames.contains('settings')) {
          database.createObjectStore('settings', { keyPath: 'key' });
        }
        if (!database.objectStoreNames.contains('session')) {
          database.createObjectStore('session', { keyPath: 'key' });
        }
      };
    });

    return initPromise;
  }

  // Ensure DB is initialized
  async function ensureDb() {
    if (!db) await init();
    return db;
  }

  // Generic storage operations
  async function getAll(storeName) {
    const database = await ensureDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readonly');
      const store = tx.objectStore(storeName);
      const request = store.getAll();
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }

  async function saveAll(storeName, array) {
    const database = await ensureDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      const store = tx.objectStore(storeName);
      // Clear and re-add all
      const clearRequest = store.clear();
      clearRequest.onsuccess = () => {
        for (const item of array) {
          store.put(item);
        }
      };
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => reject(tx.error);
    });
  }

  async function getById(storeName, id) {
    const database = await ensureDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readonly');
      const store = tx.objectStore(storeName);
      const request = store.get(id);
      request.onsuccess = () => resolve(request.result || null);
      request.onerror = () => reject(request.error);
    });
  }

  async function findByField(storeName, field, value) {
    const items = await getAll(storeName);
    return items.find(item => item[field] === value) || null;
  }

  async function filterBy(storeName, predicate) {
    const items = await getAll(storeName);
    return items.filter(predicate);
  }

  async function addItem(storeName, item) {
    const database = await ensureDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      const store = tx.objectStore(storeName);
      const request = store.put(item);
      request.onsuccess = () => resolve(true);
      request.onerror = () => reject(request.error);
    });
  }

  async function updateItem(storeName, id, updates) {
    const item = await getById(storeName, id);
    if (!item) return false;
    const updated = { ...item, ...updates };
    await addItem(storeName, updated);
    return true;
  }

  async function deleteItem(storeName, id) {
    const database = await ensureDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      const store = tx.objectStore(storeName);
      const request = store.delete(id);
      request.onsuccess = () => resolve(true);
      request.onerror = () => reject(request.error);
    });
  }

  // Export for use
  const STORAGE_KEYS = {
    USERS: 'users',
    ITEMS: 'items',
    TRANSACTIONS: 'transactions',
    ACTIVITY_LOG: 'activityLog',
    SETTINGS: 'settings',
    SESSION: 'session'
  };

  // Initialize on load
  init();

  // Public API
  return {
    STORAGE_KEYS,
    init,
    getAll,
    saveAll,
    findById,
    findByField: async (storeName, field, value) => {
      const items = await getAll(storeName);
      return items.find(item => item[field] === value) || null;
    },
    filterBy: async (storeName, predicate) => {
      const items = await getAll(storeName);
      return items.filter(predicate);
    },
    addItem,
    updateItem,
    deleteItem,
    getById,
    init
  };
})();

// Export for Node.js testing
if (typeof module !== 'undefined' && module.exports) {
  module.exports = OnlineStorage;
}

// Expose globally for browser
if (typeof window !== 'undefined') {
  window.OnlineStorage = OnlineStorage;
}