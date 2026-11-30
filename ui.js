/**
 * Gonzales Drinking Water - Inventory Monitoring System
 * ui.js - UI rendering and event handling (Hash-based Navigation)
 * Uses API client (server-first with localStorage fallback)
 */

const UI = (function() {
  'use strict';

  // ============================================================
  // LOCAL UTILITIES (avoid cross-module dependency)
  // ============================================================
  function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    const div = document.createElement('div');
    div.textContent = String(text);
    return div.innerHTML;
  }

  function formatNumber(value) {
    const num = Number(value) || 0;
    return num.toLocaleString('en-US');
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

  // ============================================================
  // CONSTANTS (local copies to avoid cross-module dependency)
  // ============================================================
  const MOVEMENT_TYPES = ['Sold', 'Dispatched', 'Consumed', 'Transferred', 'Adjustment', 'Delivery', 'Opening'];
  const TRANSACTION_TYPES = ['IN', 'OUT', 'ADJUST'];
  const ITEM_STATUS = { ACTIVE: 'Active', INACTIVE: 'Inactive', DISCONTINUED: 'Discontinued' };
  const CATEGORIES = ['Gallons', 'Containers', 'Accessories', 'Supplies', 'Others'];
  const UNITS = ['pcs', 'gal', 'L', 'box', 'pack', 'set'];

  // ============================================================
  // STATE
  // ============================================================
  let currentPage = 'dashboard';
  let currentEditItemId = null;

  // ============================================================
  // DOM ELEMENTS CACHE
  // ============================================================
  const elements = {};

  function cacheElements() {
    elements.sidebar = document.getElementById('sidebar');
    elements.navMenu = document.getElementById('nav-menu');
    elements.sidebarToggle = document.getElementById('sidebar-toggle');
    elements.sidebarClose = document.getElementById('sidebar-close');
    elements.drawerOverlay = document.getElementById('drawer-overlay');
    elements.mainContent = document.getElementById('main-content');
    elements.pageTitle = document.getElementById('page-title');
    elements.pageContent = document.getElementById('view');
    elements.themeToggle = document.getElementById('theme-toggle');
    elements.genericModal = document.getElementById('generic-modal');
    elements.genericModalContent = document.getElementById('generic-modal-content');
    elements.toastContainer = document.getElementById('toast-container');
  }

  // ============================================================
  // NAVIGATION & PAGE RENDERING
  // ============================================================

  const NAV_ITEMS = [
    { id: 'dashboard', label: 'Dashboard', icon: '📊' },
    { id: 'items', label: 'Item Master', icon: '📦' },
    { id: 'stock-in', label: 'Stock In', icon: '📥' },
    { id: 'stock-out', label: 'Stock Out', icon: '📤' },
    { id: 'physical-count', label: 'Physical Count', icon: '📋' },
    { id: 'balance', label: 'Stock Balance', icon: '⚖️' },
    { id: 'transactions', label: 'Transaction Log', icon: '📜' },
    { id: 'reports', label: 'Reports', icon: '📈' },
    { id: 'activity', label: 'Activity Log', icon: '📝' },
    { id: 'settings', label: 'Settings', icon: '⚙️' },
    { id: 'backup', label: 'Backup/Restore', icon: '💾' }
  ];

  function hasRole(requiredRole) { return true; }

  function getRoleLabel(role) {
    const labels = { admin: 'Admin', staff: 'Staff', viewer: 'Viewer' };
    return labels[role] || role;
  }

  function renderNav() {
    elements.navMenu.innerHTML = NAV_ITEMS.map(item => `
      <li>
        <a href="#${item.id}" class="nav-link" data-page="${item.id}" role="menuitem">
          <span class="nav-icon">${item.icon}</span>
          <span class="nav-label">${item.label}</span>
        </a>
      </li>
    `).join('');

    const currentHash = location.hash.slice(1) || 'dashboard';
    elements.navMenu.querySelectorAll('.nav-link').forEach(link => {
      link.classList.toggle('active', link.dataset.page === currentHash);
      link.addEventListener('click', (e) => {
        e.preventDefault();
        location.hash = link.dataset.page;
        closeSidebar();
      });
    });
  }

  async function navigateTo(page) {
    if (!NAV_ITEMS.find(n => n.id === page)) page = 'dashboard';
    currentPage = page;
    const navItem = NAV_ITEMS.find(n => n.id === page);
    elements.pageTitle.textContent = navItem ? navItem.label : page;

    elements.navMenu.querySelectorAll('.nav-link').forEach(link => {
      link.classList.toggle('active', link.dataset.page === page);
    });

    try {
      switch (page) {
        case 'dashboard': await renderDashboard(); break;
        case 'items': await renderItemMaster(); break;
        case 'stock-in': await renderStockIn(); break;
        case 'stock-out': await renderStockOut(); break;
        case 'physical-count': await renderPhysicalCount(); break;
        case 'balance': await renderStockBalance(); break;
        case 'transactions': await renderTransactionLog(); break;
        case 'reports': await renderReports(); break;
        case 'activity': await renderActivityLog(); break;
        case 'settings': await renderSettings(); break;
        case 'backup': await renderBackup(); break;
        default: elements.pageContent.innerHTML = '<p>Page not found</p>';
      }
    } catch (e) {
      console.error('Navigation error:', e);
      elements.pageContent.innerHTML = `<div class="error-message">Error loading ${page}: ${e.message}</div>`;
    }

    closeSidebar();
  }

  function closeSidebar() {
    elements.sidebar.classList.remove('open');
    elements.drawerOverlay.hidden = true;
    elements.sidebarClose.hidden = true;
  }

  function openSidebar() {
    elements.sidebar.classList.add('open');
    elements.drawerOverlay.hidden = false;
    elements.sidebarClose.hidden = false;
  }

  function closeModal() {
    elements.genericModal.hidden = true;
    elements.genericModalContent.innerHTML = '';
    currentEditItemId = null;
  }

  // Global toast function (used by all modules)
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

  // ============================================================
  // RENDER FUNCTIONS (12 modules)
  // ============================================================

  async function renderDashboard() {
    try {
      const data = await API.getDashboardData() || {};
      const lowStock = data.lowStockItems || [];
      elements.pageContent.innerHTML = `
        <div class="dashboard">
          <div class="kpi-grid">
            <div class="kpi-card">
              <div class="kpi-icon">📦</div>
              <div class="kpi-value">${data.totalItems}</div>
              <div class="kpi-label">Total Items</div>
            </div>
            <div class="kpi-card ${data.lowStockCount > 0 ? 'warning' : ''}">
              <div class="kpi-icon">⚠️</div>
              <div class="kpi-value">${data.lowStockCount}</div>
              <div class="kpi-label">Low Stock Alerts</div>
            </div>
            <div class="kpi-card">
              <div class="kpi-icon">📊</div>
              <div class="kpi-value">${formatNumber(data.totalOnHand)}</div>
              <div class="kpi-label">Total On-Hand</div>
            </div>
            <div class="kpi-card">
              <div class="kpi-icon">🕐</div>
              <div class="kpi-value" style="font-size: 1rem;">${formatDateTime(data.lastRefresh)}</div>
              <div class="kpi-label">Last Refresh</div>
            </div>
          </div>

          <div class="dashboard-section">
            <h3>Low Stock Items (REORDER)</h3>
            ${lowStock.length === 0
              ? '<p class="empty-state">No items need reordering</p>'
              : `<table class="data-table">
                  <thead><tr><th>Code</th><th>Description</th><th>On Hand</th><th>Reorder Level</th><th>Status</th></tr></thead>
                  <tbody>${lowStock.map(b => `
                    <tr>
                      <td>${escapeHtml(b.itemCode)}</td>
                      <td>${escapeHtml(b.description)}</td>
                      <td>${formatNumber(b.onHand)}</td>
                      <td>${formatNumber(b.reorderLevel)}</td>
                      <td><span class="badge badge-danger">REORDER</span></td>
                    </tr>
                  `).join('')}</tbody>
                </table>`
            }
          </div>

          <div class="dashboard-section">
            <h3>Recent Movements</h3>
            ${data.recentMovements.length === 0
              ? '<p class="empty-state">No recent movements</p>'
              : `<table class="data-table">
                  <thead><tr><th>Time</th><th>Item</th><th>Type</th><th>Movement</th><th>Qty</th><th>Reference</th></tr></thead>
                  <tbody>${data.recentMovements.map(t => `
                    <tr>
                      <td>${formatDateTime(t.timestamp)}</td>
                      <td>${escapeHtml(t.itemCode)}</td>
                      <td><span class="badge ${t.type === 'IN' ? 'badge-success' : t.type === 'OUT' ? 'badge-danger' : 'badge-warning'}">${t.type}</span></td>
                      <td>${escapeHtml(t.movementType)}</td>
                      <td>${formatNumber(t.quantity)}</td>
                      <td>${escapeHtml(t.reference)}</td>
                    </tr>
                  `).join('')}</tbody>
                </table>`
            }
          </div>
        </div>
      `;
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error loading dashboard: ${e.message}</div>`;
    }
  }

  async function renderItemMaster() {
    try {
      let items = await API.getItems();
      if (!Array.isArray(items)) items = [];
      console.log('renderItemMaster: items loaded', items.length);
      elements.pageContent.innerHTML = `
        <div class="page-header">
          <h2>Item Master</h2>
          <button id="btn-add-item" class="btn btn-primary">Add Item</button>
        </div>
        <table class="data-table">
          <thead>
            <tr><th>Code</th><th>Description</th><th>Category</th><th>Unit</th><th>Opening Qty</th><th>Reorder Level</th><th>Status</th><th>Actions</th></tr>
          </thead>
          <tbody>
            ${items.map(item => `
              <tr>
                <td>${escapeHtml(item.itemCode)}</td>
                <td>${escapeHtml(item.description)}</td>
                <td>${escapeHtml(item.category)}</td>
                <td>${escapeHtml(item.unit)}</td>
                <td>${formatNumber(item.openingQty)}</td>
                <td>${formatNumber(item.reorderLevel)}</td>
                <td><span class="badge ${item.status === 'Active' ? 'badge-success' : item.status === 'Inactive' ? 'badge-secondary' : 'badge-danger'}">${item.status}</span></td>
                <td>
                  <button class="btn btn-sm btn-edit" data-id="${item.id}">Edit</button>
                  <button class="btn btn-sm btn-delete" data-id="${item.id}">${item.status === 'Active' ? 'Deactivate' : 'Delete'}</button>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `;
      bindItemMasterEvents();
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error loading items: ${e.message}</div>`;
    }
  }

  function bindItemMasterEvents() {
    elements.pageContent.querySelectorAll('.btn-edit').forEach(btn => {
      btn.addEventListener('click', () => openItemModal(btn.dataset.id));
    });
    elements.pageContent.querySelectorAll('.btn-delete').forEach(btn => {
      btn.addEventListener('click', () => deactivateItem(btn.dataset.id));
    });
    const addBtn = document.getElementById('btn-add-item');
    if (addBtn) addBtn.addEventListener('click', () => openItemModal());
  }

  function openItemModal(itemId = null) {
    currentEditItemId = itemId;
    const isEdit = itemId !== null;

    if (isEdit) {
      const items = API.getAllLocal('gwi_items');
      const item = items.find(i => i.id === itemId);
      if (!item) return;

      elements.genericModalContent.innerHTML = `
        <h3>Edit Item</h3>
        <form id="item-form">
          <input type="hidden" id="item-id" value="${item.id}">
          <div class="form-row"><label>Item Code *</label><input type="text" id="item-code" value="${escapeHtml(item.itemCode)}" ${isEdit ? 'readonly' : ''} required></div>
          <div class="form-row"><label>Description *</label><input type="text" id="item-description" value="${escapeHtml(item.description)}" required></div>
          <div class="form-row"><label>Category *</label><select id="item-category" required>${CATEGORIES.map(c => `<option value="${c}" ${c === item.category ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
          <div class="form-row"><label>Unit *</label><select id="item-unit" required>${UNITS.map(u => `<option value="${u}" ${u === item.unit ? 'selected' : ''}>${u}</option>`).join('')}</select></div>
          <div class="form-row"><label>Opening Qty *</label><input type="number" id="item-opening-qty" value="${item.openingQty}" min="0" ${isEdit ? 'readonly' : ''} required></div>
          <div class="form-row"><label>Reorder Level *</label><input type="number" id="item-reorder-level" value="${item.reorderLevel}" min="0" required></div>
          <div class="form-row"><label>Status</label><select id="item-status">${Object.values(ITEM_STATUS).map(s => `<option value="${s}" ${s === item.status ? 'selected' : ''}>${s}</option>`).join('')}</select></div>
          <div class="form-actions"><button type="submit" class="btn btn-primary">Save</button><button type="button" class="btn btn-secondary" onclick="UI.closeModal()">Cancel</button></div>
        </form>
      `;
    } else {
      elements.genericModalContent.innerHTML = `
        <h3>Add Item</h3>
        <form id="item-form">
          <div class="form-row"><label>Item Code *</label><input type="text" id="item-code" placeholder="e.g., 5GAL-PUR" required></div>
          <div class="form-row"><label>Description *</label><input type="text" id="item-description" placeholder="e.g., 5-Gallon Purified Water" required></div>
          <div class="form-row"><label>Category *</label><select id="item-category" required>${CATEGORIES.map(c => `<option value="${c}">${c}</option>`).join('')}</select></div>
          <div class="form-row"><label>Unit *</label><select id="item-unit" required>${UNITS.map(u => `<option value="${u}">${u}</option>`).join('')}</select></div>
          <div class="form-row"><label>Opening Qty *</label><input type="number" id="item-opening-qty" value="0" min="0" required></div>
          <div class="form-row"><label>Reorder Level *</label><input type="number" id="item-reorder-level" value="5" min="0" required></div>
          <div class="form-row"><label>Status</label><select id="item-status">${Object.values(ITEM_STATUS).map(s => `<option value="${s}">${s}</option>`).join('')}</select></div>
          <div class="form-actions"><button type="submit" class="btn btn-primary">Save</button><button type="button" class="btn btn-secondary" onclick="UI.closeModal()">Cancel</button></div>
        </form>
      `;
    }
    elements.genericModal.hidden = false;

    const form = document.getElementById('item-form');
    const submitBtn = form.querySelector('button[type="submit"]');
    form.onsubmit = async (e) => {
      e.preventDefault();
      submitBtn.disabled = true;
      submitBtn.textContent = 'Saving...';
      try {
        const data = {
          itemCode: document.getElementById('item-code').value.trim().toUpperCase(),
          description: document.getElementById('item-description').value.trim(),
          category: document.getElementById('item-category').value,
          unit: document.getElementById('item-unit').value,
          openingQty: parseInt(document.getElementById('item-opening-qty').value) || 0,
          reorderLevel: parseInt(document.getElementById('item-reorder-level').value) || 0,
          status: document.getElementById('item-status').value
        };

        if (isEdit) {
          const result = await API.updateItem(itemId, data);
          if (result.success) {
            showToast('Item updated', 'success');
            closeModal();
            renderItemMaster();
          } else {
            showToast(result.message, 'error');
          }
        } else {
          const result = await API.createItem(data);
          if (result.success) {
            showToast('Item created', 'success');
            closeModal();
            renderItemMaster();
          } else {
            showToast(result.message, 'error');
          }
        }
      } finally {
        submitBtn.disabled = false;
        submitBtn.textContent = 'Save';
      }
    };
  }

  async function deactivateItem(itemId) {
    if (!confirm('Deactivate this item? It will be marked inactive but preserved for history.')) return;
    const result = await API.deactivateItem(itemId);
    if (result.success) {
      showToast(result.message, 'success');
      renderItemMaster();
    } else {
      showToast(result.message, 'error');
    }
  }

  async function renderStockIn() {
    try {
      let items = await API.getItems();
      if (!Array.isArray(items)) items = [];
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Stock In (Delivery)</h2></div>
        <form id="stock-in-form" class="form-card">
          <div class="form-row"><label>Item *</label><select id="stock-in-item" required><option value="">Select item</option>${items.map(i => `<option value="${i.id}">${i.itemCode} - ${i.description}</option>`).join('')}</select></div>
          <div class="form-row"><label>Quantity *</label><input type="number" id="stock-in-qty" min="1" required></div>
          <div class="form-row"><label>Movement Type *</label><select id="stock-in-movement" required>${['Opening','Delivery'].map(m => `<option value="${m}">${m}</option>`).join('')}</select></div>
          <div class="form-row"><label>Reference *</label><input type="text" id="stock-in-ref" placeholder="e.g., DEL-001" required></div>
          <div class="form-row"><label>Remarks</label><input type="text" id="stock-in-remarks"></div>
          <div class="form-actions"><button type="submit" class="btn btn-primary">Post Stock In</button></div>
        </form>
      `;
      document.getElementById('stock-in-form').onsubmit = async (e) => {
        e.preventDefault();
        const recorder = document.getElementById('recorder-name').value || 'Staff';
        const data = {
          itemId: document.getElementById('stock-in-item').value,
          quantity: parseInt(document.getElementById('stock-in-qty').value),
          movementType: document.getElementById('stock-in-movement').value,
          reference: document.getElementById('stock-in-ref').value.trim(),
          remarks: document.getElementById('stock-in-remarks').value.trim()
        };
        const result = await API.doStockIn(data, recorder);
        if (result.success) {
          showToast('Stock in posted', 'success');
          e.target.reset();
        } else {
          showToast(result.message, 'error');
        }
      };
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderStockOut() {
    try {
      let items = await API.getItems();
      if (!Array.isArray(items)) items = [];
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Stock Out (Sale/Dispatch)</h2></div>
        <form id="stock-out-form" class="form-card">
          <div class="form-row"><label>Item *</label><select id="stock-out-item" required><option value="">Select item</option>${items.map(i => `<option value="${i.id}">${i.itemCode} - ${i.description}</option>`).join('')}</select></div>
          <div class="form-row"><label>Quantity *</label><input type="number" id="stock-out-qty" min="1" required></div>
          <div class="form-row"><label>Movement Type *</label><select id="stock-out-movement" required>${['Sold','Dispatched','Consumed','Transferred'].map(m => `<option value="${m}">${m}</option>`).join('')}</select></div>
          <div class="form-row"><label>Reference *</label><input type="text" id="stock-out-ref" placeholder="e.g., SALE-001" required></div>
          <div class="form-row"><label>Override Reason (if over-issue)</label><input type="text" id="stock-out-override" placeholder="Emergency delivery, etc."></div>
          <div class="form-row"><label>Remarks</label><input type="text" id="stock-out-remarks"></div>
          <div class="form-actions"><button type="submit" class="btn btn-primary">Post Stock Out</button></div>
        </form>
      `;
      document.getElementById('stock-out-form').onsubmit = async (e) => {
        e.preventDefault();
        const recorder = document.getElementById('recorder-name').value || 'Staff';
        const data = {
          itemId: document.getElementById('stock-out-item').value,
          quantity: parseInt(document.getElementById('stock-out-qty').value),
          movementType: document.getElementById('stock-out-movement').value,
          reference: document.getElementById('stock-out-ref').value.trim(),
          overrideReason: document.getElementById('stock-out-override').value.trim(),
          remarks: document.getElementById('stock-out-remarks').value.trim()
        };
        const result = await API.doStockOut(data, recorder);
        if (result.success) {
          showToast(result.override ? 'Stock out posted (override)' : 'Stock out posted', 'success');
          e.target.reset();
        } else {
          showToast(result.message, 'error');
        }
      };
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderPhysicalCount() {
    try {
      let balances = await API.getStockBalances();
      if (!Array.isArray(balances)) balances = [];
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Physical Count</h2></div>
        <p class="hint">Enter physical quantities. Variance will create an ADJUST transaction.</p>
        <table class="data-table" id="physical-count-table">
          <thead>
            <tr><th>Code</th><th>Description</th><th>System Qty</th><th>Physical Qty *</th><th>Variance</th><th>Count Date *</th><th>Reference *</th></tr>
          </thead>
          <tbody>
            ${balances.map(b => `
              <tr data-item-id="${b.itemId}">
                <td>${escapeHtml(b.itemCode)}</td>
                <td>${escapeHtml(b.description)}</td>
                <td class="system-qty">${formatNumber(b.onHand)}</td>
                <td><input type="number" class="pc-physical" min="0" data-item-id="${b.itemId}" style="width:80px;"></td>
                <td class="pc-variance">0</td>
                <td><input type="date" class="pc-count-date" value="${new Date().toISOString().split('T')[0]}" style="width:140px;"></td>
                <td><input type="text" class="pc-reference" placeholder="PC-001" style="width:100px;"></td>
              </tr>
            `).join('')}
          </tbody>
        </table>
        <div class="form-actions" style="margin-top:1rem;"><button class="btn btn-primary btn-post-pc">Post All Counts</button></div>
      `;

      // Live variance calculation
      document.querySelectorAll('.pc-physical').forEach(input => {
        input.addEventListener('input', () => {
          const row = input.closest('tr');
          const system = parseInt(row.querySelector('.system-qty').textContent.replace(/,/g, '')) || 0;
          const physical = parseInt(input.value) || 0;
          const variance = physical - system;
          row.querySelector('.pc-variance').textContent = variance > 0 ? `+${formatNumber(variance)}` : formatNumber(variance);
          row.querySelector('.pc-variance').className = 'pc-variance ' + (variance < 0 ? 'text-danger' : variance > 0 ? 'text-success' : '');
        });
      });

      document.querySelector('.btn-post-pc').onclick = async () => {
        const recorder = document.getElementById('recorder-name').value || 'Staff';
        const rows = document.querySelectorAll('#physical-count-table tbody tr');
        let successCount = 0, errorCount = 0;

        for (const row of rows) {
          const physicalInput = row.querySelector('.pc-physical');
          const physical = parseInt(physicalInput.value);
          if (isNaN(physical)) continue;

          const itemId = row.dataset.itemId;
          const countDate = row.querySelector('.pc-count-date').value;
          const reference = row.querySelector('.pc-reference').value.trim();

          if (!countDate || !reference) { errorCount++; continue; }

          const result = await API.reconcilePhysicalCount({ itemId, physicalQty: physical, countDate, reference, remarks: '' }, recorder);
          if (result.success) successCount++; else errorCount++;
        }

        if (successCount) showToast(`${successCount} count(s) posted`, 'success');
        if (errorCount) showToast(`${errorCount} count(s) failed`, 'error');
        renderPhysicalCount();
      };
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderStockBalance() {
    try {
      let balances = await API.getStockBalances();
      if (!Array.isArray(balances)) balances = [];
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Stock Balance</h2></div>
        <table class="data-table">
          <thead>
            <tr><th>Code</th><th>Description</th><th>Category</th><th>Unit</th><th>Opening</th><th>Total In</th><th>Total Out</th><th>Total Adj</th><th>On Hand</th><th>Reorder</th><th>Status</th></tr>
          </thead>
          <tbody>
            ${balances.map(b => `
              <tr>
                <td>${escapeHtml(b.itemCode)}</td>
                <td>${escapeHtml(b.description)}</td>
                <td>${escapeHtml(b.category)}</td>
                <td>${escapeHtml(b.unit)}</td>
                <td>${formatNumber(b.openingQty)}</td>
                <td>${formatNumber(b.totalIn)}</td>
                <td>${formatNumber(b.totalOut)}</td>
                <td>${formatNumber(b.totalAdjust)}</td>
                <td><strong>${formatNumber(b.onHand)}</strong></td>
                <td>${formatNumber(b.reorderLevel)}</td>
                <td><span class="badge ${b.status === 'REORDER' ? 'badge-danger' : 'badge-success'}">${b.status}</span></td>
              </tr>
            `).join('')}
          </tbody>
          <tfoot>
            <tr>
              <td colspan="4"><strong>TOTAL</strong></td>
              <td><strong>${formatNumber(balances.reduce((s,b)=>s+b.openingQty,0))}</strong></td>
              <td><strong>${formatNumber(balances.reduce((s,b)=>s+b.totalIn,0))}</strong></td>
              <td><strong>${formatNumber(balances.reduce((s,b)=>s+b.totalOut,0))}</strong></td>
              <td><strong>${formatNumber(balances.reduce((s,b)=>s+b.totalAdjust,0))}</strong></td>
              <td><strong>${formatNumber(balances.reduce((s,b)=>s+b.onHand,0))}</strong></td>
              <td></td><td></td>
            </tr>
          </tfoot>
        </table>
        <div class="form-actions" style="margin-top:1rem;"><button class="btn btn-secondary" onclick="exportTableCSV('Stock Balance')">Export CSV</button></div>
      `;
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderTransactionLog() {
    try {
      let txns = await API.getTransactions({ limit: 200 });
      if (!Array.isArray(txns)) txns = [];
      const items = API.getAllLocal('gwi_items');
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Transaction Log</h2></div>
        <div class="filters" style="margin-bottom:1rem;">
          <select id="filter-item"><option value="">All Items</option>${items.map(i => `<option value="${i.id}">${i.itemCode}</option>`).join('')}</select>
          <select id="filter-type"><option value="">All Types</option><option value="IN">IN</option><option value="OUT">OUT</option><option value="ADJUST">ADJUST</option></select>
          <input type="date" id="filter-date-from" style="width:140px;">
          <input type="text" id="filter-ref" placeholder="Reference..." style="width:120px;">
          <button class="btn btn-secondary" id="btn-apply-filters">Filter</button>
        </div>
        <table class="data-table">
          <thead><tr><th>Time</th><th>Item</th><th>Type</th><th>Movement</th><th>Qty</th><th>Reference</th><th>Remarks</th><th>User</th></tr></thead>
          <tbody>
            ${txns.map(t => `
              <tr>
                <td>${formatDateTime(t.timestamp)}</td>
                <td>${escapeHtml(t.itemCode)}</td>
                <td><span class="badge ${t.type === 'IN' ? 'badge-success' : t.type === 'OUT' ? 'badge-danger' : 'badge-warning'}">${t.type}</span></td>
                <td>${escapeHtml(t.movementType)}</td>
                <td>${formatNumber(t.quantity)}</td>
                <td>${escapeHtml(t.reference)}</td>
                <td>${escapeHtml(t.remarks || '')}</td>
                <td>${escapeHtml(t.username)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
        <div class="form-actions" style="margin-top:1rem;"><button class="btn btn-secondary" onclick="exportTableCSV('Transaction Log')">Export CSV</button></div>
      `;
      document.getElementById('btn-apply-filters').onclick = async () => {
        const filters = {
          itemId: document.getElementById('filter-item').value || undefined,
          type: document.getElementById('filter-type').value || undefined,
          dateFrom: document.getElementById('filter-date-from').value || undefined,
          reference: document.getElementById('filter-ref').value || undefined,
          limit: 200
        };
        const filtered = await API.getTransactions(filters);
        const tbody = elements.pageContent.querySelector('tbody');
        tbody.innerHTML = filtered.map(t => `
          <tr><td>${formatDateTime(t.timestamp)}</td><td>${escapeHtml(t.itemCode)}</td><td><span class="badge ${t.type === 'IN' ? 'badge-success' : t.type === 'OUT' ? 'badge-danger' : 'badge-warning'}">${t.type}</span></td><td>${escapeHtml(t.movementType)}</td><td>${formatNumber(t.quantity)}</td><td>${escapeHtml(t.reference)}</td><td>${escapeHtml(t.remarks || '')}</td><td>${escapeHtml(t.username)}</td></tr>
        `).join('');
      };
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderReports() {
    const reportTypes = ['balance', 'movement', 'reorder', 'variance'];
    const tabs = reportTypes.map(r => `<button class="tab ${r === 'balance' ? 'active' : ''}" data-report="${r}">${r.charAt(0).toUpperCase() + r.slice(1)} Report</button>`).join('');
    elements.pageContent.innerHTML = `
      <div class="page-header"><h2>Reports</h2></div>
      <div class="tabs">${tabs}</div>
      <div id="report-content"></div>
    `;

    document.querySelectorAll('.tab').forEach(btn => {
      btn.onclick = () => {
        document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        renderReportContent(btn.dataset.report);
      };
    });

    await renderReportContent('balance');
  }

  async function renderReportContent(type) {
    const content = document.getElementById('report-content');
    try {
      if (type === 'balance') {
        const data = await API.getItemBalanceReport();
        content.innerHTML = `<table class="data-table"><thead><tr><th>Code</th><th>Description</th><th>Category</th><th>Unit</th><th>Opening</th><th>In</th><th>Out</th><th>Adj</th><th>On Hand</th><th>Reorder</th><th>Status</th></tr></thead><tbody>${data.map(b => `<tr><td>${escapeHtml(b.itemCode)}</td><td>${escapeHtml(b.description)}</td><td>${escapeHtml(b.category)}</td><td>${escapeHtml(b.unit)}</td><td>${formatNumber(b.openingQty)}</td><td>${formatNumber(b.totalIn)}</td><td>${formatNumber(b.totalOut)}</td><td>${formatNumber(b.totalAdjust)}</td><td><strong>${formatNumber(b.onHand)}</strong></td><td>${formatNumber(b.reorderLevel)}</td><td><span class="badge ${b.status === 'REORDER' ? 'badge-danger' : 'badge-success'}">${b.status}</span></td></tr>`).join('')}</tbody></table>`;
      } else if (type === 'movement') {
        const data = await API.getStockMovementReport({ limit: 200 });
        content.innerHTML = `<table class="data-table"><thead><tr><th>Time</th><th>Item</th><th>Description</th><th>Type</th><th>Movement</th><th>Qty</th><th>Ref</th></tr></thead><tbody>${data.map(t => `<tr><td>${formatDateTime(t.timestamp)}</td><td>${escapeHtml(t.itemCode)}</td><td>${escapeHtml(t.description)}</td><td><span class="badge ${t.type === 'IN' ? 'badge-success' : t.type === 'OUT' ? 'badge-danger' : 'badge-warning'}">${t.type}</span></td><td>${escapeHtml(t.movementType)}</td><td>${formatNumber(t.quantity)}</td><td>${escapeHtml(t.reference)}</td></tr>`).join('')}</tbody></table>`;
      } else if (type === 'reorder') {
        const data = await API.getReorderReport();
        content.innerHTML = data.length === 0 ? '<p class="empty-state">No items need reordering</p>' : `<table class="data-table"><thead><tr><th>Code</th><th>Description</th><th>On Hand</th><th>Reorder Level</th></tr></thead><tbody>${data.map(b => `<tr><td>${escapeHtml(b.itemCode)}</td><td>${escapeHtml(b.description)}</td><td><strong>${formatNumber(b.onHand)}</strong></td><td>${formatNumber(b.reorderLevel)}</td></tr>`).join('')}</tbody></table>`;
      } else if (type === 'variance') {
        const data = await API.getVarianceReport();
        content.innerHTML = data.length === 0 ? '<p class="empty-state">No physical count variances recorded</p>' : `<table class="data-table"><thead><tr><th>Date</th><th>Item</th><th>Description</th><th>System Qty</th><th>Physical Qty</th><th>Variance</th><th>Adj Ref</th><th>Adjusted By</th></tr></thead><tbody>${data.map(v => `<tr><td>${formatDate(v.countDate)}</td><td>${escapeHtml(v.itemCode)}</td><td>${escapeHtml(v.description)}</td><td>${formatNumber(v.systemQty)}</td><td>${formatNumber(v.physicalQty)}</td><td class="${v.variance < 0 ? 'text-danger' : v.variance > 0 ? 'text-success' : ''}">${v.variance > 0 ? '+' : ''}${formatNumber(v.variance)}</td><td>${escapeHtml(v.adjustmentRef)}</td><td>${escapeHtml(v.adjustedBy)}</td></tr>`).join('')}</tbody></table>`;
      }
    } catch (e) {
      content.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderActivityLog() {
    try {
      let logs = await API.getActivityLog({ limit: 200 });
      if (!Array.isArray(logs)) logs = [];
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Activity Log</h2></div>
        <table class="data-table">
          <thead><tr><th>Time</th><th>User</th><th>Action</th><th>Details</th></tr></thead>
          <tbody>
            ${logs.map(l => `<tr><td>${formatDateTime(l.timestamp)}</td><td>${escapeHtml(l.username)}</td><td><span class="badge badge-info">${l.action}</span></td><td>${escapeHtml(l.details)}</td></tr>`).join('')}
          </tbody>
        </table>
      `;
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderSettings() {
    try {
      const settings = await API.getSettings() || {};
      elements.pageContent.innerHTML = `
        <div class="page-header"><h2>Settings</h2></div>
        <form id="settings-form" class="form-card">
          <h3>Business Information</h3>
          <div class="form-row"><label>Business Name</label><input type="text" id="setting-business-name" value="${escapeHtml(settings.businessName || '')}"></div>
          <div class="form-row"><label>Address</label><input type="text" id="setting-business-address" value="${escapeHtml(settings.businessAddress || '')}"></div>
          <div class="form-row"><label>Phone</label><input type="text" id="setting-business-phone" value="${escapeHtml(settings.businessPhone || '')}"></div>
          <h3 style="margin-top:1.5rem;">Preferences</h3>
          <div class="form-row"><label>Auto Backup</label><select id="setting-auto-backup">${['true','false'].map(v => `<option value="${v}" ${settings.autoBackupEnabled === v ? 'selected' : ''}>${v === 'true' ? 'Enabled' : 'Disabled'}</option>`).join('')}</select></div>
          <div class="form-row"><label>Low Stock Alert</label><select id="setting-low-stock-alert">${['true','false'].map(v => `<option value="${v}" ${settings.lowStockAlertEnabled === v ? 'selected' : ''}>${v === 'true' ? 'Enabled' : 'Disabled'}</option>`).join('')}</select></div>
          <div class="form-row"><label>Session Timeout (min)</label><input type="number" id="setting-session-timeout" value="${settings.sessionTimeoutMinutes || 30}" min="5"></div>
          <div class="form-actions"><button type="submit" class="btn btn-primary">Save Settings</button></div>
        </form>
      `;
      document.getElementById('settings-form').onsubmit = async (e) => {
        e.preventDefault();
        const newSettings = {
          businessName: document.getElementById('setting-business-name').value,
          businessAddress: document.getElementById('setting-business-address').value,
          businessPhone: document.getElementById('setting-business-phone').value,
          autoBackupEnabled: document.getElementById('setting-auto-backup').value,
          lowStockAlertEnabled: document.getElementById('setting-low-stock-alert').value,
          sessionTimeoutMinutes: document.getElementById('setting-session-timeout').value
        };
        await API.saveSettings(newSettings);
        showToast('Settings saved', 'success');
      };
    } catch (e) {
      elements.pageContent.innerHTML = `<div class="error-message">Error: ${e.message}</div>`;
    }
  }

  async function renderBackup() {
    elements.pageContent.innerHTML = `
      <div class="page-header"><h2>Backup / Restore</h2></div>

      <div class="form-card" style="margin-bottom:1.5rem;">
        <h3>Excel Workbook</h3>
        <p>Open or download the live Excel database file.</p>
        <div style="display:flex; gap:0.5rem; flex-wrap:wrap;">
          <button class="btn btn-primary" id="btn-open-excel">Open Excel File</button>
          <button class="btn btn-secondary" id="btn-download-excel">Download Excel File</button>
        </div>
        <p class="hint" style="margin-top:0.5rem; font-size:0.75rem; color:var(--color-text-muted);">
          File: <code id="excel-file-path"></code>
        </p>
      </div>

      <div class="form-card" style="margin-bottom:1.5rem;">
        <h3>Create Backup</h3>
        <p>Download a JSON backup of all data (items, transactions, settings, activity log).</p>
        <button class="btn btn-primary" id="btn-download-backup">Download JSON Backup</button>
      </div>

      <div class="form-card">
        <h3>Restore from Backup</h3>
        <p class="warning">⚠️ This will REPLACE all current data. Price/cost fields from older backups are ignored.</p>
        <input type="file" id="backup-file" accept=".json" style="margin-bottom:0.5rem;">
        <button class="btn btn-danger" id="btn-restore-backup">Restore Backup</button>
      </div>

      <div class="form-card">
        <h3>Export CSV</h3>
        <button class="btn btn-secondary" onclick="exportCSV('items')">Export Items CSV</button>
        <button class="btn btn-secondary" onclick="exportCSV('transactions')">Export Transactions CSV</button>
      </div>
    `;

    // Fetch and display Excel file path
    try {
      const health = await fetch('/api/health').then(r => r.json());
      if (health.success) {
        document.getElementById('excel-file-path').textContent = health.file;
      }
    } catch (e) {
      document.getElementById('excel-file-path').textContent = 'Unknown';
    }

    // Open Excel file (opens in new tab via server download)
    document.getElementById('btn-open-excel').onclick = () => {
      window.open('/api/download-excel', '_blank');
    };

    // Download Excel file
    document.getElementById('btn-download-excel').onclick = async () => {
      try {
        const response = await fetch('/api/download-excel');
        const blob = await response.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'GonzalesInventory.xlsx';
        a.click();
        URL.revokeObjectURL(url);
        showToast('Excel file downloaded', 'success');
      } catch (e) {
        showToast('Download failed: ' + e.message, 'error');
      }
    };

    document.getElementById('btn-download-backup').onclick = () => {
      const backup = API.downloadBackupLocal();
      const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `gwi-backup-${new Date().toISOString().split('T')[0]}.json`;
      a.click();
      URL.revokeObjectURL(url);
      showToast('Backup downloaded', 'success');
    };

    document.getElementById('btn-restore-backup').onclick = async () => {
      const file = document.getElementById('backup-file').files[0];
      if (!file) { showToast('Select a backup file', 'error'); return; }
      if (!confirm('This will REPLACE all current data. Continue?')) return;

      const text = await file.text();
      const backup = JSON.parse(text);
      const result = API.importBackupLocal(backup);
      if (result.success) {
        showToast('Backup restored successfully', 'success');
        renderBackup();
      } else {
        showToast(result.message, 'error');
      }
    };
  }

  // CSV Export helpers
  window.exportCSV = async (type) => {
    if (type === 'items') {
      const items = API.getAllLocal('gwi_items');
      const csv = ['Item Code,Description,Category,Unit,Opening Qty,Reorder Level,Status', ...items.map(i => `${i.itemCode},${i.description},${i.category},${i.unit},${i.openingQty},${i.reorderLevel},${i.status}`)].join('\n');
      downloadCSV(csv, 'items.csv');
    } else if (type === 'transactions') {
      const txns = await API.getTransactions({ limit: 10000 });
      const csv = ['Timestamp,Item Code,Type,Movement Type,Quantity,Reference,Remarks,Username', ...txns.map(t => `${t.timestamp},${t.itemCode},${t.type},${t.movementType},${t.quantity},${t.reference},"${(t.remarks || '').replace(/"/g, '""')}",${t.username}`)].join('\n');
      downloadCSV(csv, 'transactions.csv');
    }
    showToast('CSV downloaded', 'success');
  };

  function downloadCSV(csv, filename) {
    const blob = new Blob([csv], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  }

  function exportTableCSV(label) {
    // Generic table export - user can copy from table
    showToast('Use Export CSV buttons in Backup/Restore page', 'info');
  }

  // ============================================================
  // INITIALIZATION
  // ============================================================

  function init() {
    console.log('UI init() called');
    cacheElements();

    elements.sidebarToggle?.addEventListener('click', openSidebar);
    elements.sidebarClose?.addEventListener('click', closeSidebar);
    elements.drawerOverlay?.addEventListener('click', closeSidebar);

    elements.themeToggle?.addEventListener('click', () => {
      API.toggleTheme();
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeModal();
        closeSidebar();
      }
    });

    renderNav();
    console.log('UI init() complete');
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }

  window.UI = {
    navigateTo,
    renderPage: navigateTo,
    closeModal,
    showApp: () => {}
  };
  window.exportTableCSV = exportTableCSV;
  console.log('ui.js: window.UI exposed', Object.keys(window.UI));

  return { init, navigateTo };
})();
console.log('ui.js IIFE completed');