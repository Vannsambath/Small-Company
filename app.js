/**
 * Small Company ERP & Operations Web App
 * Supports:
 *  1. Live Google Sheets backend via Google Apps Script Web App URL (or google.script.run)
 *  2. Local Demo Mode (localStorage) when no Sheet URL is configured
 */

const APP_VERSION = 'v1.143.0';
const APP_UPDATED_AT = '2026-12-31 13:59';

function canStartSaleOrder() {
  const r = String(state.user?.role || '').trim().toLowerCase();
  return r === 'admin' || r === 'sales' || r === 'sale' || r === 'accountant';
}

const IMAGE_UPLOAD_MAX_DIM = 1200;
const IMAGE_UPLOAD_QUALITY = 0.82;

function compressImageDataUrl(dataUrl, maxDim = IMAGE_UPLOAD_MAX_DIM, quality = IMAGE_UPLOAD_QUALITY) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      let w = img.width, h = img.height;
      if (w > maxDim || h > maxDim) {
        const ratio = Math.min(maxDim / w, maxDim / h);
        w = Math.round(w * ratio);
        h = Math.round(h * ratio);
      }
      const c = document.createElement('canvas');
      c.width = w;
      c.height = h;
      c.getContext('2d').drawImage(img, 0, 0, w, h);
      resolve(c.toDataURL('image/jpeg', quality));
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
}

if ('serviceWorker' in navigator && window.location.protocol.startsWith('http')) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  });
}

let _deferredInstallPrompt = null;
window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  _deferredInstallPrompt = e;
});

async function promptInstallPwaApp() {
  if (!_deferredInstallPrompt) {
    showToast('Tap Chrome menu (⋮) → Install app / Add to Home screen.', 'info');
    return;
  }
  _deferredInstallPrompt.prompt();
  try { await _deferredInstallPrompt.userChoice; } catch (e) {}
  _deferredInstallPrompt = null;
  renderCurrentPage();
}

const DEFAULT_SHEET_URL = 'https://script.google.com/macros/s/AKfycbyO6q3Fdm6kZ3ot23udem_y5jMmKvm_2-58eynnyyVHHmCSckmgQqLufpdeKVZD7fV6/exec';

const STORAGE_KEYS = {
  SHEET_URL: 'sc_gas_web_app_url',
  DRIVE_FOLDER: 'sc_drive_folder_id',
  SESSION: 'sc_session_user',
  DEMO_DB: 'sc_demo_database_v1'
};

const DEPARTMENTS = ['General', 'Sales', 'Finance', 'Warehouse', 'Logistics', 'Delivery', 'Operations'];
const ROLES = ['Admin', 'Sales', 'Accountant', 'Warehouse', 'Stock Controller', 'Logistics', 'Delivery', 'Staff'];

function getRolesList() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  let saved = [];
  try {
    const raw = localStorage.getItem('sc_roles_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) saved = parsed;
    }
  } catch (e) {}
  if (saved.length === 0) saved = [...ROLES];
  const set = new Set(saved.map(x => String(x || '').trim()).filter(Boolean));
  (state.users || []).forEach(u => {
    const r = String(u.role || '').trim();
    if (r) set.add(r);
  });
  return Array.from(set);
}

function saveRolesList(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  const clean = Array.from(new Set(list.map(x => String(x || '').trim()).filter(Boolean)));
  localStorage.setItem('sc_roles_' + cid, JSON.stringify(clean));
  return clean;
}

function getDepartmentsList() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  let saved = [];
  try {
    const raw = localStorage.getItem('sc_departments_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) saved = parsed;
    }
  } catch (e) {}
  if (saved.length === 0) saved = [...DEPARTMENTS];
  const set = new Set(saved.map(x => String(x || '').trim()).filter(Boolean));
  (state.users || []).forEach(u => {
    const d = String(u.department || '').trim();
    if (d) set.add(d);
  });
  return Array.from(set);
}

function saveDepartmentsList(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  const clean = Array.from(new Set(list.map(x => String(x || '').trim()).filter(Boolean)));
  localStorage.setItem('sc_departments_' + cid, JSON.stringify(clean));
  return clean;
}

const ORDER_STAGES = [
  { key: 'SaleStart', label: '1. Sale Start' },
  { key: 'AccountCheck', label: '2. Account Check' },
  { key: 'WarehouseCheck', label: '3. Warehouse Stock' },
  { key: 'StockControllerCheck', label: '4. Stock Controller' },
  { key: 'LogisticsRoute', label: '5. Logistics Route' },
  { key: 'DeliveryStart', label: '6. Delivery Start' },
  { key: 'POD', label: '7. POD' },
  { key: 'Completed', label: 'Delivered' }
];

let state = {
  sheetUrl: localStorage.getItem(STORAGE_KEYS.SHEET_URL) !== null ? localStorage.getItem(STORAGE_KEYS.SHEET_URL) : DEFAULT_SHEET_URL,
  driveFolderId: localStorage.getItem(STORAGE_KEYS.DRIVE_FOLDER) || '',
  user: null,
  company: null,
  users: [],
  invites: [],
  chatRooms: [],
  messages: [],
  tasks: [],
  approvals: [],
  products: [],
  stockMovements: [],
  saleOrders: [],
  deliveries: [],
  attendance: [],
  attendanceSettings: null,
  currentPage: 'dashboard',
  activeRoomId: null,
  workFilter: 'All',
  approvalFilter: 'Pending',
  approvalSearch: '',
  orderFilter: 'All'
};

// ==========================================
// INITIALIZATION & DEMO SEED
// ==========================================

function initApp() {
  seedDemoDatabaseIfEmpty();
  updateSyncIndicators();

  const savedUser = localStorage.getItem(STORAGE_KEYS.SESSION);
  if (savedUser) {
    try {
      state.user = JSON.parse(savedUser);
      enterApp();
      return;
    } catch (e) {
      localStorage.removeItem(STORAGE_KEYS.SESSION);
    }
  }
  showAuthView();
}

function seedDemoDatabaseIfEmpty() {
  if (localStorage.getItem(STORAGE_KEYS.DEMO_DB)) return;
  const now = new Date().toISOString();
  const compId = 'comp_demo1';
  const db = {
    Companies: [
      { id: compId, name: 'Sunrise Trading Co., Ltd', ownerEmail: 'admin@gmail.com', createdAt: now }
    ],
    Users: [
      { id: 'usr_1', email: 'admin@gmail.com', passwordHash: '123456', name: 'Vann Admin', companyId: compId, role: 'Admin', department: 'Operations', status: 'Active', createdAt: now },
      { id: 'usr_2', email: 'sales@gmail.com', passwordHash: '123456', name: 'Sokha Sales', companyId: compId, role: 'Sales', department: 'Sales', status: 'Active', createdAt: now },
      { id: 'usr_3', email: 'account@gmail.com', passwordHash: '123456', name: 'Dara Finance', companyId: compId, role: 'Accountant', department: 'Finance', status: 'Active', createdAt: now },
      { id: 'usr_4', email: 'warehouse@gmail.com', passwordHash: '123456', name: 'Bora Warehouse', companyId: compId, role: 'Warehouse', department: 'Warehouse', status: 'Active', createdAt: now },
      { id: 'usr_5', email: 'driver@gmail.com', passwordHash: '123456', name: 'Rith Delivery', companyId: compId, role: 'Delivery', department: 'Delivery', status: 'Active', createdAt: now }
    ],
    Invites: [
      { id: 'inv_1', companyId: compId, companyName: 'Sunrise Trading Co., Ltd', email: 'newstaff@gmail.com', role: 'Staff', department: 'Sales', token: 'INV-DEMO99', invitedBy: 'Vann Admin', status: 'Pending', createdAt: now }
    ],
    ChatRooms: [
      { id: 'room_gen', companyId: compId, name: '#general', type: 'department', department: 'General', membersJson: '[]', createdBy: 'Vann Admin', createdAt: now },
      { id: 'room_sales', companyId: compId, name: '#sales', type: 'department', department: 'Sales', membersJson: '[]', createdBy: 'Vann Admin', createdAt: now },
      { id: 'room_wh', companyId: compId, name: '#warehouse', type: 'department', department: 'Warehouse', membersJson: '[]', createdBy: 'Vann Admin', createdAt: now },
      { id: 'room_log', companyId: compId, name: '#logistics', type: 'department', department: 'Logistics', membersJson: '[]', createdBy: 'Vann Admin', createdAt: now },
      { id: 'room_grp1', companyId: compId, name: 'Daily Dispatch Team', type: 'group', department: '', membersJson: '["usr_1","usr_4","usr_5"]', createdBy: 'Vann Admin', createdAt: now },
      { id: 'room_dm1', companyId: compId, name: 'Sokha Sales', type: 'personal', department: '', membersJson: '["usr_1","usr_2"]', createdBy: 'Vann Admin', createdAt: now }
    ],
    Messages: [
      { id: 'msg_1', companyId: compId, roomId: 'room_gen', senderId: 'usr_1', senderName: 'Vann Admin', senderRole: 'Admin', text: 'Welcome to Sunrise Trading workspace! All modules sync with Google Sheets.', createdAt: now },
      { id: 'msg_2', companyId: compId, roomId: 'room_sales', senderId: 'usr_2', senderName: 'Sokha Sales', senderRole: 'Sales', text: 'New order SO-10421 submitted for Account Check.', createdAt: now },
      { id: 'msg_3', companyId: compId, roomId: 'room_dm1', senderId: 'usr_2', senderName: 'Sokha Sales', senderRole: 'Sales', text: 'Hi Admin, can you approve the client discount request?', createdAt: now }
    ],
    Tasks: [
      { id: 'tsk_1', companyId: compId, title: 'Verify Q4 Warehouse Stock Count', description: 'Cycle count for Electronics category', assigneeId: 'usr_4', assigneeName: 'Bora Warehouse', department: 'Warehouse', priority: 'High', status: 'Pending', dueDate: '2026-12-30', createdBy: 'Vann Admin', createdAt: now },
      { id: 'tsk_2', companyId: compId, title: 'Follow up Phnom Penh South Route', description: 'Confirm morning delivery window with driver', assigneeId: 'usr_5', assigneeName: 'Rith Delivery', department: 'Delivery', priority: 'Medium', status: 'In Progress', dueDate: '2026-12-28', createdBy: 'Vann Admin', createdAt: now },
      { id: 'tsk_3', companyId: compId, title: 'Reconcile December Invoices', description: 'Match bank transfers with Sale Orders', assigneeId: 'usr_3', assigneeName: 'Dara Finance', department: 'Finance', priority: 'Urgent', status: 'Pending', dueDate: '2026-12-29', createdBy: 'Vann Admin', createdAt: now }
    ],
    Approvals: [
      { id: 'apr_1', companyId: compId, type: 'Purchase', title: 'Restock Thermal Printers (20 units)', amount: 1800, description: 'Low stock alert triggered on SKU-PRT01', requesterId: 'usr_4', requesterName: 'Bora Warehouse', approverId: 'usr_1', approverName: 'Vann Admin', status: 'Pending', comment: '', createdAt: now, updatedAt: now },
      { id: 'apr_2', companyId: compId, type: 'Expense', title: 'Delivery Van Fuel Top-up', amount: 120, description: 'Weekly route fuel allowance', requesterId: 'usr_5', requesterName: 'Rith Delivery', approverId: 'usr_3', approverName: 'Dara Finance', status: 'Approved', comment: 'Approved per weekly budget', createdAt: now, updatedAt: now }
    ],
    Products: [
      { id: 'prd_1', companyId: compId, sku: 'SKU-LAP01', name: 'Business Laptop 14"', category: 'Electronics', unit: 'pcs', price: 750, cost: 610, stock: 18, reorderLevel: 5, status: 'Active', updatedAt: now },
      { id: 'prd_2', companyId: compId, sku: 'SKU-PRT01', name: 'Thermal Receipt Printer', category: 'Hardware', unit: 'pcs', price: 120, cost: 85, stock: 3, reorderLevel: 8, status: 'Active', updatedAt: now },
      { id: 'prd_3', companyId: compId, sku: 'SKU-SCN02', name: 'Wireless Barcode Scanner', category: 'Hardware', unit: 'pcs', price: 65, cost: 42, stock: 25, reorderLevel: 6, status: 'Active', updatedAt: now },
      { id: 'prd_4', companyId: compId, sku: 'SKU-PAP10', name: 'Thermal Paper Roll (Box 50)', category: 'Supplies', unit: 'box', price: 32, cost: 20, stock: 40, reorderLevel: 10, status: 'Active', updatedAt: now }
    ],
    StockMovements: [
      { id: 'stk_1', companyId: compId, productId: 'prd_1', productName: 'Business Laptop 14"', type: 'IN', qty: 20, previousStock: 0, newStock: 20, reason: 'Opening Stock', referenceId: 'INIT', actorName: 'Bora Warehouse', createdAt: now },
      { id: 'stk_2', companyId: compId, productId: 'prd_1', productName: 'Business Laptop 14"', type: 'OUT', qty: 2, previousStock: 20, newStock: 18, reason: 'Sale Order SO-10420', referenceId: 'ord_1', actorName: 'Bora Warehouse', createdAt: now }
    ],
    SaleOrders: [
      {
        id: 'ord_1', companyId: compId, orderNo: 'SO-10420',
        customerName: 'Kampuchea Mart', customerPhone: '012 889 900', customerAddress: 'St. 271, Phnom Penh',
        itemsJson: JSON.stringify([{ productId: 'prd_1', name: 'Business Laptop 14"', qty: 2, price: 750 }]),
        totalAmount: 1500, stage: 'DeliveryStart',
        stageHistoryJson: JSON.stringify([
          { stage: 'SaleStart', actor: 'Sokha Sales', note: 'Order created', at: now },
          { stage: 'AccountCheck', actor: 'Dara Finance', note: 'Payment verified', at: now },
          { stage: 'WarehouseCheck', actor: 'Bora Warehouse', note: 'Stock reserved & deducted', at: now },
          { stage: 'LogisticsRoute', actor: 'Vann Admin', note: 'Route A - Van 02', at: now }
        ]),
        routeInfo: 'Route A — Phnom Penh Center (Van 02)', driverId: 'usr_5', driverName: 'Rith Delivery',
        podJson: '{}', createdBy: 'Sokha Sales', createdAt: now, updatedAt: now
      },
      {
        id: 'ord_2', companyId: compId, orderNo: 'SO-10421',
        customerName: 'Bayon Cafe Group', customerPhone: '098 554 321', customerAddress: 'BKK1, Street 63',
        itemsJson: JSON.stringify([
          { productId: 'prd_2', name: 'Thermal Receipt Printer', qty: 2, price: 120 },
          { productId: 'prd_4', name: 'Thermal Paper Roll (Box 50)', qty: 3, price: 32 }
        ]),
        totalAmount: 336, stage: 'AccountCheck',
        stageHistoryJson: JSON.stringify([
          { stage: 'SaleStart', actor: 'Sokha Sales', note: 'New cafe POS order', at: now }
        ]),
        routeInfo: '', driverId: '', driverName: '',
        podJson: '{}', createdBy: 'Sokha Sales', createdAt: now, updatedAt: now
      }
    ],
    Deliveries: [
      {
        id: 'del_1', companyId: compId, orderId: 'ord_1', orderNo: 'SO-10420',
        customerName: 'Kampuchea Mart', customerPhone: '012 889 900', customerAddress: 'St. 271, Phnom Penh',
        routeInfo: 'Route A — Phnom Penh Center (Van 02)', driverId: 'usr_5', driverName: 'Rith Delivery',
        status: 'Assigned', startedAt: '', completedAt: '', podRecipient: '', podNotes: '', podSignature: '', updatedAt: now
      }
    ],
    PasswordResets: []
  };
  localStorage.setItem(STORAGE_KEYS.DEMO_DB, JSON.stringify(db));
}

function getDemoDb() {
  return JSON.parse(localStorage.getItem(STORAGE_KEYS.DEMO_DB) || '{}');
}

function saveDemoDb(db) {
  localStorage.setItem(STORAGE_KEYS.DEMO_DB, JSON.stringify(db));
}

// ==========================================
// API BRIDGE (GOOGLE APPS SCRIPT + DEMO MODE)
// ==========================================

let _inFlightApiCount = 0;
const _loadingButtons = new Set();

function clearAllButtonLoading() {
  _loadingButtons.forEach(btn => {
    try { btn.classList.remove('btn-loading'); } catch (e) {}
  });
  _loadingButtons.clear();
}

function setButtonLoading(btn) {
  if (!btn || btn.classList.contains('no-loading')) return;
  btn.classList.add('btn-loading');
  _loadingButtons.add(btn);
  setTimeout(() => {
    if (_inFlightApiCount === 0) {
      btn.classList.remove('btn-loading');
      _loadingButtons.delete(btn);
    }
  }, 240);
}

if (typeof document !== 'undefined' && !window._scBtnLoadingInit) {
  window._scBtnLoadingInit = true;
  document.addEventListener('click', (e) => {
    const btn = e.target && e.target.closest ? e.target.closest('button.btn, button.pill-tab, button.settings-menu-btn, button.nav-item, button.link-btn, button[type="submit"]') : null;
    if (btn && !btn.disabled) setButtonLoading(btn);
  }, true);
  document.addEventListener('submit', (e) => {
    const form = e.target;
    const sub = form && form.querySelector ? form.querySelector('button[type="submit"], input[type="submit"]') : null;
    if (sub && !sub.disabled) setButtonLoading(sub);
  }, true);
}

async function apiRequest(action, payload = {}) {
  const trackLoading = _loadingButtons.size > 0;
  if (trackLoading) _inFlightApiCount++;
  try {
    // 1. If hosted directly inside Google Apps Script HtmlService
    if (typeof google !== 'undefined' && google.script && google.script.run) {
      return await new Promise((resolve, reject) => {
        google.script.run
          .withSuccessHandler(resolve)
          .withFailureHandler(err => reject(new Error(err.message || 'Apps Script error')))
          .apiCall(action, payload);
      });
    }

    // 2. If user configured a deployed Google Apps Script Web App URL
    if (state.sheetUrl) {
      const res = await fetch(state.sheetUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action, ...payload })
      });
      const data = await res.json();
      return data;
    }

    // 3. Local Demo Mode (localStorage)
    return demoApiHandler(action, payload);
  } finally {
    if (trackLoading) {
      _inFlightApiCount = Math.max(0, _inFlightApiCount - 1);
      if (_inFlightApiCount === 0) clearAllButtonLoading();
    }
  }
}

function demoApiHandler(action, data) {
  const db = getDemoDb();
  const now = new Date().toISOString();
  const genId = (p) => p + '_' + Math.random().toString(36).slice(2, 9);

  switch (action) {
    case 'login': {
      const email = (data.email || '').trim().toLowerCase();
      const user = (db.Users || []).find(u => u.email.toLowerCase() === email && u.passwordHash === data.password);
      if (!user) return { ok: false, error: 'Invalid Gmail or password.' };
      const sessionToken = data.sessionToken || genId('ses');
      user.activeSessionToken = sessionToken;
      user.activeDevice = data.deviceInfo || 'Web Browser';
      if (user.companyId) {
        const rooms = (db.ChatRooms || []).filter(r => r.companyId === user.companyId);
        const generalRoom = rooms.find(r => r.department === 'General' || r.name === '#general') || rooms[0];
        if (generalRoom) {
          db.Messages.push({
            id: genId('msg'),
            companyId: user.companyId,
            roomId: generalRoom.id,
            senderId: 'system',
            senderName: 'System Security',
            senderRole: 'Login Alert',
            text: `🔐 ${user.name} (${getStaffId(user)} • ${user.role} / ${user.department}) logged in from ${user.activeDevice}`,
            createdAt: now
          });
        }
      }
      saveDemoDb(db);
      const safe = { ...user }; delete safe.passwordHash;
      safe.sessionToken = sessionToken;
      return { ok: true, user: safe };
    }
    case 'sendRegisterCode': {
      const email = (data.email || '').trim().toLowerCase();
      if (!email.endsWith('@gmail.com')) return { ok: false, error: 'Please enter a valid @gmail.com address.' };
      if ((db.Users || []).some(u => u.email.toLowerCase() === email)) return { ok: false, error: 'Gmail already registered.' };
      const code = String(Math.floor(100000 + Math.random() * 900000));
      db.EmailVerifications = db.EmailVerifications || [];
      db.EmailVerifications.push({ email, code, expiresAt: new Date(Date.now() + 900000).toISOString(), used: 'false' });
      saveDemoDb(db);
      return { ok: true, message: `Demo Confirmation Code: ${code} (In live mode, sent to ${email})` };
    }
    case 'register': {
      const email = (data.email || '').trim().toLowerCase();
      if (!email.endsWith('@gmail.com')) return { ok: false, error: 'Please register with a valid @gmail.com address.' };
      if ((db.Users || []).some(u => u.email.toLowerCase() === email)) return { ok: false, error: 'Gmail already registered.' };
      const verifyCode = String(data.verifyCode || '').trim();
      const match = [...(db.EmailVerifications || [])].reverse().find(v => v.email === email && v.code === verifyCode && v.used !== 'true');
      if (!match) return { ok: false, error: 'Invalid or expired Gmail confirmation code. Click "Send Code" first.' };
      match.used = 'true';
      let companyId = '';
      let role = 'Staff';
      let department = 'General';
      if (data.inviteToken) {
        const inv = (db.Invites || []).find(i => i.token === data.inviteToken.trim().toUpperCase() && i.status === 'Pending');
        if (!inv) return { ok: false, error: 'Invalid or already used invite code.' };
        if (inv.expiresAt && now > inv.expiresAt) {
          inv.status = 'Expired';
          saveDemoDb(db);
          return { ok: false, error: 'Invite code has expired.' };
        }
        companyId = inv.companyId;
        role = 'Staff';
        department = inv.department || 'Operations';
        inv.status = 'Accepted';
      } else if (data.companyName) {
        companyId = genId('comp');
        role = 'Admin';
        department = 'Operations';
        db.Companies.push({ id: companyId, name: data.companyName, ownerEmail: email, createdAt: now });
        ['General', 'Sales', 'Finance', 'Warehouse', 'Logistics', 'Delivery'].forEach(d => {
          db.ChatRooms.push({ id: genId('room'), companyId, name: '#' + d.toLowerCase(), type: 'department', department: d, membersJson: '[]', createdBy: data.name, createdAt: now });
        });
      }
      const sessionToken = data.sessionToken || genId('ses');
      const user = {
        id: genId('usr'), email, passwordHash: data.password, name: data.name,
        companyId, role, department, status: 'Active',
        activeSessionToken: sessionToken, activeDevice: data.deviceInfo || 'Web Browser',
        createdAt: now
      };
      db.Users.push(user);
      saveDemoDb(db);
      const safe = { ...user }; delete safe.passwordHash;
      safe.sessionToken = sessionToken;
      return { ok: true, user: safe };
    }
    case 'createCompany': {
      const name = (data.companyName || '').trim();
      if (!name) return { ok: false, error: 'Company name is required.' };
      const user = db.Users.find(u => u.id === data.userId);
      if (!user) return { ok: false, error: 'User not found.' };
      const companyId = genId('comp');
      const company = { id: companyId, name, ownerEmail: user.email, createdAt: now };
      db.Companies.push(company);
      ['General', 'Sales', 'Finance', 'Warehouse', 'Logistics', 'Delivery'].forEach(d => {
        db.ChatRooms.push({ id: genId('room'), companyId, name: '#' + d.toLowerCase(), type: 'department', department: d, membersJson: '[]', createdBy: user.name, createdAt: now });
      });
      user.companyId = companyId;
      user.role = 'Admin';
      user.department = 'Operations';
      saveDemoDb(db);
      const safe = { ...user }; delete safe.passwordHash;
      return { ok: true, company, user: safe };
    }
    case 'forgotPassword': {
      const email = (data.email || '').trim().toLowerCase();
      const user = (db.Users || []).find(u => u.email.toLowerCase() === email);
      if (!user) return { ok: false, error: 'No account found with that Gmail.' };
      const code = String(Math.floor(100000 + Math.random() * 900000));
      db.PasswordResets.push({ email, code, expiresAt: new Date(Date.now() + 900000).toISOString(), used: 'false' });
      saveDemoDb(db);
      return { ok: true, message: `Demo Reset Code: ${code} (In live Google Sheet mode, this is emailed via Gmail)` };
    }
    case 'resetPassword': {
      const email = (data.email || '').trim().toLowerCase();
      const match = [...(db.PasswordResets || [])].reverse().find(r => r.email === email && r.code === data.code && r.used !== 'true');
      if (!match) return { ok: false, error: 'Invalid or expired reset code.' };
      match.used = 'true';
      const user = db.Users.find(u => u.email.toLowerCase() === email);
      user.passwordHash = data.newPassword;
      saveDemoDb(db);
      return { ok: true, message: 'Password updated!' };
    }
    case 'checkSession': {
      const u = (db.Users || []).find(x => x.id === data.userId);
      if (u && data.sessionToken && u.activeSessionToken && u.activeSessionToken !== data.sessionToken) {
        return { ok: false, sessionExpired: true, error: `Logged out: your account signed in on another device (${u.activeDevice || 'another device'}).` };
      }
      return { ok: true };
    }
    case 'getSectionState': {
      const u = (db.Users || []).find(x => x.id === data.userId);
      if (u && data.sessionToken && u.activeSessionToken && u.activeSessionToken !== data.sessionToken) {
        return { ok: false, sessionExpired: true, error: `Logged out: your account signed in on another device (${u.activeDevice || 'another device'}).` };
      }
      const cid = data.companyId;
      const filt = (arr) => (arr || []).filter(x => x.companyId === cid);
      const sec = data.section;
      const out = { ok: true, section: sec };
      if (sec === 'chat') { out.chatRooms = filt(db.ChatRooms); out.messages = filt(db.Messages); out.users = filt(db.Users).map(({ passwordHash, ...x }) => x); }
      else if (sec === 'work') { out.tasks = filt(db.Tasks); }
      else if (sec === 'approvals') { out.approvals = filt(db.Approvals); }
      else if (sec === 'attendance') {
        out.attendance = filt(db.Attendance);
        out.attendanceSettings = (db.AttendanceSettings || []).find(s => s.companyId === cid) || null;
        out.approvals = filt(db.Approvals);
        out.users = filt(db.Users).map(({ passwordHash, ...x }) => x);
      }
      else if (sec === 'sale-orders') { out.saleOrders = filt(db.SaleOrders); out.products = filt(db.Products); out.users = filt(db.Users).map(({ passwordHash, ...x }) => x); }
      else if (sec === 'products') { out.products = filt(db.Products); }
      else if (sec === 'stock') { out.products = filt(db.Products); out.stockMovements = filt(db.StockMovements); }
      else if (sec === 'delivery') { out.deliveries = filt(db.Deliveries); out.saleOrders = filt(db.SaleOrders); }
      else if (sec === 'company' || sec === 'settings') {
        out.company = (db.Companies || []).find(c => c.id === cid) || null;
        out.users = filt(db.Users).map(({ passwordHash, ...x }) => x);
        out.invites = filt(db.Invites);
        out.attendanceSettings = (db.AttendanceSettings || []).find(s => s.companyId === cid) || null;
      } else {
        return demoApiHandler('getCompanyState', data);
      }
      return out;
    }
    case 'getCompanyState': {
      const u = (db.Users || []).find(x => x.id === data.userId);
      if (u && data.sessionToken && u.activeSessionToken && u.activeSessionToken !== data.sessionToken) {
        return { ok: false, sessionExpired: true, error: `Logged out: your account signed in on another device (${u.activeDevice || 'another device'}).` };
      }
      const cid = data.companyId;
      const filt = (arr) => (arr || []).filter(x => x.companyId === cid);
      return {
        ok: true,
        company: (db.Companies || []).find(c => c.id === cid) || null,
        users: filt(db.Users).map(({ passwordHash, ...u }) => u),
        invites: filt(db.Invites),
        chatRooms: filt(db.ChatRooms),
        messages: filt(db.Messages),
        tasks: filt(db.Tasks),
        approvals: filt(db.Approvals),
        products: filt(db.Products),
        stockMovements: filt(db.StockMovements),
        saleOrders: filt(db.SaleOrders),
        deliveries: filt(db.Deliveries),
        attendance: filt(db.Attendance),
        attendanceSettings: (db.AttendanceSettings || []).find(s => s.companyId === cid) || null
      };
    }
    case 'checkInOut': {
      db.Attendance = db.Attendance || [];
      const today = data.date || getLocalDateStr();
      let rec = [...db.Attendance].reverse().find(r => r.companyId === data.companyId && r.userId === data.userId && normalizeAttDate(r.date) === today && !r.checkOutTime);
      if (data.mode === 'IN') {
        if (rec && rec.checkInTime && !rec.checkOutTime) return { ok: false, error: 'Already checked in. Please check out first.' };
        rec = {
          id: genId('att'), companyId: data.companyId, userId: data.userId, userName: data.userName,
          staffId: data.staffId, date: today, checkInTime: data.time || now,
          checkInLat: data.lat || '', checkInLng: data.lng || '',
          checkOutTime: '', checkOutLat: '', checkOutLng: '',
          status: data.status || 'On Time', note: data.note || '', createdAt: now
        };
        db.Attendance.push(rec);
      } else {
        if (!rec || !rec.checkInTime) return { ok: false, error: 'Please check in first.' };
        if (rec.checkOutTime) return { ok: false, error: 'Already checked out.' };
        rec.checkOutTime = data.time || now;
        rec.checkOutLat = data.lat || '';
        rec.checkOutLng = data.lng || '';
        if (data.note) rec.note = (rec.note ? rec.note + ' | ' : '') + data.note;
      }
      saveDemoDb(db);
      return { ok: true, record: rec };
    }
    case 'saveAttendanceSettings': {
      db.AttendanceSettings = db.AttendanceSettings || [];
      const idx = db.AttendanceSettings.findIndex(s => s.companyId === data.companyId);
      const obj = {
        companyId: data.companyId, zoneLat: data.zoneLat || '', zoneLng: data.zoneLng || '',
        zoneRadius: Number(data.zoneRadius || 100), workStart: data.workStart || '08:00',
        workEnd: data.workEnd || '17:00', graceMinutes: Number(data.graceMinutes || 15),
        workDaysJson: JSON.stringify(data.workDays || ['Mon','Tue','Wed','Thu','Fri']),
        holidaysJson: JSON.stringify(data.holidays || []), updatedAt: now
      };
      if (idx >= 0) db.AttendanceSettings[idx] = obj;
      else db.AttendanceSettings.push(obj);
      saveDemoDb(db);
      return { ok: true, settings: obj };
    }
    case 'createStaffAccount': {
      db.Users = db.Users || [];
      const email = String(data.email || '').trim().toLowerCase();
      const ex = db.Users.find(u => String(u.email || '').toLowerCase() === email);
      if (ex) {
        const s = { ...ex }; delete s.passwordHash;
        return { ok: true, user: s, alreadyExists: true };
      }
      const userObj = {
        id: genId('usr'), email, passwordHash: data.password, name: data.name,
        companyId: data.companyId, role: data.role || 'Staff', department: data.department || 'General',
        status: 'Active', createdAt: now, joinedAt: now, activeDevice: '', activeSessionId: '', avatarUrl: ''
      };
      db.Users.push(userObj);
      saveDemoDb(db);
      const s = { ...userObj }; delete s.passwordHash;
      return { ok: true, user: s };
    }
    case 'createInvite': {
      const codeOnly = Boolean(data.codeOnly);
      const email = (data.email || '').trim().toLowerCase();
      if (!codeOnly && (!email || !email.endsWith('@gmail.com'))) return { ok: false, error: 'Invite email must be @gmail.com.' };
      const mins = Number(data.expiresMinutes || 0);
      const expiresAt = mins > 0 ? new Date(Date.now() + mins * 60 * 1000).toISOString() : '';
      const inv = {
        id: genId('inv'), companyId: data.companyId, companyName: data.companyName,
        email: codeOnly ? '' : email, role: 'Staff', department: data.department || 'Operations',
        token: 'INV-' + Math.random().toString(36).slice(2, 8).toUpperCase(),
        invitedBy: data.invitedBy, status: 'Pending', expiresAt, createdAt: now
      };
      db.Invites.push(inv);
      saveDemoDb(db);
      return { ok: true, invite: inv };
    }
    case 'acceptInvite': {
      const inv = db.Invites.find(i => i.token === data.token.trim().toUpperCase() && i.status === 'Pending');
      if (!inv) return { ok: false, error: 'Invite code not found or already used.' };
      if (inv.expiresAt && now > inv.expiresAt) {
        inv.status = 'Expired';
        saveDemoDb(db);
        return { ok: false, error: 'Invite code has expired.' };
      }
      const user = db.Users.find(u => u.id === data.userId);
      user.companyId = inv.companyId;
      user.role = 'Staff';
      user.department = inv.department || 'Operations';
      inv.status = 'Accepted';
      saveDemoDb(db);
      const safe = { ...user }; delete safe.passwordHash;
      return { ok: true, user: safe };
    }
    case 'createChatRoom': {
      const room = {
        id: genId('room'), companyId: data.companyId, name: data.name, type: data.type,
        department: data.department || '', membersJson: JSON.stringify(data.members || []),
        createdBy: data.createdBy, createdAt: now
      };
      db.ChatRooms.push(room);
      saveDemoDb(db);
      return { ok: true, room };
    }
    case 'sendMessage': {
      const msg = {
        id: genId('msg'), companyId: data.companyId, roomId: data.roomId,
        senderId: data.senderId, senderName: data.senderName, senderRole: data.senderRole,
        text: data.text, seenByJson: '[]', createdAt: now
      };
      db.Messages.push(msg);
      saveDemoDb(db);
      return { ok: true, message: msg };
    }
    case 'markMessagesSeen': {
      const updatedIds = [];
      (db.Messages || []).forEach(m => {
        if (m.companyId === data.companyId && m.roomId === data.roomId && m.senderId !== data.userId && m.senderId !== 'system') {
          let seen = [];
          try { seen = JSON.parse(m.seenByJson || '[]'); } catch (e) { seen = []; }
          if (!seen.some(s => s.userId === data.userId)) {
            seen.push({ userId: data.userId, name: data.userName || 'User', at: now });
            m.seenByJson = JSON.stringify(seen);
            updatedIds.push(m.id);
          }
        }
      });
      saveDemoDb(db);
      return { ok: true, updatedIds, seenAt: now };
    }
    case 'deleteMessages': {
      const ids = data.messageIds || (data.messageId ? [data.messageId] : []);
      const nowMs = Date.now();
      const maxAgeMs = 24 * 60 * 60 * 1000;
      const deletedIds = [];
      let expiredCount = 0;
      (db.Messages || []).forEach(m => {
        if (m.companyId === data.companyId && ids.includes(m.id) && m.senderId === data.userId && m.senderId !== 'system' && String(m.text || '') !== '__DELETED__') {
          const createdMs = new Date(m.createdAt).getTime();
          if (!isNaN(createdMs) && (nowMs - createdMs) <= maxAgeMs) {
            m.text = '__DELETED__';
            deletedIds.push(m.id);
          } else {
            expiredCount++;
          }
        }
      });
      if (deletedIds.length === 0 && expiredCount > 0) {
        return { ok: false, error: 'Messages older than 24 hours cannot be deleted.' };
      }
      saveDemoDb(db);
      return { ok: true, deletedIds };
    }
    case 'forwardMessages': {
      const ids = data.messageIds || [];
      const created = [];
      ids.forEach(id => {
        const src = (db.Messages || []).find(m => m.companyId === data.companyId && m.id === id);
        if (src && src.senderId !== 'system' && String(src.text || '') !== '__DELETED__') {
          const msg = {
            id: genId('msg'), companyId: data.companyId, roomId: data.targetRoomId,
            senderId: data.senderId, senderName: data.senderName, senderRole: data.senderRole || '',
            text: src.text, seenByJson: '[]', createdAt: now
          };
          db.Messages.push(msg);
          created.push(msg);
        }
      });
      saveDemoDb(db);
      return { ok: true, messages: created };
    }
    case 'createTask': {
      const task = {
        id: genId('tsk'), companyId: data.companyId, title: data.title, description: data.description,
        assigneeId: data.assigneeId, assigneeName: data.assigneeName, department: data.department,
        priority: data.priority, status: 'Pending', dueDate: data.dueDate, createdBy: data.createdBy, createdAt: now
      };
      db.Tasks.push(task);
      saveDemoDb(db);
      return { ok: true, task };
    }
    case 'updateTaskStatus': {
      const t = db.Tasks.find(x => x.id === data.taskId);
      if (t) t.status = data.status;
      saveDemoDb(db);
      return { ok: true, task: t };
    }
    case 'createApproval': {
      const app = {
        id: genId('apr'), companyId: data.companyId, type: data.type, title: data.title,
        amount: Number(data.amount || 0), description: data.description,
        requesterId: data.requesterId, requesterName: data.requesterName,
        approverId: data.approverId, approverName: data.approverName,
        status: 'Pending', comment: '', createdAt: now, updatedAt: now
      };
      db.Approvals.push(app);
      saveDemoDb(db);
      return { ok: true, approval: app };
    }
    case 'decideApproval': {
      const a = db.Approvals.find(x => x.id === data.approvalId);
      if (a) { a.status = data.decision; a.comment = data.comment || ''; a.updatedAt = now; }
      saveDemoDb(db);
      return { ok: true, approval: a };
    }
    case 'saveProduct': {
      if (data.id) {
        const p = db.Products.find(x => x.id === data.id);
        Object.assign(p, {
          sku: data.sku, name: data.name, category: data.category, unit: data.unit,
          price: Number(data.price), cost: Number(data.cost), reorderLevel: Number(data.reorderLevel),
          status: data.status, cartonSize: data.cartonSize !== undefined ? data.cartonSize : (p.cartonSize || ''),
          imageUrl: data.imageUrl !== undefined ? data.imageUrl : (p.imageUrl || ''),
          stockInDate: data.stockInDate !== undefined ? data.stockInDate : (p.stockInDate || ''),
          expiryDate: data.expiryDate !== undefined ? data.expiryDate : (p.expiryDate || ''),
          warehouse: data.warehouse !== undefined ? data.warehouse : (p.warehouse || ''),
          location: data.location !== undefined ? data.location : (p.location || ''), updatedAt: now
        });
        saveDemoDb(db);
        return { ok: true, product: p };
      }
      const prod = {
        id: genId('prd'), companyId: data.companyId, sku: data.sku, name: data.name,
        category: data.category, unit: data.unit, price: Number(data.price), cost: Number(data.cost),
        stock: Number(data.stock || 0), reorderLevel: Number(data.reorderLevel || 5), status: 'Active',
        cartonSize: data.cartonSize || '', imageUrl: data.imageUrl || '',
        stockInDate: data.stockInDate || getLocalDateStr(), expiryDate: data.expiryDate || '',
        warehouse: data.warehouse || '', location: data.location || '', updatedAt: now
      };
      db.Products.push(prod);
      if (Number(prod.stock) > 0) {
        db.StockMovements = db.StockMovements || [];
        db.StockMovements.push({
          id: genId('stk'), companyId: data.companyId, productId: prod.id, productName: prod.name,
          type: 'IN', qty: Number(prod.stock), previousStock: 0, newStock: Number(prod.stock),
          reason: `Opening Stock (${prod.stockInDate})`, referenceId: '', actorName: data.actorName || 'System', createdAt: now
        });
      }
      saveDemoDb(db);
      return { ok: true, product: prod };
    }
    case 'recordStockMovement': {
      const p = db.Products.find(x => x.id === data.productId);
      if (!p) return { ok: false, error: 'Product not found' };
      const prev = Number(p.stock);
      const qty = Number(data.qty);
      let next = prev;
      if (data.type === 'IN') next = prev + qty;
      else if (data.type === 'OUT') next = Math.max(0, prev - qty);
      else if (data.type === 'ADJUST') next = qty;
      p.stock = next; p.updatedAt = now;
      const mv = {
        id: genId('stk'), companyId: data.companyId, productId: p.id, productName: p.name,
        type: data.type, qty, previousStock: prev, newStock: next, reason: data.reason,
        referenceId: data.referenceId || '', actorName: data.actorName, createdAt: now
      };
      db.StockMovements.push(mv);
      saveDemoDb(db);
      return { ok: true, product: p, movement: mv };
    }
    case 'createSaleOrder': {
      const items = data.items || [];
      const total = items.reduce((s, i) => s + Number(i.qty) * Number(i.price), 0);
      const order = {
        id: genId('ord'), companyId: data.companyId, orderNo: 'SO-' + Math.floor(10000 + Math.random() * 90000),
        customerName: data.customerName, customerPhone: data.customerPhone, customerAddress: data.customerAddress,
        itemsJson: JSON.stringify(items), totalAmount: total, stage: 'AccountCheck',
        stageHistoryJson: JSON.stringify([{ stage: 'SaleStart', actor: data.createdBy, note: 'Order created', at: now }]),
        routeInfo: '', driverId: '', driverName: '', podJson: '{}',
        createdBy: data.createdBy, createdAt: now, updatedAt: now
      };
      db.SaleOrders.push(order);
      saveDemoDb(db);
      return { ok: true, order };
    }
    case 'advanceSaleOrder': {
      const o = db.SaleOrders.find(x => x.id === data.orderId);
      if (!o) return { ok: false, error: 'Order not found' };
      const hist = JSON.parse(o.stageHistoryJson || '[]');
      hist.push({ stage: data.completedStage || o.stage, actor: data.actorName, note: data.note || '', at: now });
      o.stage = data.nextStage;
      o.stageHistoryJson = JSON.stringify(hist);
      if (data.routeInfo) o.routeInfo = data.routeInfo;
      if (data.driverId) o.driverId = data.driverId;
      if (data.driverName) o.driverName = data.driverName;
      if (data.pod) o.podJson = JSON.stringify(data.pod);
      o.updatedAt = now;

      if (data.completedStage === 'WarehouseCheck' && data.deductStock) {
        const items = JSON.parse(o.itemsJson || '[]');
        items.forEach(it => {
          const p = db.Products.find(x => x.id === it.productId);
          if (p) {
            const prev = Number(p.stock);
            p.stock = Math.max(0, prev - Number(it.qty));
            db.StockMovements.push({
              id: genId('stk'), companyId: o.companyId, productId: p.id, productName: p.name,
              type: 'OUT', qty: it.qty, previousStock: prev, newStock: p.stock,
              reason: `Sale Order ${o.orderNo}`, referenceId: o.id, actorName: data.actorName, createdAt: now
            });
          }
        });
      }

      if (['DeliveryStart', 'POD', 'Completed'].includes(o.stage)) {
        let del = db.Deliveries.find(d => d.orderId === o.id);
        const statusMap = { DeliveryStart: 'Assigned', POD: 'In Transit', Completed: 'Delivered' };
        if (del) {
          del.routeInfo = o.routeInfo; del.driverId = o.driverId; del.driverName = o.driverName;
          del.status = statusMap[o.stage];
          if (o.stage === 'POD' && !del.startedAt) del.startedAt = now;
          if (o.stage === 'Completed' && data.pod) {
            del.completedAt = now;
            del.podRecipient = data.pod.recipient || '';
            del.podNotes = data.pod.notes || '';
            del.podSignature = data.pod.signature || '';
          }
          del.updatedAt = now;
        } else {
          db.Deliveries.push({
            id: genId('del'), companyId: o.companyId, orderId: o.id, orderNo: o.orderNo,
            customerName: o.customerName, customerPhone: o.customerPhone, customerAddress: o.customerAddress,
            routeInfo: o.routeInfo, driverId: o.driverId, driverName: o.driverName,
            status: statusMap[o.stage], startedAt: '', completedAt: '',
            podRecipient: '', podNotes: '', podSignature: '', updatedAt: now
          });
        }
      }
      saveDemoDb(db);
      return { ok: true, order: o };
    }
    case 'updateDelivery': {
      const del = db.Deliveries.find(d => d.id === data.deliveryId);
      if (!del) return { ok: false, error: 'Delivery not found' };
      del.status = data.status;
      if (data.status === 'In Transit') del.startedAt = now;
      if (data.status === 'Delivered') {
        del.completedAt = now;
        del.podRecipient = data.podRecipient || '';
        del.podNotes = data.podNotes || '';
        del.podSignature = data.podSignature || '';
      }
      del.updatedAt = now;
      saveDemoDb(db);
      return { ok: true, delivery: del };
    }
    case 'updateProfileAvatar': {
      const u = db.Users.find(x => x.id === data.userId);
      if (!u) return { ok: false, error: 'User not found' };
      u.avatarUrl = data.avatarUrl || '';
      saveDemoDb(db);
      const safe = { ...u }; delete safe.passwordHash;
      return { ok: true, user: safe };
    }
    case 'updateUser': {
      const isSelfAvatarOnly = data.actorId === data.userId && data.avatarUrl !== undefined && !data.role && !data.status;
      if (!isSelfAvatarOnly) {
        const actor = db.Users.find(x => x.id === data.actorId);
        if (!actor || actor.role !== 'Admin') return { ok: false, error: 'Only Admin can update user roles or details.' };
      }
      const u = db.Users.find(x => x.id === data.userId);
      if (!u) return { ok: false, error: 'User not found' };
      if (data.name) u.name = data.name;
      if (data.role) u.role = data.role;
      if (data.department) u.department = data.department;
      if (data.status) u.status = data.status;
      if (data.avatarUrl !== undefined) u.avatarUrl = data.avatarUrl;
      saveDemoDb(db);
      const safe = { ...u }; delete safe.passwordHash;
      return { ok: true, user: safe };
    }
    default:
      return { ok: false, error: 'Unknown action: ' + action };
  }
}

// ==========================================
// UI HELPERS & NAVIGATION
// ==========================================

function showToast(message, type = 'info') {
  const container = document.getElementById('toast-container');
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.textContent = message;
  container.appendChild(el);
  setTimeout(() => el.remove(), 4000);
}

function escapeHtml(str) {
  return String(str || '').replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
}

function formatMoney(v) {
  return '$' + Number(v || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function formatTime(iso) {
  if (!iso) return '-';
  const d = new Date(iso);
  return isNaN(d) ? iso : d.toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' });
}

function getDeviceInfo() {
  const ua = navigator.userAgent || '';
  let os = 'Desktop';
  if (/Windows/i.test(ua)) os = 'Windows';
  else if (/Mac OS X|Macintosh/i.test(ua)) os = 'macOS';
  else if (/Android/i.test(ua)) os = 'Android';
  else if (/iPhone|iPad|iPod/i.test(ua)) os = 'iOS';
  else if (/Linux/i.test(ua)) os = 'Linux';

  let browser = 'Browser';
  if (/Edg\//i.test(ua)) browser = 'Edge';
  else if (/Chrome\//i.test(ua)) browser = 'Chrome';
  else if (/Firefox\//i.test(ua)) browser = 'Firefox';
  else if (/Safari\//i.test(ua)) browser = 'Safari';
  return `${os} • ${browser}`;
}

function renderAvatar(userObj, size = 34, fontSize = 13) {
  const name = (userObj && userObj.name) ? userObj.name : 'U';
  if (userObj && userObj.avatarUrl) {
    return `<img src="${userObj.avatarUrl}" class="avatar-img" style="width:${size}px;height:${size}px;" alt="${escapeHtml(name)}" />`;
  }
  return `<div class="avatar" style="width:${size}px;height:${size}px;font-size:${fontSize}px;">${escapeHtml(name[0].toUpperCase())}</div>`;
}

function updateSidebarUserAvatar() {
  const el = document.getElementById('user-avatar');
  if (!el || !state.user) return;
  if (state.user.avatarUrl) {
    el.innerHTML = `<img src="${state.user.avatarUrl}" class="avatar-img" style="width:34px;height:34px;" alt="" />`;
    el.style.background = 'transparent';
  } else {
    el.textContent = (state.user.name || 'U')[0].toUpperCase();
    el.style.background = '';
  }
}

function getStaffId(u) {
  if (!u) return '-';
  if (u.staffId) return u.staffId;
  const raw = String(u.id || '').replace(/^usr_/, '').toUpperCase();
  return 'STF-' + (raw || '0001');
}

function updateSyncIndicators() {
  const isLive = Boolean(state.sheetUrl) || (typeof google !== 'undefined' && google.script);
  const dot = document.getElementById('auth-sync-dot');
  const lbl = document.getElementById('auth-sync-label');
  const pill = document.getElementById('sidebar-sync-status');
  if (dot) dot.className = isLive ? 'dot online' : 'dot';
  if (lbl) lbl.textContent = isLive ? 'Connected to Google Sheets' : 'Local Demo Mode (Google Sheet URL not set)';
  if (pill) {
    pill.textContent = isLive ? '● Google Sheets Live' : '● Local Demo Mode';
    pill.className = isLive ? 'sync-pill live' : 'sync-pill';
  }
}

function showAuthView() {
  document.getElementById('auth-view').classList.remove('hidden');
  document.getElementById('app-view').classList.add('hidden');
}

async function enterApp() {
  document.getElementById('auth-view').classList.add('hidden');
  document.getElementById('app-view').classList.remove('hidden');
  updateSidebarUserAvatar();
  document.getElementById('user-name').textContent = state.user.name;
  document.getElementById('user-role').textContent = `${state.user.role} • ${state.user.department}`;
  const syncBtn = document.getElementById('btn-sheet-sync');
  if (syncBtn) syncBtn.classList.toggle('hidden', state.user.role !== 'Admin');
  const navCompany = document.getElementById('nav-company');
  if (navCompany) navCompany.classList.toggle('hidden', state.user.role !== 'Admin');
  const isDriver = state.user.role === 'Delivery';
  document.body.classList.toggle('driver-mobile-mode', isDriver);
  const navDash = document.querySelector('.nav-item[data-page="dashboard"]');
  if (navDash) navDash.classList.toggle('hidden', isDriver);
  const bnav = document.getElementById('driver-bottom-nav');
  if (bnav) bnav.classList.toggle('hidden', !isDriver);
  applySidebarLayout();
  startSessionHeartbeat();
  loadLocalCache();
  const defaultPage = state.user.role === 'Delivery' ? 'delivery' : (state.currentPage || 'dashboard');
  navigate(defaultPage);
  await syncFromBackend(false);
  checkRequiredPermissions();
}

function getSavedPermissions() {
  try {
    return JSON.parse(localStorage.getItem('sc_app_permissions') || '{}') || {};
  } catch (e) { return {}; }
}

function savePermissionFlag(key, val) {
  const cur = getSavedPermissions();
  cur[key] = Boolean(val);
  try { localStorage.setItem('sc_app_permissions', JSON.stringify(cur)); } catch (e) {}
}

async function getPermissionState(name) {
  const key = name === 'microphone' ? 'mic' : 'geo';
  const saved = getSavedPermissions();
  if (state.permGranted && state.permGranted[key]) return 'granted';
  try {
    if (navigator.permissions && navigator.permissions.query) {
      const res = await navigator.permissions.query({ name });
      if (res.state === 'granted') {
        savePermissionFlag(key, true);
        state.permGranted = state.permGranted || { mic: false, geo: false };
        state.permGranted[key] = true;
        return 'granted';
      }
      if (res.state === 'denied') {
        savePermissionFlag(key, false);
        return 'denied';
      }
      if (saved[key]) {
        state.permGranted = state.permGranted || { mic: false, geo: false };
        state.permGranted[key] = true;
        return 'granted';
      }
      return res.state;
    }
  } catch (e) {}
  if (saved[key]) {
    state.permGranted = state.permGranted || { mic: false, geo: false };
    state.permGranted[key] = true;
    return 'granted';
  }
  return 'prompt';
}

async function checkRequiredPermissions() {
  if (!state.user) return;
  const inIframe = window.self !== window.top;
  const mic = await getPermissionState('microphone');
  const geo = await getPermissionState('geolocation');
  state.permStatus = { mic: inIframe && mic === 'denied' ? 'granted' : mic, geo };
  const needsMic = !inIframe && mic !== 'granted';
  const needsGeo = geo !== 'granted';
  if (!needsMic && !needsGeo) return;
  openPermissionsModal(state.permStatus.mic, geo);
}

function openPermissionsModal(mic, geo) {
  const micOk = mic === 'granted';
  const geoOk = geo === 'granted';
  if (micOk && geoOk) {
    closeModal();
    return;
  }
  const missingCount = (!micOk ? 1 : 0) + (!geoOk ? 1 : 0);
  openModal('Enable App Permissions', `
    <p class="muted mb-2">Please enable the remaining permission${missingCount > 1 ? 's' : ''} below to use all features on your phone.</p>
    ${!micOk ? `
    <div class="card" style="background:var(--surface-alt);margin-bottom:10px;padding:12px;">
      <div class="flex-between">
        <div>
          <strong>🎤 Microphone (Voice Chat)</strong>
          <div class="muted">${mic === 'denied' ? 'Blocked in browser settings' : 'Permission needed'}</div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" onclick="requestMicPermission()">Enable</button>
      </div>
    </div>` : ''}
    ${!geoOk ? `
    <div class="card" style="background:var(--surface-alt);margin-bottom:14px;padding:12px;">
      <div class="flex-between">
        <div>
          <strong>📍 Location (GPS Attendance)</strong>
          <div class="muted">${geo === 'denied' ? 'Blocked in browser settings' : 'Permission needed'}</div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" onclick="requestGpsPermission()">Enable</button>
      </div>
    </div>` : ''}
    <div class="flex">
      <button type="button" class="btn btn-success" style="flex:1;" onclick="requestAllPermissions()">${missingCount > 1 ? 'Enable All Automatically' : 'Enable Automatically'}</button>
      <button type="button" class="btn btn-secondary" onclick="closeModal()">Later</button>
    </div>
  `);
}

async function requestMicPermission(fromSettings = false) {
  state.permGranted = state.permGranted || { mic: false, geo: false };
  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
    stream.getTracks().forEach(t => t.stop());
    state.permGranted.mic = true;
    savePermissionFlag('mic', true);
    showToast('Microphone enabled!', 'success');
  } catch (e) {
    showToast('Please allow Microphone in your browser site settings.', 'error');
  }
  const mic = await getPermissionState('microphone');
  const geo = await getPermissionState('geolocation');
  state.permStatus = { mic, geo };
  if (fromSettings) {
    renderCurrentPage();
    return;
  }
  if (mic === 'granted' && geo === 'granted') closeModal();
  else openPermissionsModal(mic, geo);
}

async function requestGpsPermission(fromSettings = false) {
  state.permGranted = state.permGranted || { mic: false, geo: false };
  try {
    state.currentGps = await getCurrentGpsPosition();
    state.permGranted.geo = true;
    savePermissionFlag('geo', true);
    showToast('Location GPS enabled!', 'success');
  } catch (e) {
    showToast('Please allow Location in your browser site settings.', 'error');
  }
  const mic = await getPermissionState('microphone');
  const geo = await getPermissionState('geolocation');
  state.permStatus = { mic, geo };
  if (fromSettings) {
    renderCurrentPage();
    return;
  }
  if (mic === 'granted' && geo === 'granted') closeModal();
  else openPermissionsModal(mic, geo);
}

async function requestAllPermissions(fromSettings = false) {
  const micBefore = await getPermissionState('microphone');
  if (micBefore !== 'granted') {
    await requestMicPermission(fromSettings);
  }
  const geo = await getPermissionState('geolocation');
  if (geo !== 'granted') {
    await requestGpsPermission(fromSettings);
  }
}

async function refreshSettingsPermissions() {
  const inIframe = window.self !== window.top;
  const mic = await getPermissionState('microphone');
  const geo = await getPermissionState('geolocation');
  state.permStatus = { mic: inIframe && mic === 'denied' ? 'granted' : mic, geo };
  if (state.currentPage === 'settings' && state.settingsTab === 'permissions') {
    renderCurrentPage();
  }
}

function getCacheKey() {
  return state.user && state.user.companyId ? 'sc_cache_' + state.user.companyId : '';
}

function saveLocalCache() {
  const key = getCacheKey();
  if (!key) return;
  try {
    localStorage.setItem(key, JSON.stringify({
      company: state.company,
      users: state.users,
      invites: state.invites,
      chatRooms: state.chatRooms,
      messages: state.messages,
      tasks: state.tasks,
      approvals: state.approvals,
      products: state.products,
      stockMovements: state.stockMovements,
      saleOrders: state.saleOrders,
      deliveries: state.deliveries,
      attendance: state.attendance,
      attendanceSettings: state.attendanceSettings
    }));
  } catch (e) {}
}

function loadLocalCache() {
  const key = getCacheKey();
  if (!key) return;
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return;
    const c = JSON.parse(raw);
    state.company = c.company || state.company;
    state.users = c.users || [];
    state.invites = c.invites || [];
    state.chatRooms = c.chatRooms || [];
    state.messages = c.messages || [];
    state.tasks = c.tasks || [];
    state.approvals = c.approvals || [];
    state.products = c.products || [];
    state.stockMovements = c.stockMovements || [];
    state.saleOrders = c.saleOrders || [];
    state.deliveries = c.deliveries || [];
    state.attendance = c.attendance || [];
    state.attendanceSettings = c.attendanceSettings || null;
    document.getElementById('sidebar-company-name').textContent = state.company ? state.company.name : 'My Company';
    updateBadges();
  } catch (e) {}
}

function playChatAlertSound() {
  try {
    const AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return;
    const ctx = new AudioCtx();
    const now = ctx.currentTime;
    const playTone = (freq, start, dur) => {
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'sine';
      osc.frequency.setValueAtTime(freq, start);
      gain.gain.setValueAtTime(0.001, start);
      gain.gain.exponentialRampToValueAtTime(0.18, start + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.001, start + dur);
      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start(start);
      osc.stop(start + dur);
    };
    playTone(660, now, 0.14);
    playTone(880, now + 0.12, 0.22);
  } catch (e) {}
}

function startSessionHeartbeat() {
  if (state.sessionTimer) clearInterval(state.sessionTimer);
  state.sessionTimer = setInterval(async () => {
    if (!state.user || !state.user.sessionToken) return;
    try {
      if (state.user.companyId) {
        const targetPart = state.currentPage || 'dashboard';
        await syncFromBackend(false, targetPart);
      } else {
        const res = await apiRequest('checkSession', { userId: state.user.id, sessionToken: state.user.sessionToken });
        if (res && res.sessionExpired) forceLogoutOtherDevice(res.error);
      }
    } catch (e) {}
  }, 10000);
}

function sendOfflineBeacon() {
  if (!state.user || !state.sheetUrl) return;
  try {
    const payload = JSON.stringify({
      action: 'setUserOffline',
      userId: state.user.id,
      sessionToken: state.user.sessionToken || ''
    });
    if (navigator.sendBeacon) {
      navigator.sendBeacon(state.sheetUrl, new Blob([payload], { type: 'text/plain;charset=utf-8' }));
    }
  } catch (e) {}
}

window.addEventListener('pagehide', sendOfflineBeacon);
window.addEventListener('beforeunload', sendOfflineBeacon);

function forceLogoutOtherDevice(msg) {
  if (state.sessionTimer) clearInterval(state.sessionTimer);
  state.sessionTimer = null;
  localStorage.removeItem(STORAGE_KEYS.SESSION);
  state.user = null;
  showAuthView();
  showToast(msg || 'Logged out: signed in on another device.', 'error');
}

async function syncFromBackend(notify = false, section = '') {
  if (!state.user) return;
  if (!state.user.companyId) {
    state.company = null;
    state.users = [];
    state.invites = [];
    state.chatRooms = [];
    state.messages = [];
    state.tasks = [];
    state.approvals = [];
    state.products = [];
    state.stockMovements = [];
    state.saleOrders = [];
    state.deliveries = [];
    document.getElementById('sidebar-company-name').textContent = 'No Company Yet';
    updateBadges();
    renderCurrentPage();
    return;
  }
  const syncBtn = document.getElementById('topbar-sync-btn');
  if (syncBtn) { syncBtn.classList.add('is-syncing'); syncBtn.disabled = true; }
  try {
    const action = section && section !== 'dashboard' ? 'getSectionState' : 'getCompanyState';
    let res = await apiRequest(action, {
      companyId: state.user.companyId,
      userId: state.user.id,
      sessionToken: state.user.sessionToken,
      section
    });
    if (!res.ok && action === 'getSectionState' && String(res.error || '').includes('Unknown action')) {
      res = await apiRequest('getCompanyState', {
        companyId: state.user.companyId,
        userId: state.user.id,
        sessionToken: state.user.sessionToken
      });
    }
    if (res && res.sessionExpired) {
      forceLogoutOtherDevice(res.error);
      return;
    }
    if (!res.ok) {
      showToast(res.error || 'Sync failed', 'error');
      return;
    }

    if (res.company !== undefined) state.company = res.company;
    let usersChanged = false;
    if (res.users !== undefined) {
      usersChanged = JSON.stringify(res.users.map(u => (u.lastActiveAt || '') + '|' + (u.activeSessionToken || ''))) !==
        JSON.stringify(state.users.map(u => (u.lastActiveAt || '') + '|' + (u.activeSessionToken || '')));
      state.users = res.users.map(u => {
        if (u.id === state.user.id && !u.avatarUrl && state.user.avatarUrl) {
          return { ...u, avatarUrl: state.user.avatarUrl };
        }
        return u;
      });
    }
    if (res.invites !== undefined) state.invites = res.invites;
    if (res.chatRooms !== undefined) state.chatRooms = res.chatRooms;
    let chatChanged = false;
    if (res.messages !== undefined) {
      if (state._pendingDeletedIds && state._pendingDeletedIds.size > 0) {
        res.messages.forEach(m => {
          if (state._pendingDeletedIds.has(m.id)) {
            if (String(m.text || '') === '__DELETED__') {
              state._pendingDeletedIds.delete(m.id);
            } else {
              m.text = '__DELETED__';
            }
          }
        });
      }
      chatChanged = res.messages.length !== state.messages.length ||
        JSON.stringify(res.messages.map(m => (m.seenByJson || '') + '|' + (m.text || ''))) !== JSON.stringify(state.messages.map(m => (m.seenByJson || '') + '|' + (m.text || '')));
      if (state._hasSyncedMessages) {
        const knownIds = new Set(state.messages.map(m => m.id));
        const newMsgs = res.messages.filter(m => !knownIds.has(m.id) && m.senderId !== state.user.id);
        if (newMsgs.length > 0) {
          playChatAlertSound();
          if (state.currentPage !== 'chat') {
            state.unreadChat = (state.unreadChat || 0) + newMsgs.length;
            const b = document.getElementById('badge-chat');
            if (b) { b.textContent = state.unreadChat; b.classList.remove('hidden'); }
          }
        }
      }
      state._hasSyncedMessages = true;
      state.messages = res.messages;
    }
    if (res.tasks !== undefined) state.tasks = res.tasks;
    if (res.approvals !== undefined) state.approvals = res.approvals;
    if (res.products !== undefined) state.products = res.products;
    if (res.stockMovements !== undefined) state.stockMovements = res.stockMovements;
    if (res.saleOrders !== undefined) state.saleOrders = res.saleOrders;
    if (res.deliveries !== undefined) state.deliveries = res.deliveries;
    if (res.attendance !== undefined) state.attendance = res.attendance;
    if (res.attendanceSettings !== undefined) state.attendanceSettings = res.attendanceSettings;

    // If user created their company locally before connecting a fresh Google Sheet, sync it up
    if (state.sheetUrl && !state.company && state.user.companyId && action === 'getCompanyState') {
      const db = getDemoDb();
      const localComp = (db.Companies || []).find(c => c.id === state.user.companyId);
      const localUser = (db.Users || []).find(u => u.id === state.user.id);
      if (localComp) {
        const pushRes = await apiRequest('ensureCompanyInSheet', { company: localComp, user: localUser });
        if (pushRes && pushRes.ok) {
          const retry = await apiRequest('getCompanyState', { companyId: state.user.companyId, userId: state.user.id });
          if (retry.ok && retry.company) {
            state.company = retry.company;
            state.users = retry.users || [];
          }
        }
        if (!state.company) {
          state.company = localComp;
          if (state.users.length === 0 && localUser) {
            const { passwordHash, ...safeU } = localUser;
            state.users = [safeU];
          }
        }
      }
    }

    saveLocalCache();
    document.getElementById('sidebar-company-name').textContent = state.company ? state.company.name : 'My Company';
    updateBadges();
    const activeEl = document.activeElement;
    const pageContainer = document.getElementById('page-container');
    const editingInPage = Boolean(!notify && activeEl && pageContainer && pageContainer.contains(activeEl) && ['INPUT', 'TEXTAREA', 'SELECT'].includes(activeEl.tagName) && state.currentPage !== 'chat');
    if (!editingInPage && (notify || state.currentPage !== 'chat' || section !== 'chat' || chatChanged || usersChanged)) {
      renderCurrentPage();
    }
    if (notify) showToast(section && section !== 'dashboard' ? `Synced ${section}` : 'Synced with data store', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    if (syncBtn) { syncBtn.classList.remove('is-syncing'); syncBtn.disabled = false; }
  }
}

function updateBadges() {
  const visibleTasks = getVisibleWorkTasks();
  const pendingTasks = visibleTasks.filter(t => t.status === 'Pending').length;
  const pendingApprovals = state.approvals.filter(a => canUserDecideApproval(a)).length;
  const activeOrders = state.saleOrders.filter(o => o.stage !== 'Completed').length;
  const lowStock = state.products.filter(p => Number(p.stock) <= Number(p.reorderLevel)).length;

  document.getElementById('badge-work').textContent = pendingTasks;
  document.getElementById('badge-approvals').textContent = pendingApprovals;
  document.getElementById('badge-orders').textContent = activeOrders;

  const lowEl = document.getElementById('badge-low-stock');
  lowEl.textContent = lowStock;
  lowEl.classList.toggle('hidden', lowStock === 0);
}

function navigate(page) {
  if (page === 'company' && state.user && state.user.role !== 'Admin') {
    page = 'dashboard';
  }
  if (page === 'dashboard' && state.user && state.user.role === 'Delivery') {
    page = 'delivery';
  }
  state.currentPage = page;
  if (page === 'chat') {
    state.unreadChat = 0;
    const b = document.getElementById('badge-chat');
    if (b) b.classList.add('hidden');
  }
  document.querySelectorAll('.nav-item').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.page === page);
  });
  document.querySelectorAll('.driver-bnav-btn').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.page === page);
  });
  document.getElementById('sidebar').classList.remove('open');

  const titles = {
    'dashboard': 'Dashboard',
    'chat': 'Chat',
    'work': 'Work & Tasks',
    'approvals': 'Approvals',
    'attendance': 'Attendance',
    'customers': 'Customers',
    'sale-orders': 'Sale Order Pipeline',
    'products': 'Product Catalog',
    'stock': 'Stock Controller',
    'logistics': 'Logistics',
    'delivery': 'Delivery & POD',
    'driver-pay': 'Pay & Invoices',
    'warehouses': 'Warehouse Location',
    'company': 'Company & Invites',
    'settings': 'Settings'
  };
  const primaryActions = {
    'dashboard': canStartSaleOrder() ? '+ New Sale Order' : '',
    'chat': '+ New Chat / Group',
    'work': '+ New Task',
    'approvals': '+ New Approval',
    'attendance': '+ Request Leave',
    'customers': '+ Add Customer',
    'sale-orders': canStartSaleOrder() ? '+ Start Sale Order' : '',
    'products': '+ Add Product',
    'stock': '+ Stock Adjustment',
    'logistics': '+ Add Vehicle',
    'delivery': '↻ Refresh Routes',
    'driver-pay': '',
    'warehouses': '',
    'company': '',
    'settings': ''
  };

  document.getElementById('page-title').textContent = titles[page] || 'Workspace';
  const topPrimary = document.getElementById('topbar-primary-btn');
  if (primaryActions[page]) {
    topPrimary.textContent = primaryActions[page];
    topPrimary.classList.remove('hidden');
  } else {
    topPrimary.classList.add('hidden');
  }
  renderCurrentPage();
  if (state.user && state.user.companyId) {
    syncFromBackend(false, page);
  }
}

function applySidebarLayout() {
  const shell = document.getElementById('app-view');
  if (!shell) return;
  const side = localStorage.getItem('sc_sidebar_side') || 'left';
  const collapsed = localStorage.getItem('sc_sidebar_collapsed') === 'true';
  shell.classList.toggle('sidebar-right', side === 'right');
  shell.classList.toggle('sidebar-collapsed', collapsed);
}

function setSidebarSide(side) {
  localStorage.setItem('sc_sidebar_side', side);
  const navCompany = document.getElementById('nav-company');
  if (navCompany) navCompany.classList.toggle('hidden', state.user.role !== 'Admin');
  const isDriver = state.user.role === 'Delivery';
  document.body.classList.toggle('driver-mobile-mode', isDriver);
  const navDash = document.querySelector('.nav-item[data-page="dashboard"]');
  if (navDash) navDash.classList.toggle('hidden', isDriver);
  const bnav = document.getElementById('driver-bottom-nav');
  if (bnav) bnav.classList.toggle('hidden', !isDriver);
  applySidebarLayout();
  renderCurrentPage();
  showToast('Menu docked to ' + (side === 'right' ? 'Right' : 'Left'), 'success');
}

function toggleSidebar() {
  if (window.innerWidth <= 860) {
    document.getElementById('sidebar').classList.toggle('open');
  } else {
    const shell = document.getElementById('app-view');
    const isCollapsed = shell.classList.toggle('sidebar-collapsed');
    localStorage.setItem('sc_sidebar_collapsed', String(isCollapsed));
  }
}

function handleTopbarAction() {
  switch (state.currentPage) {
    case 'dashboard':
    case 'sale-orders': openNewOrderModal(); break;
    case 'chat': openNewChatModal(); break;
    case 'work': openNewTaskModal(); break;
    case 'approvals': openNewApprovalModal(); break;
    case 'attendance': openLeaveRequestModal(); break;
    case 'customers': openCustomerModal(); break;
    case 'sale-orders': openNewOrderModal(); break;
    case 'products': openProductModal(); break;
    case 'stock': openStockMovementModal(); break;
    case 'logistics': addLogisticsVehicleFromPage(); break;
    case 'delivery': syncFromBackend(true); break;
    case 'company':
    case 'settings': openInviteModal(); break;
  }
}

function renderCurrentPage() {
  document.body.classList.toggle('mobile-chat-fullscreen', state.currentPage === 'chat' && Boolean(state.mobileChatOpen));
  const container = document.getElementById('page-container');
  switch (state.currentPage) {
    case 'dashboard': container.innerHTML = renderDashboard(); break;
    case 'chat': {
      const prevBox = document.getElementById('chat-messages-box');
      const prevInput = document.getElementById('chat-message-input');
      const prevScrollTop = prevBox ? prevBox.scrollTop : null;
      const wasNearBottom = prevBox ? (prevBox.scrollHeight - prevBox.scrollTop - prevBox.clientHeight) < 80 : true;
      const sameRoom = state._lastRenderedRoomId === state.activeRoomId;
      const sameMobileState = Boolean(state._lastMobileChatOpen) === Boolean(state.mobileChatOpen);
      const canPatchInPlace = Boolean(prevBox && prevInput && sameRoom && sameMobileState && !state.chatSelectMode && !state._lastSelectMode);
      const freshHtml = renderChat();

      if (canPatchInPlace) {
        const tmp = document.createElement('div');
        tmp.innerHTML = freshHtml;
        const newMsgBox = tmp.querySelector('#chat-messages-box');
        const newRoomsList = tmp.querySelector('.chat-rooms-list');
        const newHeader = tmp.querySelector('.chat-header');
        if (newMsgBox) prevBox.innerHTML = newMsgBox.innerHTML;
        const curRoomsList = container.querySelector('.chat-rooms-list');
        if (curRoomsList && newRoomsList) curRoomsList.innerHTML = newRoomsList.innerHTML;
        const curHeader = container.querySelector('.chat-header');
        if (curHeader && newHeader) curHeader.innerHTML = newHeader.innerHTML;
      } else {
        container.innerHTML = freshHtml;
      }

      state._lastRenderedRoomId = state.activeRoomId;
      state._lastMobileChatOpen = Boolean(state.mobileChatOpen);
      state._lastSelectMode = Boolean(state.chatSelectMode);
      if ((state._forceScrollBottom || !sameRoom || wasNearBottom) && !state.chatSelectMode) {
        state._forceScrollBottom = false;
        scrollChatToBottom(true);
      } else {
        const newBox = document.getElementById('chat-messages-box');
        if (newBox && prevScrollTop !== null) newBox.scrollTop = prevScrollTop;
        scrollChatToBottom(false);
      }
      break;
    }
    case 'work': container.innerHTML = renderWork(); break;
    case 'approvals': container.innerHTML = renderApprovals(); break;
    case 'attendance': container.innerHTML = renderAttendance(); break;
    case 'customers': container.innerHTML = renderCustomers(); break;
    case 'sale-orders': container.innerHTML = renderSaleOrders(); break;
    case 'products': container.innerHTML = renderProducts(); break;
    case 'stock': container.innerHTML = renderStockController(); break;
    case 'logistics': container.innerHTML = renderLogisticsPage(); setTimeout(initLogisticsMap, 20); break;
    case 'delivery': container.innerHTML = renderDelivery(); break;
    case 'driver-pay': container.innerHTML = renderDriverPaySummary(); break;
    case 'warehouses': container.innerHTML = renderWarehousesPage(); break;
    case 'company': container.innerHTML = renderCompany(); break;
    case 'settings': container.innerHTML = renderSettings(); break;
  }
}

// ==========================================
// 1. AUTH HANDLERS
// ==========================================

function switchAuthTab(tab) {
  document.querySelectorAll('.auth-tab').forEach(b => b.classList.toggle('active', b.dataset.tab === tab));
  document.getElementById('form-login').classList.toggle('hidden', tab !== 'login');
  document.getElementById('form-register').classList.toggle('hidden', tab !== 'register');
  document.getElementById('form-forgot').classList.toggle('hidden', tab !== 'forgot');
}

function fillDemoLogin() {
  document.getElementById('login-email').value = 'admin@gmail.com';
  document.getElementById('login-password').value = '123456';
}

async function handleLogin(e) {
  e.preventDefault();
  const email = document.getElementById('login-email').value;
  const password = document.getElementById('login-password').value;
  const res = await apiRequest('login', {
    email,
    password,
    deviceInfo: getDeviceInfo(),
    sessionToken: 'ses_' + Math.random().toString(36).slice(2, 10)
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.user = res.user;
  localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
  showToast('Welcome back, ' + res.user.name, 'success');
  await enterApp();
  await postLoginAlertIfNeeded();
}

async function postLoginAlertIfNeeded() {
  if (!state.user || !state.user.companyId || !state.chatRooms.length) return;
  const generalRoom = state.chatRooms.find(r => r.department === 'General' || r.name === '#general') || state.chatRooms[0];
  if (!generalRoom) return;
  const cutoff = Date.now() - 15000;
  const alreadyPosted = state.messages.some(m =>
    m.roomId === generalRoom.id &&
    m.senderId === 'system' &&
    (m.text || '').includes(state.user.name) &&
    new Date(m.createdAt).getTime() > cutoff
  );
  if (alreadyPosted) return;

  const msgRes = await apiRequest('sendMessage', {
    companyId: state.user.companyId,
    roomId: generalRoom.id,
    senderId: 'system',
    senderName: 'System Security',
    senderRole: 'Login Alert',
    text: `🔐 ${state.user.name} (${getStaffId(state.user)} • ${state.user.role} / ${state.user.department}) logged in from ${getDeviceInfo()}`
  });
  if (msgRes && msgRes.ok && msgRes.message) {
    state.messages.push(msgRes.message);
    renderCurrentPage();
  }
}

function togglePasswordVisibility(inputId, btn) {
  const input = document.getElementById(inputId);
  if (!input) return;
  const isHidden = input.type === 'password';
  input.type = isHidden ? 'text' : 'password';
  btn.textContent = isHidden ? 'Hide' : 'Show';
}

async function sendRegisterVerifyCode() {
  const email = (document.getElementById('reg-email').value || '').trim();
  if (!email || !email.toLowerCase().endsWith('@gmail.com')) {
    return showToast('Please enter a valid @gmail.com address first.', 'error');
  }
  const res = await apiRequest('sendRegisterCode', { email });
  if (!res.ok) return showToast(res.error, 'error');
  showToast(res.message, 'success');
}

async function handleRegister(e) {
  e.preventDefault();
  const password = document.getElementById('reg-password').value;
  const confirmPassword = document.getElementById('reg-confirm-password').value;
  if (password !== confirmPassword) {
    return showToast('Passwords do not match.', 'error');
  }
  const payload = {
    name: document.getElementById('reg-name').value,
    email: document.getElementById('reg-email').value,
    verifyCode: document.getElementById('reg-verify-code').value,
    password,
    inviteToken: document.getElementById('reg-invite').value,
    deviceInfo: getDeviceInfo(),
    sessionToken: 'ses_' + Math.random().toString(36).slice(2, 10)
  };
  const res = await apiRequest('register', payload);
  if (!res.ok) return showToast(res.error, 'error');
  state.user = res.user;
  localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
  showToast('Account registered!', 'success');
  enterApp();
}

async function sendResetCode() {
  const email = document.getElementById('forgot-email').value;
  if (!email) return showToast('Enter your Gmail first', 'error');
  const res = await apiRequest('forgotPassword', { email });
  if (!res.ok) return showToast(res.error, 'error');
  document.getElementById('reset-code-section').classList.remove('hidden');
  showToast(res.message, 'success');
}

async function handleForgotPassword(e) {
  e.preventDefault();
  const res = await apiRequest('resetPassword', {
    email: document.getElementById('forgot-email').value,
    code: document.getElementById('forgot-code').value,
    newPassword: document.getElementById('forgot-new-password').value
  });
  if (!res.ok) return showToast(res.error, 'error');
  showToast(res.message, 'success');
  switchAuthTab('login');
}

function handleLogout() {
  openModal('Confirm Logout', `
    <p class="mb-2">Are you sure you want to log out of your account (<strong>${escapeHtml(state.user ? state.user.name : '')}</strong>)?</p>
    <div class="flex">
      <button type="button" class="btn btn-danger" style="flex:1;" onclick="confirmLogout()">Yes, Logout</button>
      <button type="button" class="btn btn-secondary" onclick="closeModal()">Cancel</button>
    </div>
  `);
}

function confirmLogout() {
  closeModal();
  if (state.sessionTimer) clearInterval(state.sessionTimer);
  state.sessionTimer = null;
  state._hasSyncedMessages = false;
  localStorage.removeItem(STORAGE_KEYS.SESSION);
  state.user = null;
  showAuthView();
  showToast('Logged out successfully', 'info');
}

// ==========================================
// DASHBOARD
// ==========================================

function renderDashboard() {
  if (!state.user.companyId) {
    return `
      <div class="card" style="max-width:780px;margin:16px auto;">
        <div class="card-header">
          <div>
            <div class="card-title" style="font-size:18px;">Welcome, ${escapeHtml(state.user.name)}!</div>
            <div class="muted">You haven't joined a company yet. Create your own company or join an existing one with an invite code.</div>
          </div>
        </div>
        <div class="grid-2 mt-2">
          <div class="card" style="background:var(--surface-alt);margin-bottom:0;">
            <div class="card-title mb-1">🏢 Create a New Company</div>
            <p class="muted mb-2">Start a new workspace. Your account will automatically become <strong>Admin</strong>.</p>
            <form onsubmit="submitCreateCompany(event)">
              <div class="form-group">
                <label>Company Name</label>
                <input type="text" id="onboard-company-name" placeholder="My Small Company Co., Ltd" required />
              </div>
              <button type="submit" class="btn btn-primary btn-full">Create Company (Become Admin)</button>
            </form>
          </div>
          <div class="card" style="background:var(--surface-alt);margin-bottom:0;">
            <div class="card-title mb-1">🎟 Join Existing Company</div>
            <p class="muted mb-2">Enter an invite code from your company Admin. You will join with a normal <strong>Staff</strong> role (only Admin can upgrade roles).</p>
            <form onsubmit="submitJoinFromDashboard(event)">
              <div class="form-group">
                <label>Invite Code</label>
                <input type="text" id="onboard-invite-token" placeholder="INV-XXXXXX" required />
              </div>
              <button type="submit" class="btn btn-secondary btn-full">Join Company</button>
            </form>
          </div>
        </div>
      </div>
    `;
  }

  const pendingTasks = state.tasks.filter(t => t.status !== 'Completed');
  const pendingApprovals = state.approvals.filter(a => a.status === 'Pending');
  const activeOrders = state.saleOrders.filter(o => o.stage !== 'Completed');
  const lowStock = state.products.filter(p => Number(p.stock) <= Number(p.reorderLevel));
  const revenue = state.saleOrders.reduce((s, o) => s + Number(o.totalAmount || 0), 0);

  return `
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-label">Active Sale Orders</div>
        <div class="kpi-value">${activeOrders.length}</div>
        <div class="kpi-sub">Total volume ${formatMoney(revenue)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Pending Work Tasks</div>
        <div class="kpi-value">${pendingTasks.length}</div>
        <div class="kpi-sub">${state.tasks.filter(t => t.status === 'Completed').length} completed</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Pending Approvals</div>
        <div class="kpi-value">${pendingApprovals.length}</div>
        <div class="kpi-sub">Awaiting manager decision</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Low Stock Alerts</div>
        <div class="kpi-value" style="color:${lowStock.length ? 'var(--warning)' : 'var(--success)'}">${lowStock.length}</div>
        <div class="kpi-sub">${state.products.length} total SKUs</div>
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="card-header">
          <div class="card-title">Recent Sale Orders</div>
          <button class="link-btn" onclick="navigate('sale-orders')">View Pipeline →</button>
        </div>
        ${activeOrders.length === 0 ? '<p class="muted">No active sale orders.</p>' : activeOrders.slice(0, 4).map(o => `
          <div style="padding:10px 0; border-bottom:1px solid var(--border);">
            <div class="flex-between">
              <strong>${escapeHtml(o.orderNo)} — ${escapeHtml(o.customerName)}</strong>
              <span class="badge badge-blue">${escapeHtml(o.stage)}</span>
            </div>
            <div class="muted mt-1">${formatMoney(o.totalAmount)} • Created by ${escapeHtml(o.createdBy)}</div>
          </div>
        `).join('')}
      </div>

      <div class="card">
        <div class="card-header">
          <div class="card-title">Pending Work &amp; Approvals</div>
          <button class="link-btn" onclick="navigate('work')">Open Work →</button>
        </div>
        ${pendingTasks.slice(0, 3).map(t => `
          <div style="padding:9px 0; border-bottom:1px solid var(--border);">
            <div class="flex-between">
              <span>${escapeHtml(t.title)}</span>
              <span class="badge badge-yellow">${escapeHtml(t.priority)}</span>
            </div>
            <div class="muted">${escapeHtml(t.assigneeName)} • Due ${escapeHtml(t.dueDate || 'N/A')}</div>
          </div>
        `).join('')}
        ${pendingApprovals.slice(0, 2).map(a => `
          <div style="padding:9px 0; border-bottom:1px solid var(--border);">
            <div class="flex-between">
              <span>[Approval] ${escapeHtml(a.title)}</span>
              <span class="badge badge-purple">${formatMoney(a.amount)}</span>
            </div>
            <div class="muted">Requested by ${escapeHtml(a.requesterName)}</div>
          </div>
        `).join('')}
      </div>
    </div>
  `;
}

// ==========================================
// 3. CHAT (PERSONAL, GROUP, DEPARTMENT)
// ==========================================

function renderChat() {
  const myCompId = state.user.companyId;
  const companyRooms = state.chatRooms.filter(r => r.companyId === myCompId);
  const isMyRoom = (r) => {
    if (r.type !== 'personal') return true;
    try {
      const m = JSON.parse(r.membersJson || '[]');
      return m.includes(state.user.id);
    } catch (e) { return false; }
  };
  const visibleRooms = companyRooms.filter(isMyRoom);
  if ((!state.activeRoomId || !visibleRooms.some(r => r.id === state.activeRoomId)) && visibleRooms.length) {
    state.activeRoomId = visibleRooms[0].id;
  }

  const q = (state.chatSearch || '').trim().toLowerCase();
  const activeRoom = visibleRooms.find(r => r.id === state.activeRoomId);
  const matchRoom = (r) => !q || (r.name || '').toLowerCase().includes(q) || (r.department || '').toLowerCase().includes(q);
  const deptRooms = visibleRooms.filter(r => r.type === 'department' && matchRoom(r));
  const groupRooms = visibleRooms.filter(r => r.type === 'group' && matchRoom(r));
  const personalRooms = visibleRooms.filter(r => r.type === 'personal' && matchRoom(r));
  const matchedUsers = q ? state.users.filter(u =>
    u.companyId === myCompId && u.id !== state.user.id && (
      (u.name || '').toLowerCase().includes(q) ||
      (u.email || '').toLowerCase().includes(q) ||
      (u.role || '').toLowerCase().includes(q) ||
      (u.department || '').toLowerCase().includes(q) ||
      getStaffId(u).toLowerCase().includes(q)
    )
  ) : [];

  const myStaffId = getStaffId(state.user);
  const canSeeMessage = (m) => {
    if (m.companyId && m.companyId !== myCompId) return false;
    if (m.senderId === 'system' && m.senderRole === 'Login Alert') {
      const txt = String(m.text || '');
      return txt.includes(myStaffId) || txt.includes(state.user.name + ' (');
    }
    return true;
  };
  const roomMessages = state.messages.filter(m => m.roomId === state.activeRoomId && canSeeMessage(m));

  const getRoomPeer = (r) => {
    if (!r || r.type !== 'personal') return null;
    try {
      const m = JSON.parse(r.membersJson || '[]');
      const peerId = m.find(id => id !== state.user.id);
      return state.users.find(u => u.id === peerId) || null;
    } catch (e) { return null; }
  };

  const getPreviewText = (m) => {
    if (!m) return 'No messages yet';
    const raw = String(m.text || '');
    if (raw === '__DELETED__') return '🚫 Deleted file';
    if (raw.startsWith('__MEDIA__:')) {
      try {
        const md = JSON.parse(raw.slice(10));
        if (md.type === 'image') return '📷 Photo';
        if (md.type === 'video') return '🎥 Video';
        if (md.type === 'voice') return '🎤 Voice message';
        if (md.type === 'file') return '📎 ' + (md.fileName || 'File');
        if (md.type === 'location') return '📍 Location';
        if (md.type === 'bigEmoji') return md.emoji || '👍';
        if (md.type === 'reply') return md.text || 'Reply';
      } catch (e) {}
    }
    return raw;
  };

  const renderRoomItem = (r) => {
    const peer = getRoomPeer(r);
    const msgs = state.messages.filter(m => m.roomId === r.id && canSeeMessage(m));
    const lastMsg = msgs[msgs.length - 1];
    const unreadCount = msgs.filter(m => {
      if (m.senderId === state.user.id || m.senderId === 'system') return false;
      try {
        const seen = JSON.parse(m.seenByJson || '[]');
        return !seen.some(s => s.userId === state.user.id);
      } catch (e) { return true; }
    }).length;
    return `
      <button class="chat-room-btn ${r.id === state.activeRoomId ? 'active' : ''}" onclick="selectChatRoom('${r.id}')" style="padding:12px;">
        <div class="flex" style="min-width:0;flex:1;gap:12px;">
          ${peer ? renderAvatar(peer, 56, 20) : `<div class="avatar" style="width:52px;height:52px;font-size:18px;background:#e2e8f0;color:#475569;">${escapeHtml((r.name || '#')[0] === '#' ? '#' : (r.name || 'G')[0].toUpperCase())}</div>`}
          <div style="min-width:0;flex:1;">
            <div class="flex" style="gap:6px;min-width:0;">
              <span style="font-weight:700;font-size:16px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(peer ? peer.name : r.name)}</span>
              ${peer ? renderOnlineDot(peer) : ''}
            </div>
            <div class="muted" style="font-size:13.5px;margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(getPreviewText(lastMsg))}</div>
          </div>
        </div>
        <div style="text-align:right;flex-shrink:0;margin-left:10px;">
          <div class="muted" style="font-size:12px;">${lastMsg ? formatTime(lastMsg.createdAt).split(',')[0] : ''}</div>
          ${unreadCount > 0 ? `<span class="badge" style="margin-top:4px;font-size:12px;padding:3px 9px;background:#2563eb;color:#fff;font-weight:700;">${unreadCount}</span>` : ''}
        </div>
      </button>
    `;
  };

  const activeListRooms = visibleRooms
    .filter(r => {
      if (!matchRoom(r)) return false;
      if (q) return true;
      if (r.type === 'department') {
        return state.messages.some(m => m.roomId === r.id && canSeeMessage(m));
      }
      return true;
    })
    .sort((a, b) => {
      const aMsgs = state.messages.filter(m => m.roomId === a.id && canSeeMessage(m));
      const bMsgs = state.messages.filter(m => m.roomId === b.id && canSeeMessage(m));
      const aAt = aMsgs.length ? aMsgs[aMsgs.length - 1].createdAt : a.createdAt || '';
      const bAt = bMsgs.length ? bMsgs[bMsgs.length - 1].createdAt : b.createdAt || '';
      return String(bAt).localeCompare(String(aAt));
    });

  const activePeer = getRoomPeer(activeRoom);

  return `
    <div class="chat-layout ${state.mobileChatOpen ? 'mobile-chat-open' : ''}">
      <div class="chat-sidebar">
        <div style="padding:12px;border-bottom:1px solid var(--border);background:var(--surface);">
          <input type="text" id="chat-user-search" value="${escapeHtml(state.chatSearch || '')}"
            oninput="filterChatSearch(this.value)" placeholder="Search users or channels..."
            style="width:100%;padding:12px 16px;border:1px solid var(--border);border-radius:24px;font-size:16px;outline:none;background:var(--surface-alt);" />
        </div>
        <div class="chat-rooms-list">
          ${q ? `
            <div class="chat-group-label">Company Users (${matchedUsers.length})</div>
            ${matchedUsers.length === 0 ? '<div class="muted" style="padding:4px 10px;">No users found</div>' : matchedUsers.map(u => `
              <button class="chat-room-btn" onclick="startDirectChatWithUser('${u.id}')" style="padding:12px;">
                <span class="flex" style="gap:12px;">${renderAvatar(u, 48, 18)}<span class="flex" style="gap:6px;"><span style="font-size:16px;font-weight:600;">${escapeHtml(u.name)}</span>${renderOnlineDot(u)}</span></span>
                <span class="muted" style="font-size:13px;">${escapeHtml(u.role)}</span>
              </button>
            `).join('')}
          ` : ''}
          ${activeListRooms.length === 0 ? '<div class="muted" style="padding:12px 10px;text-align:center;">No active chats yet. Search a user or click + New.</div>' : activeListRooms.map(renderRoomItem).join('')}
        </div>
      </div>

      <div class="chat-main">
        <div class="chat-header">
          <div class="flex" style="min-width:0;">
            <button type="button" class="btn btn-ghost btn-sm mobile-chat-back" onclick="backToChatList()" title="Back to Channels">←</button>
            <div class="flex" ${activePeer ? `style="cursor:pointer;min-width:0;" onclick="openViewUserModal('${activePeer.id}')" title="Click to view user information"` : activeRoom ? `style="cursor:pointer;min-width:0;" onclick="openChatRoomMembersModal('${activeRoom.id}')" title="Click to view all members"` : 'style="min-width:0;"'}>
              ${activePeer ? renderAvatar(activePeer, 34, 13) : ''}
              <div style="min-width:0;">
                <div class="flex" style="gap:6px;min-width:0;">
                  <strong style="display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${activeRoom ? escapeHtml(activePeer ? activePeer.name : activeRoom.name) : 'Select a chat'}</strong>
                  ${activePeer ? renderOnlineDot(activePeer) : ''}
                </div>
                <div class="muted">${activeRoom ? escapeHtml((activePeer ? (isUserOnline(activePeer) ? 'Online • ' : 'Offline • ') : '') + activeRoom.type.toUpperCase() + (activeRoom.department ? ' • ' + activeRoom.department : '')) : ''}</div>
              </div>
            </div>
          </div>
          ${activePeer ? `<button type="button" class="btn btn-ghost btn-sm" onclick="openViewUserModal('${activePeer.id}')">ℹ Info</button>` : activeRoom ? `<button type="button" class="btn btn-ghost btn-sm" onclick="openChatRoomMembersModal('${activeRoom.id}')">👥 Members (${state.users.length})</button>` : ''}
        </div>
        <div class="chat-messages" id="chat-messages-box">
          ${roomMessages.length === 0 ? '<p class="muted">No messages yet. Say hello!</p>' : roomMessages.map((m, idx) => {
            const isSystem = m.senderId === 'system';
            const isMine = m.senderId === state.user.id;
            const isDeleted = String(m.text || '') === '__DELETED__';
            const isSelected = Boolean(state.chatSelectMode && Array.isArray(state.selectedMsgIds) && state.selectedMsgIds.includes(m.id));
            const prev = idx > 0 ? roomMessages[idx - 1] : null;
            const next = idx < roomMessages.length - 1 ? roomMessages[idx + 1] : null;
            const curMs = new Date(m.createdAt).getTime();
            const prevMs = prev ? new Date(prev.createdAt).getTime() : 0;
            const nextMs = next ? new Date(next.createdAt).getTime() : 0;
            const showDivider = !prev || isNaN(curMs) || isNaN(prevMs) || (curMs - prevMs) >= 300000;
            const isFirstInGroup = showDivider || !prev || prev.senderId !== m.senderId || prev.senderId === 'system';
            const isLastInGroup = !next || next.senderId !== m.senderId || next.senderId === 'system' || isNaN(nextMs) || (nextMs - curMs) >= 300000;
            const senderObj = isSystem
              ? null
              : (isMine ? state.user : (state.users.find(u => u.id === m.senderId) || { name: m.senderName }));
            const isMediaCard = !isDeleted && (String(m.text || '').startsWith('__MEDIA__:'));
            let isBigEmoji = false;
            if (isMediaCard) {
              try { isBigEmoji = JSON.parse(String(m.text || '').slice(10)).type === 'bigEmoji'; } catch (_) {}
            }
            const dividerHtml = showDivider ? `<div class="msg-time-divider">${escapeHtml(formatTime(m.createdAt))}</div>` : '';

            if (isSystem) {
              return `${dividerHtml}
                <div class="msg-bubble" style="background:var(--primary-soft);color:var(--primary);align-self:center;max-width:92%;text-align:center;font-size:12.5px;font-weight:600;margin:6px 0;">
                  <div>${renderChatMessageBody(m)}</div>
                </div>`;
            }

            const fwdBtn = (isMediaCard && !state.chatSelectMode)
              ? `<button type="button" class="msg-quick-forward" onclick="event.stopPropagation();openForwardModal(['${m.id}'])" title="Forward"><svg width="15" height="15" viewBox="0 0 24 24" fill="currentColor"><path d="M14 9V5l7 7-7 7v-4.1c-5 0-8.5 1.6-11 5.1 1-5 4-10 11-11z"/></svg></button>`
              : '';

            const bubbleHtml = `
              <div id="chat-msg-${m.id}" class="msg-bubble ${isMine ? 'mine' : ''} ${isDeleted ? 'deleted' : ''} ${isBigEmoji ? 'big-emoji-bubble' : ''} ${isSelected ? 'msg-selected' : ''}"
                oncontextmenu="onMsgContextMenu(event, '${m.id}')" ontouchstart="onMsgTouchStart(event, '${m.id}')" ontouchmove="onMsgTouchMove(event)" ontouchend="onMsgTouchEnd()" ontouchcancel="onMsgTouchEnd()" onclick="onMsgBubbleClick(event, '${m.id}')">
                <div>${renderChatMessageBody(m)}</div>
              </div>`;

            const groupNameHtml = (!isMine && isFirstInGroup && activeRoom && activeRoom.type !== 'personal')
              ? `<div class="msg-group-sender">${escapeHtml(m.senderName)}</div>`
              : '';

            const seenHtml = (isMine && !isDeleted && isLastInGroup)
              ? `<div style="padding-right:4px;margin-bottom:4px;">${renderMessageSeenStatus(m, activeRoom)}</div>`
              : '';

            return `${dividerHtml}${groupNameHtml}
              <div class="msg-row ${isMine ? 'mine' : ''} ${isLastInGroup ? 'group-end' : ''}">
                ${!isMine ? `<div class="msg-avatar-slot">${(isLastInGroup && senderObj) ? `<span style="cursor:pointer;" ${senderObj.id && !state.chatSelectMode ? `onclick="openViewUserModal('${senderObj.id}')"` : ''}>${renderAvatar(senderObj, 28, 11)}</span>` : ''}</div>` : fwdBtn}
                ${bubbleHtml}
                ${!isMine ? fwdBtn : ''}
              </div>
              ${seenHtml}`;
          }).join('')}
          ${state.chatUpload ? `
            <div class="upload-progress-bubble" id="chat-upload-bubble">
              <div class="flex-between">
                <span>Uploading ${escapeHtml(state.chatUpload.type)}...</span>
                <span id="chat-upload-pct">${state.chatUpload.percent}%</span>
              </div>
              <div class="upload-progress-bar">
                <div class="upload-progress-fill" id="chat-upload-fill" style="width:${state.chatUpload.percent}%"></div>
              </div>
            </div>
          ` : ''}
        </div>
        <div id="chat-emoji-popover" class="emoji-popover hidden">
          ${[
            '😀','😁','😂','🤣','😊','😇','🥰','😍',
            '😘','😋','😜','🤔','🤩','🥳','😎','🤓',
            '😢','😭','😤','😡','😱','😴','🤒','🤗',
            '👍','👎','👏','🙌','🤝','🙏','💪','✌️',
            '❤️','🧡','💛','💚','💙','💜','🔥','✨',
            '🎉','✅','❌','⚠️','📌','📝','📦','🚚'
          ].map(em =>
            `<button type="button" class="emoji-btn" onclick="insertChatEmoji('${em}')">${em}</button>`
          ).join('')}
        </div>
        <div id="chat-reply-bar" class="chat-reply-bar ${state.replyToMsg ? '' : 'hidden'}">
          <div style="min-width:0;flex:1;">
            <div style="font-size:12px;font-weight:700;color:#2563eb;">↩ Replying to ${escapeHtml(state.replyToMsg ? state.replyToMsg.senderName : '')}</div>
            <div class="muted" style="font-size:12.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(state.replyToMsg ? state.replyToMsg.previewText : '')}</div>
          </div>
          <button type="button" class="btn btn-ghost btn-sm" onclick="cancelReplyToMsg()" title="Cancel Reply">✕</button>
        </div>
        ${state.chatSelectMode ? (() => {
          const selectedMsgs = roomMessages.filter(m => (state.selectedMsgIds || []).includes(m.id));
          const canForwardAny = selectedMsgs.some(m => String(m.text || '') !== '__DELETED__' && m.senderId !== 'system');
          const canDeleteAny = selectedMsgs.some(m => canDeleteChatMessage(m));
          return `
            <div class="chat-select-bar">
              <div class="flex" style="gap:8px;">
                <button type="button" class="btn btn-ghost btn-sm" onclick="exitMsgSelectMode()">✕</button>
                <strong>${selectedMsgs.length} selected</strong>
              </div>
              <div class="flex" style="gap:8px;">
                ${canForwardAny ? `<button type="button" class="btn btn-primary btn-sm" style="display:inline-flex;align-items:center;gap:6px;border-radius:10px;padding:7px 13px;" onclick="openForwardModal()"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 17 20 12 15 7"/><path d="M4 18v-2a4 4 0 0 1 4-4h12"/></svg> Forward</button>` : ''}
                ${canDeleteAny ? `<button type="button" class="btn btn-danger btn-sm" style="display:inline-flex;align-items:center;gap:6px;border-radius:10px;padding:7px 13px;" onclick="deleteSelectedMessages()"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg> Delete</button>` : ''}
              </div>
            </div>
          `;
        })() : `
        <form class="chat-input-bar" onsubmit="handleSendMessage(event)">
          <div id="chat-normal-input-wrap" class="flex" style="gap:4px;width:100%;align-items:center;">
            <button type="button" id="chat-plus-btn" class="chat-plus-btn" onclick="toggleChatPlusTray()" title="More (Location, Files)">
              <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
            </button>
            <div id="chat-tools-group" class="flex" style="gap:2px;">
              <button type="button" class="chat-icon-blue" onclick="document.getElementById('chat-camera-input').click()" title="Camera">
                <svg width="21" height="21" viewBox="0 0 24 24" fill="currentColor"><path d="M9 3L7.17 5H4a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-3.17L15 3H9zm3 15a5 5 0 1 1 0-10 5 5 0 0 1 0 10zm0-2.2a2.8 2.8 0 1 0 0-5.6 2.8 2.8 0 0 0 0 5.6z"/></svg>
              </button>
              <button type="button" class="chat-icon-blue" onclick="document.getElementById('chat-media-input').click()" title="Photo / Video">
                <svg width="21" height="21" viewBox="0 0 24 24" fill="currentColor"><path d="M21 19V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2zM8.5 13.5l2.5 3.01L14.5 12l4.5 6H5l3.5-4.5z"/></svg>
              </button>
              <button type="button" id="chat-voice-btn" class="chat-icon-blue" onclick="toggleVoiceRecording()" title="Voice Message">
                <svg width="21" height="21" viewBox="0 0 24 24" fill="currentColor"><path d="M12 14a3 3 0 0 0 3-3V5a3 3 0 0 0-6 0v6a3 3 0 0 0 3 3zm5.3-3a5.3 5.3 0 0 1-10.6 0H5a7 7 0 0 0 6 6.92V21h2v-3.08A7 7 0 0 0 19 11h-1.7z"/></svg>
              </button>
            </div>
            <input type="file" id="chat-camera-input" accept="image/*" capture="environment" class="hidden" onchange="handleChatMediaSelect(event)" />
            <input type="file" id="chat-media-input" accept="image/*,video/*" class="hidden" onchange="handleChatMediaSelect(event)" />
            <input type="file" id="chat-file-input" class="hidden" onchange="handleChatFileSelect(event)" />
            <button type="button" id="chat-tools-expand-btn" class="chat-icon-blue hidden" onclick="expandChatTools()" title="Show Tools" style="font-weight:800;font-size:18px;">&gt;</button>
            <div class="chat-msg-pill">
              <input type="text" id="chat-message-input" placeholder="Message" onfocus="onChatInputFocus()" oninput="onChatInputChange()" onblur="onChatInputBlur()" />
              <button type="button" class="chat-icon-blue" style="width:30px;height:30px;" onclick="toggleEmojiPicker()" title="Emoji">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="currentColor"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm-3.5 7.5a1.25 1.25 0 1 1 0 2.5 1.25 1.25 0 0 1 0-2.5zm7 0a1.25 1.25 0 1 1 0 2.5 1.25 1.25 0 0 1 0-2.5zM12 17.5c-2.33 0-4.31-1.46-5.11-3.5h10.22c-.8 2.04-2.78 3.5-5.11 3.5z"/></svg>
              </button>
            </div>
            <button type="button" id="chat-like-btn" class="chat-icon-blue"
              oncontextmenu="openQuickEmojiPicker(event)"
              onmousedown="startQuickEmojiHold(event)" onmouseup="releaseQuickEmojiHold(event)" onmouseleave="cancelQuickEmojiHold()"
              ontouchstart="startQuickEmojiHold(event)" ontouchend="releaseQuickEmojiHold(event)" ontouchcancel="cancelQuickEmojiHold()"
              title="Tap or Hold to grow & send • Right-click to change emotion">
              ${renderQuickEmojiIcon(getQuickEmoji())}
            </button>
            <button type="submit" id="chat-send-btn" class="chat-icon-blue hidden" title="Send">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="currentColor"><path d="M2.01 21L23 12 2.01 3 2 10l15 2-15 2z"/></svg>
            </button>
          </div>
          <div id="chat-voice-bar" class="voice-record-bar hidden">
            <button type="button" class="voice-trash-btn" onclick="cancelVoiceRecording()" title="Cancel recording">
              <svg width="20" height="20" viewBox="0 0 24 24" fill="currentColor"><path d="M6 19a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z"/></svg>
            </button>
            <div id="chat-voice-pill" class="voice-pill">
              <button type="button" id="chat-voice-pause-btn" class="voice-pause-btn" onclick="toggleVoicePause()" title="Pause / Resume">
                <svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor"><rect x="6" y="4" width="4" height="16" rx="1"/><rect x="14" y="4" width="4" height="16" rx="1"/></svg>
              </button>
              <div class="voice-dots">
                ${Array.from({ length: 22 }, (_, i) => `<span class="voice-dot" style="animation-delay:${(i % 6) * 0.14}s;"></span>`).join('')}
              </div>
              <span id="chat-voice-timer" class="voice-timer">0:00</span>
            </div>
            <button type="button" class="voice-send-btn" onclick="sendVoiceRecording()" title="Send voice message">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="currentColor"><path d="M2.01 21L23 12 2.01 3 2 10l15 2-15 2z"/></svg>
            </button>
          </div>
        </form>
        <div id="chat-plus-tray" class="chat-plus-tray hidden">
          <button type="button" class="chat-tray-item" onclick="sendChatLocation()">
            <span class="chat-tray-pill" style="color:#2563eb;">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="currentColor"><path d="M21 3L3 10.53v.98l6.84 2.65L12.48 21h.98L21 3z"/></svg>
            </span>
            <span>Location</span>
          </button>
          <button type="button" class="chat-tray-item" onclick="document.getElementById('chat-file-input').click()">
            <span class="chat-tray-pill" style="color:#9333ea;">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>
            </span>
            <span>Files</span>
          </button>
        </div>
        `}
      </div>
    </div>
  `;
}

function onChatInputFocus() {
  document.getElementById('chat-tools-group')?.classList.add('hidden');
  document.getElementById('chat-tools-expand-btn')?.classList.remove('hidden');
  setTimeout(() => { updateVisualViewportHeight(); scrollChatToBottom(); }, 120);
}

function onChatInputChange() {
  const inp = document.getElementById('chat-message-input');
  const sendBtn = document.getElementById('chat-send-btn');
  const likeBtn = document.getElementById('chat-like-btn');
  const hasText = Boolean(inp && inp.value.trim().length > 0);
  if (sendBtn) sendBtn.classList.toggle('hidden', !hasText);
  if (likeBtn) likeBtn.classList.toggle('hidden', hasText);
}

function toggleChatPlusTray(forceClose = false) {
  const tray = document.getElementById('chat-plus-tray');
  const btn = document.getElementById('chat-plus-btn');
  if (!tray) return;
  const open = forceClose ? false : tray.classList.contains('hidden');
  tray.classList.toggle('hidden', !open);
  if (btn) {
    btn.innerHTML = open
      ? '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.8" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>'
      : '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>';
  }
}

function getQuickEmoji() {
  const uid = state.user ? state.user.id : 'default';
  try {
    return localStorage.getItem('sc_quick_emoji_' + uid) || '👍';
  } catch (e) { return '👍'; }
}

function setQuickEmoji(em) {
  const uid = state.user ? state.user.id : 'default';
  try { localStorage.setItem('sc_quick_emoji_' + uid, em); } catch (e) {}
  const btn = document.getElementById('chat-like-btn');
  if (btn) btn.innerHTML = renderQuickEmojiIcon(em);
  closeQuickEmojiPicker();
}

function renderQuickEmojiIcon(em) {
  if (!em || em === '👍') {
    return '<svg width="22" height="22" viewBox="0 0 24 24" fill="currentColor"><path d="M1 21h4V9H1v12zm22-11c0-1.1-.9-2-2-2h-6.31l.95-4.57.03-.32c0-.41-.17-.79-.44-1.06L14.17 1 7.59 7.59C7.22 7.95 7 8.45 7 9v10c0 1.1.9 2 2 2h9c.83 0 1.54-.5 1.84-1.22l3.02-7.05c.09-.23.14-.47.14-.73v-2z"/></svg>';
  }
  return `<span style="font-size:21px;line-height:1;display:inline-flex;align-items:center;justify-content:center;">${escapeHtml(em)}</span>`;
}

function closeQuickEmojiPicker() {
  const el = document.getElementById('quick-emoji-picker');
  if (el) el.remove();
  document.removeEventListener('click', closeQuickEmojiPicker);
}

function openQuickEmojiPicker(e) {
  e.preventDefault();
  e.stopPropagation();
  cancelQuickEmojiHold();
  closeQuickEmojiPicker();
  const current = getQuickEmoji();
  const options = ['👍','❤️','😂','😍','🥰','😮','😢','😡','🔥','🎉','👏','🙏','💯','🤝','✨','💪','🥳','😎'];
  const picker = document.createElement('div');
  picker.id = 'quick-emoji-picker';
  picker.className = 'quick-emoji-picker';
  picker.innerHTML = options.map(em => `
    <button type="button" class="quick-emoji-opt ${em === current ? 'active' : ''}" onclick="setQuickEmoji('${em}')">${em}</button>
  `).join('');
  picker.addEventListener('click', ev => ev.stopPropagation());
  document.body.appendChild(picker);

  const rect = picker.getBoundingClientRect();
  const left = Math.min(e.clientX - rect.width + 24, window.innerWidth - rect.width - 10);
  const top = Math.max(10, e.clientY - rect.height - 12);
  picker.style.left = Math.max(10, left) + 'px';
  picker.style.top = top + 'px';
  setTimeout(() => document.addEventListener('click', closeQuickEmojiPicker), 10);
}

let _qHoldTimer = null;
let _qHoldStart = 0;
let _qHoldScale = 1;
let _qHoldActive = false;

function startQuickEmojiHold(e) {
  if (e.type === 'mousedown' && e.button !== 0) return;
  if (e.type === 'touchstart') e.preventDefault();
  cancelQuickEmojiHold();
  const btn = document.getElementById('chat-like-btn');
  if (!btn) return;
  _qHoldActive = true;
  _qHoldStart = Date.now();
  _qHoldScale = 1;

  const em = getQuickEmoji();
  const rect = btn.getBoundingClientRect();
  const floater = document.createElement('div');
  floater.id = 'quick-emoji-floater';
  floater.textContent = em;
  floater.style.cssText = `position:fixed;left:${rect.left + rect.width / 2}px;top:${rect.top - 10}px;transform:translate(-50%, -100%) scale(1);font-size:28px;line-height:1;pointer-events:none;z-index:10001;transform-origin:center bottom;filter:drop-shadow(0 6px 12px rgba(0,0,0,0.18));`;
  document.body.appendChild(floater);

  _qHoldTimer = setInterval(() => {
    if (!_qHoldActive) return;
    const elapsed = Date.now() - _qHoldStart;
    _qHoldScale = Math.min(2.8, 1 + (elapsed / 1300) * 1.8);
    const wobble = Math.sin(elapsed / 55) * (elapsed > 220 ? 5 : 0);
    floater.style.transform = `translate(-50%, -100%) scale(${_qHoldScale.toFixed(2)}) rotate(${wobble.toFixed(1)}deg)`;
    btn.style.transform = `scale(${Math.min(1.35, 1 + (elapsed / 1300) * 0.35).toFixed(2)})`;
  }, 30);
}

function cancelQuickEmojiHold() {
  _qHoldActive = false;
  clearInterval(_qHoldTimer);
  _qHoldTimer = null;
  const floater = document.getElementById('quick-emoji-floater');
  if (floater) floater.remove();
  const btn = document.getElementById('chat-like-btn');
  if (btn) btn.style.transform = '';
}

function releaseQuickEmojiHold(e) {
  if (!_qHoldActive) return;
  if (e && e.type === 'mouseup' && e.button !== 0) return;
  const elapsed = Date.now() - _qHoldStart;
  const finalScale = _qHoldScale;
  _qHoldActive = false;
  clearInterval(_qHoldTimer);
  _qHoldTimer = null;

  const btn = document.getElementById('chat-like-btn');
  if (btn) btn.style.transform = '';

  const floater = document.getElementById('quick-emoji-floater');
  if (floater) {
    floater.style.setProperty('--qscale', String(finalScale.toFixed(2)));
    floater.style.animation = 'quickEmojiFlyOut 0.34s ease-out forwards';
    setTimeout(() => floater.remove(), 350);
  }

  const em = getQuickEmoji();
  if (elapsed >= 250) {
    const px = Math.round(28 * Math.min(2.6, Math.max(1.35, finalScale)));
    sendQuickThumbsUp(em, px);
  } else {
    sendQuickThumbsUp(em, 0);
  }
}

async function sendQuickThumbsUp(emoji = '', bigSizePx = 0) {
  if (!state.activeRoomId) return;
  const em = emoji || getQuickEmoji();
  const textPayload = bigSizePx > 0
    ? '__MEDIA__:' + JSON.stringify({ type: 'bigEmoji', emoji: em, size: bigSizePx })
    : em;
  const res = await apiRequest('sendMessage', {
    companyId: state.user.companyId,
    roomId: state.activeRoomId,
    senderId: state.user.id,
    senderName: state.user.name,
    senderRole: state.user.role,
    text: textPayload
  });
  if (res.ok && res.message) {
    state.messages.push(res.message);
    state._forceScrollBottom = true;
    renderCurrentPage();
  }
}

async function sendChatLocation() {
  toggleChatPlusTray(true);
  if (!state.activeRoomId) return;
  try {
    showToast('Getting GPS location...', 'info');
    const gps = await getCurrentGpsPosition();
    const payloadText = '__MEDIA__:' + JSON.stringify({ type: 'location', lat: gps.lat, lng: gps.lng });
    const res = await apiRequest('sendMessage', {
      companyId: state.user.companyId,
      roomId: state.activeRoomId,
      senderId: state.user.id,
      senderName: state.user.name,
      senderRole: state.user.role,
      text: payloadText
    });
    if (res.ok && res.message) {
      state.messages.push(res.message);
      state._forceScrollBottom = true;
      renderCurrentPage();
    }
  } catch (err) {
    showToast(err.message || 'Could not get GPS location.', 'error');
  }
}

function handleChatFileSelect(e) {
  toggleChatPlusTray(true);
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  e.target.value = '';
  const sizeLabel = file.size >= 1024 * 1024
    ? (file.size / (1024 * 1024)).toFixed(1) + ' MB'
    : Math.max(1, Math.round(file.size / 1024)) + ' KB';
  const reader = new FileReader();
  reader.onload = () => {
    sendMediaMessage('file', reader.result, sizeLabel, file.name, file.type || 'application/octet-stream');
  };
  reader.readAsDataURL(file);
}

function onChatInputBlur() {
  setTimeout(() => {
    const inp = document.getElementById('chat-message-input');
    if (inp && inp.value.trim().length === 0 && document.activeElement !== inp) {
      expandChatTools();
    }
  }, 150);
}

function expandChatTools() {
  document.getElementById('chat-tools-group')?.classList.remove('hidden');
  document.getElementById('chat-tools-expand-btn')?.classList.add('hidden');
}

function updateVisualViewportHeight() {
  const h = window.visualViewport ? window.visualViewport.height : window.innerHeight;
  document.documentElement.style.setProperty('--vvh', h + 'px');
  if (document.body.classList.contains('mobile-chat-fullscreen')) {
    window.scrollTo(0, 0);
  }
}

if (window.visualViewport) {
  window.visualViewport.addEventListener('resize', updateVisualViewportHeight);
  window.visualViewport.addEventListener('scroll', updateVisualViewportHeight);
}
window.addEventListener('resize', updateVisualViewportHeight);

function selectChatRoom(roomId) {
  state.activeRoomId = roomId;
  state.mobileChatOpen = true;
  state._forceScrollBottom = true;
  markCurrentRoomSeen();
  renderCurrentPage();
}

function backToChatList() {
  state.mobileChatOpen = false;
  renderCurrentPage();
}

function filterChatSearch(val) {
  state.chatSearch = val;
  renderCurrentPage();
  const inp = document.getElementById('chat-user-search');
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}

async function startDirectChatWithUser(userId) {
  const target = state.users.find(u => u.id === userId);
  if (!target) return;
  const existing = state.chatRooms.find(r => {
    if (r.type !== 'personal') return false;
    try {
      const m = JSON.parse(r.membersJson || '[]');
      return m.includes(state.user.id) && m.includes(userId);
    } catch (e) { return false; }
  });
  if (existing) {
    state.activeRoomId = existing.id;
    state.mobileChatOpen = true;
    state.chatSearch = '';
    renderCurrentPage();
    return;
  }
  const res = await apiRequest('createChatRoom', {
    companyId: state.user.companyId,
    name: target.name,
    type: 'personal',
    department: '',
    members: [state.user.id, userId],
    createdBy: state.user.name
  });
  if (res.ok) {
    state.chatRooms.push(res.room);
    state.activeRoomId = res.room.id;
    state.mobileChatOpen = true;
    state.chatSearch = '';
    renderCurrentPage();
  }
}

function isUserOnline(u) {
  if (!u) return false;
  if (state.user && u.id === state.user.id) return true;
  if (!u.lastActiveAt) return false;
  const ms = new Date(u.lastActiveAt).getTime();
  return !isNaN(ms) && (Date.now() - ms) <= 35000;
}

function renderOnlineDot(u) {
  if (!isUserOnline(u)) return '';
  return `<span title="Online" style="display:inline-block;width:13px;height:13px;border-radius:50%;background:#2563eb;border:2px solid #ffffff;box-shadow:0 0 0 2px #93c5fd;flex-shrink:0;"></span>`;
}

function renderMessageSeenStatus(m, room) {
  let seen = [];
  try { seen = JSON.parse(m.seenByJson || '[]'); } catch (e) { seen = []; }
  const others = seen.filter(s => s.userId !== state.user.id);
  if (others.length === 0) {
    return `<div style="font-size:10px;opacity:0.75;text-align:right;margin-top:4px;">✓ Sent</div>`;
  }
  const latest = others[others.length - 1];
  const label = room && room.type !== 'personal'
    ? `✓✓ Seen by ${others.map(o => escapeHtml(o.name)).join(', ')}`
    : `✓✓ Seen`;
  return `<div title="Seen: ${escapeHtml(formatTime(latest.at))}" style="font-size:10px;opacity:0.9;text-align:right;margin-top:4px;font-weight:600;">${label}</div>`;
}

async function markCurrentRoomSeen() {
  if (!state.user || state.currentPage !== 'chat' || !state.activeRoomId) return;
  if (window.innerWidth <= 860 && !state.mobileChatOpen) return;
  const unseen = state.messages.filter(m => {
    if (m.roomId !== state.activeRoomId || m.senderId === state.user.id || m.senderId === 'system') return false;
    try {
      const seen = JSON.parse(m.seenByJson || '[]');
      return !seen.some(s => s.userId === state.user.id);
    } catch (e) { return true; }
  });
  if (unseen.length === 0) return;

  const now = new Date().toISOString();
  unseen.forEach(m => {
    let seen = [];
    try { seen = JSON.parse(m.seenByJson || '[]'); } catch (e) { seen = []; }
    if (!seen.some(s => s.userId === state.user.id)) {
      seen.push({ userId: state.user.id, name: state.user.name, at: now });
      m.seenByJson = JSON.stringify(seen);
    }
  });
  saveLocalCache();
  const totalUnread = state.messages.filter(m => {
    if (m.senderId === state.user.id || m.senderId === 'system') return false;
    try {
      const seen = JSON.parse(m.seenByJson || '[]');
      return !seen.some(s => s.userId === state.user.id);
    } catch (e) { return true; }
  }).length;
  state.unreadChat = totalUnread;
  const navBadge = document.getElementById('badge-chat');
  if (navBadge) {
    navBadge.textContent = totalUnread;
    navBadge.classList.toggle('hidden', totalUnread === 0);
  }
  try {
    await apiRequest('markMessagesSeen', {
      companyId: state.user.companyId,
      roomId: state.activeRoomId,
      userId: state.user.id,
      userName: state.user.name
    });
  } catch (e) {}
}

function scrollChatToBottom(moveScroll = true) {
  if (moveScroll && !state.chatSelectMode) {
    const box = document.getElementById('chat-messages-box');
    if (box) box.scrollTop = box.scrollHeight;
  }
  markCurrentRoomSeen();
  document.querySelectorAll('audio[data-drive-url]').forEach(el => {
    const u = el.getAttribute('data-drive-url') || '';
    if (u.includes('drive.google.com') && !(window._localMediaCache && window._localMediaCache[u])) {
      loadDriveAudioFallback(el, u);
    }
  });
}

function getReplyPreviewText(m) {
  if (!m) return '';
  const raw = String(m.text || '');
  if (raw === '__DELETED__') return 'Deleted file';
  if (raw.startsWith('__MEDIA__:')) {
    try {
      const md = JSON.parse(raw.slice(10));
      if (md.type === 'image') return '📷 Photo';
      if (md.type === 'video') return '🎥 Video';
      if (md.type === 'voice') return '🎤 Voice message';
      if (md.type === 'file') return '📎 ' + (md.fileName || 'File');
      if (md.type === 'location') return '📍 Location';
      if (md.type === 'bigEmoji') return md.emoji || '👍';
      if (md.type === 'reply') return md.text || 'Message';
    } catch (e) {}
  }
  return raw;
}

function updateReplyBarUi() {
  const bar = document.getElementById('chat-reply-bar');
  if (!bar) return;
  if (!state.replyToMsg) {
    bar.classList.add('hidden');
    return;
  }
  bar.classList.remove('hidden');
  bar.innerHTML = `
    <div style="min-width:0;flex:1;">
      <div style="font-size:12px;font-weight:700;color:#2563eb;">↩ Replying to ${escapeHtml(state.replyToMsg.senderName)}</div>
      <div class="muted" style="font-size:12.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(state.replyToMsg.previewText)}</div>
    </div>
    <button type="button" class="btn btn-ghost btn-sm" onclick="cancelReplyToMsg()" title="Cancel Reply">✕</button>
  `;
}

function replyToMessage(msgId) {
  const m = state.messages.find(x => x.id === msgId);
  if (!m || String(m.text || '') === '__DELETED__') return;
  state.replyToMsg = {
    id: m.id,
    senderName: m.senderName || 'User',
    previewText: getReplyPreviewText(m).slice(0, 120)
  };
  updateReplyBarUi();
  const inp = document.getElementById('chat-message-input');
  if (inp) inp.focus();
}

function cancelReplyToMsg() {
  state.replyToMsg = null;
  updateReplyBarUi();
}

function scrollToChatMsg(msgId) {
  const el = document.getElementById('chat-msg-' + msgId);
  if (!el) return;
  el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  el.classList.add('msg-flash');
  setTimeout(() => el.classList.remove('msg-flash'), 1400);
}

function renderChatMessageBody(m) {
  const raw = String(m.text || '');
  if (raw === '__DELETED__') {
    return '<span class="msg-deleted-label">🚫 Deleted file</span>';
  }
  if (raw.startsWith('__MEDIA__:')) {
    try {
      const media = JSON.parse(raw.slice(10));
      const quoteHtml = media.replyTo ? `
        <div class="msg-reply-quote" onclick="event.stopPropagation();scrollToChatMsg('${escapeHtml(media.replyTo.id || '')}')">
          <div style="font-weight:700;font-size:11.5px;">↩ ${escapeHtml(media.replyTo.senderName || 'User')}</div>
          <div style="opacity:0.85;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(media.replyTo.previewText || '')}</div>
        </div>
      ` : '';
      if (media.type === 'reply') {
        return `${quoteHtml}<div>${escapeHtml(media.text || '')}</div>`;
      }
      const cap = media.caption ? `<div style="margin-bottom:4px;">${escapeHtml(media.caption)}</div>` : '';
      const rawUrl = media.url || media.data || '';
      const src = (window._localMediaCache && window._localMediaCache[rawUrl]) || rawUrl;
      if (media.type === 'image') {
        return `${quoteHtml}${cap}<img src="${src}" class="chat-media-img" alt="Image" onclick="openMediaFullModal('image','${src}')" />`;
      }
      if (media.type === 'video') {
        const localSrc = window._localMediaCache && window._localMediaCache[rawUrl];
        const kind = localSrc ? 'video' : (media.previewUrl ? 'iframe' : 'video');
        const playUrl = localSrc || media.previewUrl || src;
        const driveIdMatch = String(media.previewUrl || rawUrl).match(/\/d\/([a-zA-Z0-9_-]+)|[?&]id=([a-zA-Z0-9_-]+)/);
        const driveId = driveIdMatch ? (driveIdMatch[1] || driveIdMatch[2]) : '';
        const thumbUrl = driveId ? `https://drive.google.com/thumbnail?id=${driveId}&sz=w600` : '';
        return `${cap}<div onclick="openMediaFullModal('${kind}','${playUrl}')" style="position:relative;width:240px;max-width:100%;height:150px;border-radius:10px;overflow:hidden;background:#0f172a;cursor:pointer;margin-top:4px;display:flex;align-items:center;justify-content:center;">
          ${thumbUrl ? `<img src="${thumbUrl}" style="width:100%;height:100%;object-fit:cover;opacity:0.85;" onerror="this.style.display='none'" />` : (localSrc ? `<video src="${localSrc}#t=0.5" preload="metadata" muted style="width:100%;height:100%;object-fit:cover;opacity:0.85;pointer-events:none;"></video>` : '')}
          <div style="position:absolute;width:48px;height:48px;border-radius:50%;background:rgba(15,23,42,0.78);color:#fff;display:flex;align-items:center;justify-content:center;font-size:20px;box-shadow:0 4px 12px rgba(0,0,0,0.35);">▶</div>
        </div>`;
      }
      if (media.type === 'voice') {
        const localSrc = window._localMediaCache && window._localMediaCache[rawUrl];
        const audioSrc = localSrc || src;
        return `<audio src="${audioSrc}" data-drive-url="${escapeHtml(rawUrl)}" class="chat-media-audio" controls preload="metadata" onerror="loadDriveAudioFallback(this, '${rawUrl}')"></audio>`;
      }
      if (media.type === 'file') {
        const fileLink = media.previewUrl || src;
        const sizeBadge = media.fileSize ? `<span style="font-size:11px;opacity:0.75;margin-left:4px;">(${escapeHtml(media.fileSize)})</span>` : '';
        return `<a href="${escapeHtml(fileLink)}" target="_blank" rel="noopener" style="display:flex;align-items:center;gap:10px;padding:8px 10px;border-radius:10px;background:rgba(15,23,42,0.12);color:inherit;text-decoration:none;margin-top:4px;">
          <span style="font-size:20px;">📎</span>
          <span style="min-width:0;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600;">${escapeHtml(media.fileName || 'Attached File')}${sizeBadge}</span>
          <span style="font-size:12px;opacity:0.85;flex-shrink:0;">Open ↗</span>
        </a>`;
      }
      if (media.type === 'location') {
        return renderMiniGoogleMap(media.lat, media.lng, `Location (${Number(media.lat).toFixed(5)}, ${Number(media.lng).toFixed(5)})`, 160);
      }
      if (media.type === 'bigEmoji') {
        const sz = Math.min(76, Math.max(32, Number(media.size) || 48));
        return `<span style="font-size:${sz}px;line-height:1.1;display:inline-block;user-select:none;">${escapeHtml(media.emoji || '👍')}</span>`;
      }
    } catch (e) {}
  }
  return escapeHtml(raw);
}

let _msgHoldTimer = null;
let _msgHoldStart = { x: 0, y: 0 };
let _suppressMsgClick = false;

function canDeleteChatMessage(m) {
  if (!m || !state.user) return false;
  if (m.senderId !== state.user.id || m.senderId === 'system') return false;
  if (String(m.text || '') === '__DELETED__') return false;
  const createdMs = new Date(m.createdAt).getTime();
  if (isNaN(createdMs)) return false;
  return (Date.now() - createdMs) <= 24 * 60 * 60 * 1000;
}

function onMsgContextMenu(e, msgId) {
  e.preventDefault();
  e.stopPropagation();
  openMsgContextMenu(e.clientX, e.clientY, msgId);
}

function onMsgTouchStart(e, msgId) {
  if (!e.touches || e.touches.length !== 1) return;
  const t = e.touches[0];
  _msgHoldStart = { x: t.clientX, y: t.clientY };
  clearTimeout(_msgHoldTimer);
  _msgHoldTimer = setTimeout(() => {
    _suppressMsgClick = true;
    if (navigator.vibrate) { try { navigator.vibrate(25); } catch (_) {} }
    openMsgContextMenu(_msgHoldStart.x, _msgHoldStart.y, msgId);
  }, 450);
}

function onMsgTouchMove(e) {
  if (!_msgHoldTimer || !e.touches || !e.touches[0]) return;
  const dx = Math.abs(e.touches[0].clientX - _msgHoldStart.x);
  const dy = Math.abs(e.touches[0].clientY - _msgHoldStart.y);
  if (dx > 12 || dy > 12) {
    clearTimeout(_msgHoldTimer);
    _msgHoldTimer = null;
  }
}

function onMsgTouchEnd() {
  clearTimeout(_msgHoldTimer);
  _msgHoldTimer = null;
}

function onMsgBubbleClick(e, msgId) {
  if (_suppressMsgClick) {
    _suppressMsgClick = false;
    e.preventDefault();
    e.stopPropagation();
    return;
  }
  if (state.chatSelectMode) {
    e.preventDefault();
    e.stopPropagation();
    toggleMsgSelection(msgId);
  }
}

function closeMsgContextMenu() {
  const existing = document.getElementById('chat-msg-context-menu');
  if (existing) existing.remove();
  document.removeEventListener('click', closeMsgContextMenu);
  document.removeEventListener('keydown', _onCtxEsc);
}

function _onCtxEsc(e) {
  if (e.key === 'Escape') closeMsgContextMenu();
}

function openMsgContextMenu(x, y, msgId) {
  closeMsgContextMenu();
  const msg = state.messages.find(m => m.id === msgId);
  if (!msg || msg.senderId === 'system') return;
  const isDeleted = String(msg.text || '') === '__DELETED__';
  const allowDelete = canDeleteChatMessage(msg);

  const menu = document.createElement('div');
  menu.id = 'chat-msg-context-menu';
  menu.className = 'chat-context-menu';
  menu.innerHTML = `
    ${!isDeleted ? `<button type="button" class="chat-context-item" onclick="closeMsgContextMenu();replyToMessage('${msg.id}')">
      <span class="chat-context-icon"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 17 4 12 9 7"/><path d="M20 18v-2a4 4 0 0 0-4-4H4"/></svg></span>
      <span>Reply</span>
    </button>` : ''}
    ${!isDeleted ? `<button type="button" class="chat-context-item" onclick="closeMsgContextMenu();openForwardModal(['${msg.id}'])">
      <span class="chat-context-icon"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 17 20 12 15 7"/><path d="M4 18v-2a4 4 0 0 1 4-4h12"/></svg></span>
      <span>Forward</span>
    </button>` : ''}
    <button type="button" class="chat-context-item" onclick="closeMsgContextMenu();enterMsgSelectMode('${msg.id}')">
      <span class="chat-context-icon select"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="4"/><polyline points="9 12 11.5 14.5 16 9.5"/></svg></span>
      <span>Select</span>
    </button>
    ${allowDelete ? `<div class="chat-context-divider"></div><button type="button" class="chat-context-item danger" onclick="closeMsgContextMenu();deleteSelectedMessages(['${msg.id}'])">
      <span class="chat-context-icon"><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg></span>
      <span>Delete</span>
    </button>` : ''}
  `;
  menu.addEventListener('click', ev => ev.stopPropagation());
  document.body.appendChild(menu);

  const rect = menu.getBoundingClientRect();
  const left = Math.min(x, window.innerWidth - rect.width - 10);
  const top = Math.min(y, window.innerHeight - rect.height - 10);
  menu.style.left = Math.max(10, left) + 'px';
  menu.style.top = Math.max(10, top) + 'px';

  setTimeout(() => {
    document.addEventListener('click', closeMsgContextMenu);
    document.addEventListener('keydown', _onCtxEsc);
  }, 10);
}

function enterMsgSelectMode(msgId) {
  const box = document.getElementById('chat-messages-box');
  const prevScroll = box ? box.scrollTop : null;
  state.chatSelectMode = true;
  state.selectedMsgIds = msgId ? [msgId] : [];
  renderCurrentPage();
  if (prevScroll !== null) {
    const newBox = document.getElementById('chat-messages-box');
    if (newBox) newBox.scrollTop = prevScroll;
  }
}

function toggleMsgSelection(msgId) {
  const box = document.getElementById('chat-messages-box');
  const prevScroll = box ? box.scrollTop : null;
  const list = Array.isArray(state.selectedMsgIds) ? [...state.selectedMsgIds] : [];
  const idx = list.indexOf(msgId);
  if (idx >= 0) list.splice(idx, 1);
  else list.push(msgId);
  state.selectedMsgIds = list;
  renderCurrentPage();
  if (prevScroll !== null) {
    const newBox = document.getElementById('chat-messages-box');
    if (newBox) newBox.scrollTop = prevScroll;
  }
}

function exitMsgSelectMode() {
  const box = document.getElementById('chat-messages-box');
  const prevScroll = box ? box.scrollTop : null;
  state.chatSelectMode = false;
  state.selectedMsgIds = [];
  renderCurrentPage();
  if (prevScroll !== null) {
    const newBox = document.getElementById('chat-messages-box');
    if (newBox) newBox.scrollTop = prevScroll;
  }
}

function deleteSelectedMessages(overrideIds) {
  const targetIds = Array.isArray(overrideIds) ? overrideIds : (state.selectedMsgIds || []);
  const deletable = targetIds.filter(id => canDeleteChatMessage(state.messages.find(m => m.id === id)));
  if (deletable.length === 0) {
    showToast('Only your own messages under 24 hours can be deleted.', 'error');
    return;
  }
  window._pendingConfirmDeleteIds = deletable;
  const count = deletable.length;
  openModal('Confirm Delete', `
    <div style="text-align:center;padding:8px 4px 4px;">
      <div style="width:56px;height:56px;border-radius:50%;background:#fef2f2;color:#dc2626;display:inline-flex;align-items:center;justify-content:center;margin-bottom:12px;border:1px solid #fecaca;">
        <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>
      </div>
      <div style="font-size:17px;font-weight:700;color:var(--text);margin-bottom:6px;">
        Delete ${count === 1 ? 'this message' : `${count} messages`}?
      </div>
      <p class="muted" style="font-size:13.5px;line-height:1.5;margin-bottom:18px;">
        ${count === 1 ? 'This message' : `These ${count} messages`} will be changed to <strong>Deleted file</strong> for everyone in this chat. This action cannot be undone.
      </p>
      <div class="flex" style="gap:10px;justify-content:center;">
        <button type="button" class="btn btn-secondary" style="flex:1;border-radius:10px;padding:10px 14px;" onclick="closeModal()">Cancel</button>
        <button type="button" class="btn btn-danger" style="flex:1;border-radius:10px;padding:10px 14px;display:inline-flex;align-items:center;justify-content:center;gap:6px;" onclick="confirmDeleteSelectedMessages()">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>
          Delete
        </button>
      </div>
    </div>
  `);
}

async function confirmDeleteSelectedMessages() {
  const deletable = window._pendingConfirmDeleteIds || [];
  window._pendingConfirmDeleteIds = [];
  closeModal();
  if (deletable.length === 0) return;

  if (!state._pendingDeletedIds) state._pendingDeletedIds = new Set();
  deletable.forEach(id => {
    state._pendingDeletedIds.add(id);
    const m = state.messages.find(x => x.id === id);
    if (m) m.text = '__DELETED__';
  });
  state.chatSelectMode = false;
  state.selectedMsgIds = [];
  saveLocalCache();
  renderCurrentPage();

  const res = await apiRequest('deleteMessages', {
    companyId: state.user.companyId,
    userId: state.user.id,
    messageIds: deletable
  });
  if (!res.ok) {
    deletable.forEach(id => state._pendingDeletedIds.delete(id));
    showToast(res.error || 'Could not delete message.', 'error');
    syncFromBackend(false, 'chat');
  } else {
    showToast('Deleted successfully.');
  }
}

function openForwardModal(overrideIds) {
  const ids = (Array.isArray(overrideIds) ? overrideIds : (state.selectedMsgIds || []))
    .filter(id => {
      const m = state.messages.find(x => x.id === id);
      return m && m.senderId !== 'system' && String(m.text || '') !== '__DELETED__';
    });
  if (ids.length === 0) {
    showToast('Select at least one valid message to forward.', 'error');
    return;
  }
  window._pendingForwardIds = ids;
  const generalRoom = state.chatRooms.find(r => r.type === 'department' && r.name === '#general');
  const peers = state.users.filter(u => u.id !== state.user.id);
  openModal(`Forward ${ids.length > 1 ? ids.length + ' Messages' : 'Message'}`, `
    <input type="text" id="forward-search-input" placeholder="Search name..." oninput="filterForwardList(this.value)" style="width:100%;padding:10px 14px;border:1px solid var(--border);border-radius:10px;margin-bottom:10px;font-size:14px;outline:none;background:var(--surface-alt);" />
    <div id="forward-targets-list" style="display:flex;flex-direction:column;gap:8px;max-height:55vh;overflow-y:auto;">
      ${generalRoom ? `
        <button type="button" class="chat-room-btn forward-target-item" data-name="#general general" onclick="executeForwardToRoom('${generalRoom.id}', '')" style="padding:10px 12px;border:1px solid var(--border);border-radius:10px;">
          <span class="flex" style="gap:10px;"><div class="avatar" style="width:36px;height:36px;background:#e2e8f0;color:#475569;">#</div><strong>#general</strong></span>
          <span class="btn btn-primary btn-sm">Send</span>
        </button>
      ` : ''}
      ${peers.map(u => {
        const dm = state.chatRooms.find(r => {
          if (r.type !== 'personal') return false;
          try { const mem = JSON.parse(r.membersJson || '[]'); return mem.includes(state.user.id) && mem.includes(u.id); } catch (_) { return false; }
        });
        return `
          <button type="button" class="chat-room-btn forward-target-item" data-name="${escapeHtml((u.name || '').toLowerCase())}" onclick="executeForwardToRoom('${dm ? dm.id : ''}', '${u.id}')" style="padding:10px 12px;border:1px solid var(--border);border-radius:10px;">
            <span class="flex" style="gap:10px;">${renderAvatar(u, 36, 14)}<strong>${escapeHtml(u.name)}</strong>${renderOnlineDot(u)}</span>
            <span class="btn btn-primary btn-sm">Send</span>
          </button>
        `;
      }).join('')}
    </div>
  `);
}

function filterForwardList(query) {
  const q = String(query || '').trim().toLowerCase();
  document.querySelectorAll('#forward-targets-list .forward-target-item').forEach(el => {
    const name = el.getAttribute('data-name') || '';
    el.style.display = (!q || name.includes(q)) ? '' : 'none';
  });
}

async function executeForwardToRoom(targetRoomId, targetUserId) {
  const ids = window._pendingForwardIds || [];
  if (ids.length === 0) return;
  let roomId = targetRoomId;
  if (!roomId && targetUserId) {
    const target = state.users.find(u => u.id === targetUserId);
    const roomRes = await apiRequest('createChatRoom', {
      companyId: state.user.companyId,
      name: target ? target.name : 'Direct',
      type: 'personal',
      department: '',
      members: [state.user.id, targetUserId],
      createdBy: state.user.name
    });
    if (!roomRes.ok) {
      showToast(roomRes.error || 'Could not open chat.', 'error');
      return;
    }
    state.chatRooms.push(roomRes.room);
    roomId = roomRes.room.id;
  }
  if (!roomId) return;

  closeModal();
  let res = await apiRequest('forwardMessages', {
    companyId: state.user.companyId,
    targetRoomId: roomId,
    senderId: state.user.id,
    senderName: state.user.name,
    senderRole: state.user.role || '',
    messageIds: ids
  });

  if (!res.ok && String(res.error || '').includes('Unknown action')) {
    const sent = [];
    for (const id of ids) {
      const src = state.messages.find(m => m.id === id);
      if (src && src.senderId !== 'system' && String(src.text || '') !== '__DELETED__') {
        const sRes = await apiRequest('sendMessage', {
          companyId: state.user.companyId,
          roomId: roomId,
          senderId: state.user.id,
          senderName: state.user.name,
          senderRole: state.user.role || '',
          text: src.text
        });
        if (sRes.ok && sRes.message) sent.push(sRes.message);
      }
    }
    res = sent.length > 0 ? { ok: true, messages: sent } : { ok: false, error: 'Forward failed.' };
  }

  if (res.ok && Array.isArray(res.messages)) {
    state.messages.push(...res.messages);
    state.chatSelectMode = false;
    state.selectedMsgIds = [];
    window._pendingForwardIds = [];
    renderCurrentPage();
    showToast('Forwarded successfully.');
  } else {
    showToast(res.error || 'Forward failed.', 'error');
  }
}

function closeMediaLightbox() {
  const ov = document.getElementById('media-lightbox-overlay');
  if (ov) {
    ov.querySelectorAll('video').forEach(v => { try { v.pause(); v.src = ''; } catch (e) {} });
    ov.querySelectorAll('iframe').forEach(f => { try { f.src = 'about:blank'; } catch (e) {} });
    ov.remove();
  }
  document.removeEventListener('keydown', _onLightboxEsc);
}

function _onLightboxEsc(e) {
  if (e.key === 'Escape') closeMediaLightbox();
}

function openMediaFullModal(kind, url) {
  if (state.chatSelectMode) return;
  closeMediaLightbox();

  const overlay = document.createElement('div');
  overlay.id = 'media-lightbox-overlay';
  overlay.style.cssText = 'position:fixed;inset:0;z-index:10000;background:rgba(0,0,0,0.92);display:flex;align-items:center;justify-content:center;padding:12px;touch-action:none;';

  const closeBtn = `<button type="button" onclick="closeMediaLightbox()" aria-label="Close" style="position:fixed;top:14px;right:14px;z-index:10002;width:38px;height:38px;border-radius:50%;border:none;background:rgba(255,255,255,0.18);color:#fff;font-size:20px;line-height:1;cursor:pointer;display:flex;align-items:center;justify-content:center;">✕</button>`;

  const makeVideoDownloadBtn = (dlUrl) => `<button type="button" onclick="downloadLightboxVideo('${escapeHtml(dlUrl)}')" aria-label="Download Video" title="Download Video" style="position:fixed;top:14px;right:62px;z-index:10002;width:38px;height:38px;border-radius:50%;border:none;background:rgba(255,255,255,0.18);color:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg></button>`;

  if (kind === 'image') {
    overlay.innerHTML = `${closeBtn}<img id="full-zoom-img" src="${url}" draggable="false" style="max-width:96vw;max-height:92vh;object-fit:contain;border-radius:6px;transform:translate(0px,0px) scale(1);transform-origin:center center;touch-action:none;user-select:none;cursor:grab;" />`;
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) closeMediaLightbox();
    });
    document.body.appendChild(overlay);
    document.addEventListener('keydown', _onLightboxEsc);
    initFullImageZoom();
  } else if (kind === 'iframe') {
    const idMatch = String(url).match(/\/d\/([a-zA-Z0-9_-]+)|[?&]id=([a-zA-Z0-9_-]+)/);
    const driveId = idMatch ? (idMatch[1] || idMatch[2]) : '';
    const directDlUrl = driveId ? `https://drive.google.com/uc?export=download&confirm=t&id=${driveId}` : url;
    const dlBtn = makeVideoDownloadBtn(directDlUrl);
    const cachedVid = window._localMediaCache && window._localMediaCache[url];
    if (cachedVid) {
      renderCustomVideoInLightbox(overlay, closeBtn + dlBtn, cachedVid);
      return;
    }
    if (driveId) {
      overlay.innerHTML = `${dlBtn}${closeBtn}<div id="lb-vid-loading" style="color:#fff;font-size:15px;font-weight:600;padding:24px 32px;background:#1e293b;border-radius:12px;">⏳ Loading video...</div>`;
      overlay.addEventListener('click', (e) => {
        if (e.target === overlay) closeMediaLightbox();
      });
      document.body.appendChild(overlay);
      document.addEventListener('keydown', _onLightboxEsc);
      apiRequest('getDriveFile', { fileId: driveId }).then(res => {
        if (!document.getElementById('media-lightbox-overlay')) return;
        if (res && res.ok && res.dataUrl) {
          window._localMediaCache = window._localMediaCache || {};
          window._localMediaCache[url] = res.dataUrl;
          renderCustomVideoInLightbox(overlay, closeBtn + makeVideoDownloadBtn(res.dataUrl), res.dataUrl, true);
        } else {
          overlay.innerHTML = `${dlBtn}${closeBtn}
            <div id="lightbox-video-container" style="position:relative;width:min(94vw,840px);aspect-ratio:16/9;max-height:85vh;background:#111827;border-radius:12px;overflow:hidden;box-shadow:0 12px 36px rgba(0,0,0,0.55);">
              <iframe id="lightbox-drive-iframe" src="${url}" style="border:none;width:100%;height:100%;display:block;" allow="autoplay; fullscreen" allowfullscreen></iframe>
              <div style="position:absolute;top:6px;right:6px;width:52px;height:52px;background:#111827;border-radius:6px;z-index:2;"></div>
              <button type="button" onclick="toggleLightboxFullscreen('lightbox-video-container')" title="Full Video" style="position:absolute;bottom:10px;right:10px;z-index:3;padding:6px 10px;border-radius:8px;border:1px solid rgba(255,255,255,0.28);background:rgba(15,23,42,0.75);color:#fff;font-size:13px;font-weight:700;cursor:pointer;">[ ]</button>
            </div>`;
        }
      }).catch(() => {});
    } else {
      overlay.innerHTML = `${dlBtn}${closeBtn}
        <div id="lightbox-video-container" style="position:relative;width:min(94vw,840px);aspect-ratio:16/9;max-height:85vh;background:#111827;border-radius:12px;overflow:hidden;box-shadow:0 12px 36px rgba(0,0,0,0.55);">
          <iframe id="lightbox-drive-iframe" src="${url}" style="border:none;width:100%;height:100%;display:block;" allow="autoplay; fullscreen" allowfullscreen></iframe>
          <div style="position:absolute;top:6px;right:6px;width:52px;height:52px;background:#111827;border-radius:6px;z-index:2;"></div>
          <button type="button" onclick="toggleLightboxFullscreen('lightbox-video-container')" title="Full Video" style="position:absolute;bottom:10px;right:10px;z-index:3;padding:6px 10px;border-radius:8px;border:1px solid rgba(255,255,255,0.28);background:rgba(15,23,42,0.75);color:#fff;font-size:13px;font-weight:700;cursor:pointer;">[ ]</button>
        </div>`;
      overlay.addEventListener('click', (e) => {
        if (e.target === overlay) closeMediaLightbox();
      });
      document.body.appendChild(overlay);
      document.addEventListener('keydown', _onLightboxEsc);
    }
  } else {
    renderCustomVideoInLightbox(overlay, closeBtn + makeVideoDownloadBtn(url), url);
  }
}

function downloadLightboxVideo(url) {
  if (!url) return;
  const a = document.createElement('a');
  a.href = url;
  a.download = `video_${Date.now()}.mp4`;
  a.target = '_blank';
  a.rel = 'noopener';
  document.body.appendChild(a);
  a.click();
  a.remove();
}

function renderCustomVideoInLightbox(overlay, closeBtn, videoUrl, alreadyMounted = false) {
  overlay.innerHTML = `${closeBtn}
    <div id="lightbox-video-container" style="display:flex;flex-direction:column;max-width:94vw;max-height:90vh;background:#0f172a;border-radius:12px;overflow:hidden;box-shadow:0 12px 36px rgba(0,0,0,0.6);">
      <video id="lightbox-video" src="${videoUrl}" autoplay playsinline style="max-width:94vw;max-height:78vh;width:auto;height:auto;display:block;background:#000;" onclick="toggleLightboxVideoPlay()"></video>
      <div style="display:flex;align-items:center;gap:8px;padding:8px 12px;background:#1e293b;color:#fff;">
        <button type="button" id="lb-vid-play-btn" onclick="toggleLightboxVideoPlay()" title="Play / Pause" style="width:32px;height:32px;border-radius:8px;border:none;background:#2563eb;color:#fff;font-size:14px;cursor:pointer;display:flex;align-items:center;justify-content:center;flex-shrink:0;">⏸</button>
        <button type="button" onclick="stopLightboxVideo()" title="Stop" style="width:32px;height:32px;border-radius:8px;border:none;background:#334155;color:#fff;font-size:13px;cursor:pointer;display:flex;align-items:center;justify-content:center;flex-shrink:0;">⏹</button>
        <input type="range" id="lb-vid-seek" min="0" max="100" value="0" step="0.1" oninput="seekLightboxVideo(this.value)" style="flex:1;min-width:60px;accent-color:#3b82f6;cursor:pointer;" />
        <span id="lb-vid-time" style="font-size:12px;font-variant-numeric:tabular-nums;color:#e2e8f0;flex-shrink:0;">0:00 / 0:00</span>
        <button type="button" onclick="toggleLightboxFullscreen('lightbox-video-container')" title="Full Video" style="padding:5px 9px;border-radius:8px;border:1px solid rgba(255,255,255,0.25);background:#334155;color:#fff;font-size:13px;font-weight:700;cursor:pointer;flex-shrink:0;">[ ]</button>
      </div>
    </div>`;
  if (!alreadyMounted) {
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) closeMediaLightbox();
    });
    document.body.appendChild(overlay);
    document.addEventListener('keydown', _onLightboxEsc);
  }
  initLightboxVideoEvents();
}

function initLightboxVideoEvents() {
  const vid = document.getElementById('lightbox-video');
  const seek = document.getElementById('lb-vid-seek');
  const timeEl = document.getElementById('lb-vid-time');
  const playBtn = document.getElementById('lb-vid-play-btn');
  if (!vid) return;
  const fmt = (sec) => {
    const s = Math.max(0, Math.floor(sec || 0));
    return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`;
  };
  const update = () => {
    if (timeEl) timeEl.textContent = `${fmt(vid.currentTime)} / ${fmt(vid.duration)}`;
    if (seek && vid.duration) seek.value = ((vid.currentTime / vid.duration) * 100).toFixed(1);
    if (playBtn) playBtn.textContent = vid.paused ? '▶' : '⏸';
  };
  vid.addEventListener('loadedmetadata', update);
  vid.addEventListener('timeupdate', update);
  vid.addEventListener('play', update);
  vid.addEventListener('pause', update);
  vid.addEventListener('ended', update);
}

function toggleLightboxVideoPlay() {
  const vid = document.getElementById('lightbox-video');
  if (!vid) return;
  if (vid.paused) vid.play().catch(() => {});
  else vid.pause();
}

function stopLightboxVideo() {
  const vid = document.getElementById('lightbox-video');
  if (!vid) return;
  vid.pause();
  vid.currentTime = 0;
}

function seekLightboxVideo(pct) {
  const vid = document.getElementById('lightbox-video');
  if (!vid || !vid.duration) return;
  vid.currentTime = (Number(pct) / 100) * vid.duration;
}

function toggleLightboxFullscreen(elId) {
  const el = document.getElementById(elId);
  const vid = document.getElementById('lightbox-video');
  if (document.fullscreenElement) {
    document.exitFullscreen().catch(() => {});
    return;
  }
  if (el && el.requestFullscreen) {
    el.requestFullscreen().catch(() => {
      if (vid && vid.webkitEnterFullscreen) vid.webkitEnterFullscreen();
    });
  } else if (vid && vid.webkitEnterFullscreen) {
    vid.webkitEnterFullscreen();
  }
}

let _imgZoom = { scale: 1, x: 0, y: 0, dragging: false, sx: 0, sy: 0, pinchDist: 0, pinchScale: 1, lastTap: 0 };

function applyFullImageTransform() {
  const img = document.getElementById('full-zoom-img');
  if (img) img.style.transform = `translate(${_imgZoom.x}px, ${_imgZoom.y}px) scale(${_imgZoom.scale})`;
}

function zoomFullImage(delta, reset = false) {
  if (reset) {
    _imgZoom.scale = 1; _imgZoom.x = 0; _imgZoom.y = 0;
  } else {
    _imgZoom.scale = Math.min(5, Math.max(1, Number((_imgZoom.scale + delta).toFixed(2))));
    if (_imgZoom.scale <= 1) { _imgZoom.x = 0; _imgZoom.y = 0; }
  }
  applyFullImageTransform();
}

function initFullImageZoom() {
  _imgZoom = { scale: 1, x: 0, y: 0, dragging: false, sx: 0, sy: 0, pinchDist: 0, pinchScale: 1, lastTap: 0 };
  const img = document.getElementById('full-zoom-img');
  const overlay = document.getElementById('media-lightbox-overlay');
  if (!img || !overlay) return;

  img.addEventListener('wheel', (e) => {
    e.preventDefault();
    zoomFullImage(e.deltaY < 0 ? 0.25 : -0.25);
  }, { passive: false });

  img.addEventListener('mousedown', (e) => {
    if (_imgZoom.scale <= 1) return;
    _imgZoom.dragging = true;
    _imgZoom.sx = e.clientX - _imgZoom.x;
    _imgZoom.sy = e.clientY - _imgZoom.y;
    img.style.cursor = 'grabbing';
  });
  window.addEventListener('mousemove', (e) => {
    if (!_imgZoom.dragging) return;
    _imgZoom.x = e.clientX - _imgZoom.sx;
    _imgZoom.y = e.clientY - _imgZoom.sy;
    applyFullImageTransform();
  });
  window.addEventListener('mouseup', () => {
    _imgZoom.dragging = false;
    const im = document.getElementById('full-zoom-img');
    if (im) im.style.cursor = _imgZoom.scale > 1 ? 'grab' : 'zoom-in';
  });

  img.addEventListener('touchstart', (e) => {
    if (e.touches.length === 2) {
      e.preventDefault();
      _imgZoom.dragging = false;
      _imgZoom.pinchDist = Math.hypot(
        e.touches[0].clientX - e.touches[1].clientX,
        e.touches[0].clientY - e.touches[1].clientY
      );
      _imgZoom.pinchScale = _imgZoom.scale;
    } else if (e.touches.length === 1) {
      const now = Date.now();
      if (now - _imgZoom.lastTap < 280) {
        if (_imgZoom.scale > 1.05) {
          zoomFullImage(0, true);
        } else {
          _imgZoom.scale = 2.2;
          applyFullImageTransform();
        }
      }
      _imgZoom.lastTap = now;
      if (_imgZoom.scale > 1) {
        _imgZoom.dragging = true;
        _imgZoom.sx = e.touches[0].clientX - _imgZoom.x;
        _imgZoom.sy = e.touches[0].clientY - _imgZoom.y;
      }
    }
  }, { passive: false });

  img.addEventListener('touchmove', (e) => {
    if (e.touches.length === 2 && _imgZoom.pinchDist > 0) {
      e.preventDefault();
      const dist = Math.hypot(
        e.touches[0].clientX - e.touches[1].clientX,
        e.touches[0].clientY - e.touches[1].clientY
      );
      _imgZoom.scale = Math.min(5, Math.max(1, Number((_imgZoom.pinchScale * (dist / _imgZoom.pinchDist)).toFixed(3))));
      if (_imgZoom.scale <= 1) { _imgZoom.x = 0; _imgZoom.y = 0; }
      applyFullImageTransform();
    } else if (e.touches.length === 1 && _imgZoom.dragging && _imgZoom.scale > 1) {
      e.preventDefault();
      _imgZoom.x = e.touches[0].clientX - _imgZoom.sx;
      _imgZoom.y = e.touches[0].clientY - _imgZoom.sy;
      applyFullImageTransform();
    }
  }, { passive: false });

  img.addEventListener('touchend', (e) => {
    if (e.touches.length < 2) _imgZoom.pinchDist = 0;
    if (e.touches.length === 0) _imgZoom.dragging = false;
  });
}

function toggleEmojiPicker() {
  const pop = document.getElementById('chat-emoji-popover');
  if (pop) pop.classList.toggle('hidden');
}

function insertChatEmoji(emoji) {
  const input = document.getElementById('chat-message-input');
  if (!input) return;
  input.value += emoji;
  onChatInputChange();
  input.focus();
  const pop = document.getElementById('chat-emoji-popover');
  if (pop) pop.classList.add('hidden');
}

function setChatUploadProgress(type, percent) {
  state.chatUpload = { type, percent };
  const pctEl = document.getElementById('chat-upload-pct');
  const fillEl = document.getElementById('chat-upload-fill');
  if (pctEl && fillEl) {
    pctEl.textContent = percent + '%';
    fillEl.style.width = percent + '%';
  } else {
    renderCurrentPage();
    scrollChatToBottom();
  }
}

async function uploadChatMediaWithProgress(payload, onProgress) {
  if (state.sheetUrl) {
    if (payload.base64Data && payload.base64Data.length > 48 * 1024 * 1024) {
      return { ok: false, error: 'File too large for Google Apps Script (max ~35 MB).' };
    }
    let pct = 10;
    onProgress(pct);
    const timer = setInterval(() => {
      pct = Math.min(90, pct + (pct < 60 ? 12 : 4));
      onProgress(pct);
    }, 350);
    try {
      const res = await fetch(state.sheetUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'uploadChatMedia', ...payload })
      });
      const data = await res.json();
      clearInterval(timer);
      onProgress(100);
      return data;
    } catch (err) {
      clearInterval(timer);
      throw new Error('Upload failed: ' + (err.message || 'Check your Apps Script deployment & Drive permissions.'));
    }
  }
  return apiRequest('uploadChatMedia', payload);
}

async function loadDriveAudioFallback(audioEl, rawUrl) {
  if (!rawUrl || audioEl.dataset.retried) return;
  audioEl.dataset.retried = '1';
  const m = String(rawUrl).match(/[?&]id=([a-zA-Z0-9_-]+)/);
  const isRemoteHost = Boolean(state.sheetUrl) || (typeof google !== 'undefined' && google.script && google.script.run);
  if (!m || !isRemoteHost) return;
  try {
    const res = await apiRequest('getDriveFile', { fileId: m[1] });
    if (res && res.ok && res.dataUrl) {
      window._localMediaCache = window._localMediaCache || {};
      window._localMediaCache[rawUrl] = res.dataUrl;
      audioEl.src = res.dataUrl;
    }
  } catch (e) {}
}

async function sendMediaMessage(type, dataUrl, caption = '', fileName = '', mimeType = '') {
  if (!state.activeRoomId) return;
  let mediaPayload = { type, data: dataUrl, caption };
  const fitsInSheetCell = type === 'voice' && ('__MEDIA__:' + JSON.stringify(mediaPayload)).length <= 49000;

  const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
  if ((state.sheetUrl || isAppsScriptHost) && !fitsInSheetCell) {
    setChatUploadProgress(type, 5);
    try {
      const cleanBase64 = String(dataUrl || '').replace(/^data:.*?;base64,/, '');
      const up = state.sheetUrl
        ? await uploadChatMediaWithProgress({
            base64Data: cleanBase64,
            mimeType: mimeType || (type === 'image' ? 'image/jpeg' : type === 'video' ? 'video/mp4' : 'audio/webm'),
            fileName: fileName || `${type}_${Date.now()}${type === 'voice' ? '.webm' : ''}`,
            folderId: state.driveFolderId || ''
          }, (pct) => setChatUploadProgress(type, pct))
        : await apiRequest('uploadChatMedia', {
            base64Data: cleanBase64,
            mimeType: mimeType || (type === 'image' ? 'image/jpeg' : type === 'video' ? 'video/mp4' : 'audio/webm'),
            fileName: fileName || `${type}_${Date.now()}${type === 'voice' ? '.webm' : ''}`,
            folderId: state.driveFolderId || ''
          });

      if (!up || !up.ok) {
        state.chatUpload = null;
        renderCurrentPage();
        return showToast((up && up.error) || 'Google Drive upload failed. Update & re-deploy Code.gs to enable Drive uploads.', 'error');
      }
      setChatUploadProgress(type, 100);
      const finalUrl = type === 'image' ? up.imageUrl : up.downloadUrl;
      window._localMediaCache = window._localMediaCache || {};
      window._localMediaCache[finalUrl] = dataUrl;
      mediaPayload = {
        type,
        url: finalUrl,
        previewUrl: up.previewUrl,
        fileName,
        fileSize: type === 'file' ? caption : '',
        caption: type === 'file' ? '' : caption
      };
    } catch (err) {
      state.chatUpload = null;
      renderCurrentPage();
      return showToast(err.message || 'Upload failed', 'error');
    }
  }

  const payloadText = '__MEDIA__:' + JSON.stringify(mediaPayload);
  const res = await apiRequest('sendMessage', {
    companyId: state.user.companyId,
    roomId: state.activeRoomId,
    senderId: state.user.id,
    senderName: state.user.name,
    senderRole: state.user.role,
    text: payloadText
  });
  state.chatUpload = null;
  if (res.ok) {
    state.messages.push(res.message);
    renderCurrentPage();
  } else {
    renderCurrentPage();
    showToast(res.error || 'Failed to send media', 'error');
  }
}

function handleChatMediaSelect(e) {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  e.target.value = '';
  const caption = (document.getElementById('chat-message-input')?.value || '').trim();
  if (document.getElementById('chat-message-input')) document.getElementById('chat-message-input').value = '';

  const reader = new FileReader();
  reader.onload = async () => {
    if (file.type.startsWith('image/')) {
      const compressed = await compressImageDataUrl(reader.result);
      sendMediaMessage('image', compressed, caption, file.name, 'image/jpeg');
    } else if (file.type.startsWith('video/')) {
      sendMediaMessage('video', reader.result, caption, file.name, file.type);
    } else {
      showToast('Please select an image or video file.', 'error');
    }
  };
  reader.readAsDataURL(file);
}

let _voiceRecorder = null;
let _voiceChunks = [];
let _voiceTimer = null;
let _voiceSeconds = 0;
let _voiceCancelled = false;
let _voicePaused = false;

function formatVoiceTimer(sec) {
  const m = Math.floor(sec / 60);
  const s = sec % 60;
  return `${m}:${String(s).padStart(2, '0')}`;
}

function setVoiceUiActive(active) {
  const normal = document.getElementById('chat-normal-input-wrap');
  const bar = document.getElementById('chat-voice-bar');
  if (normal) normal.classList.toggle('hidden', active);
  if (bar) bar.classList.toggle('hidden', !active);
}

function updateVoicePauseUi() {
  const pill = document.getElementById('chat-voice-pill');
  const pBtn = document.getElementById('chat-voice-pause-btn');
  if (pill) pill.classList.toggle('paused', _voicePaused);
  if (pBtn) {
    pBtn.innerHTML = _voicePaused
      ? '<svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor"><polygon points="6 4 20 12 6 20 6 4"/></svg>'
      : '<svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor"><rect x="6" y="4" width="4" height="16" rx="1"/><rect x="14" y="4" width="4" height="16" rx="1"/></svg>';
  }
}

async function toggleVoiceRecording() {
  if (_voiceRecorder && _voiceRecorder.state !== 'inactive') {
    sendVoiceRecording();
    return;
  }
  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
    _voiceChunks = [];
    _voiceSeconds = 0;
    _voiceCancelled = false;
    _voicePaused = false;
    _voiceRecorder = new MediaRecorder(stream, { audioBitsPerSecond: 16000 });
    _voiceRecorder.ondataavailable = (ev) => { if (ev.data.size > 0) _voiceChunks.push(ev.data); };
    _voiceRecorder.onstop = () => {
      stream.getTracks().forEach(t => t.stop());
      clearInterval(_voiceTimer);
      setVoiceUiActive(false);
      if (_voiceCancelled || _voiceChunks.length === 0) {
        _voiceChunks = [];
        return;
      }
      const blob = new Blob(_voiceChunks, { type: _voiceRecorder.mimeType || 'audio/webm' });
      const reader = new FileReader();
      reader.onload = () => sendMediaMessage('voice', reader.result, '');
      reader.readAsDataURL(blob);
    };
    _voiceRecorder.start();
    setVoiceUiActive(true);
    updateVoicePauseUi();
    const timerEl = document.getElementById('chat-voice-timer');
    if (timerEl) timerEl.textContent = '0:00';
    _voiceTimer = setInterval(() => {
      if (_voicePaused) return;
      _voiceSeconds += 1;
      const tEl = document.getElementById('chat-voice-timer');
      if (tEl) tEl.textContent = formatVoiceTimer(_voiceSeconds);
      if (_voiceSeconds >= 30 && _voiceRecorder && _voiceRecorder.state !== 'inactive') {
        sendVoiceRecording();
      }
    }, 1000);
  } catch (err) {
    if (window.self !== window.top) {
      showToast('Google Apps Script iframe blocks inline microphone. Host index.html on Netlify/GitHub Pages/Vercel to record inline in Chrome.', 'error');
    } else {
      showToast('Microphone access denied or unavailable.', 'error');
    }
  }
}

function toggleVoicePause() {
  if (!_voiceRecorder || _voiceRecorder.state === 'inactive') return;
  try {
    if (!_voicePaused && _voiceRecorder.state === 'recording' && typeof _voiceRecorder.pause === 'function') {
      _voiceRecorder.pause();
      _voicePaused = true;
    } else if (_voicePaused && _voiceRecorder.state === 'paused' && typeof _voiceRecorder.resume === 'function') {
      _voiceRecorder.resume();
      _voicePaused = false;
    }
    updateVoicePauseUi();
  } catch (e) {}
}

function cancelVoiceRecording() {
  _voiceCancelled = true;
  clearInterval(_voiceTimer);
  setVoiceUiActive(false);
  if (_voiceRecorder && _voiceRecorder.state !== 'inactive') {
    _voiceRecorder.stop();
  }
}

function sendVoiceRecording() {
  _voiceCancelled = false;
  clearInterval(_voiceTimer);
  setVoiceUiActive(false);
  if (_voiceRecorder && _voiceRecorder.state !== 'inactive') {
    _voiceRecorder.stop();
  }
}

async function handleSendMessage(e) {
  e.preventDefault();
  const input = document.getElementById('chat-message-input');
  const text = input.value.trim();
  if (!text || !state.activeRoomId) return;
  input.value = '';
  onChatInputChange();
  const replyPayload = state.replyToMsg ? '__MEDIA__:' + JSON.stringify({
    type: 'reply',
    replyTo: state.replyToMsg,
    text
  }) : text;
  state.replyToMsg = null;
  updateReplyBarUi();
  const res = await apiRequest('sendMessage', {
    companyId: state.user.companyId,
    roomId: state.activeRoomId,
    senderId: state.user.id,
    senderName: state.user.name,
    senderRole: state.user.role,
    text: replyPayload
  });
  if (res.ok) {
    state.messages.push(res.message);
    state._forceScrollBottom = true;
    renderCurrentPage();
  }
}

function openNewChatModal() {
  openModal('Create Chat (Personal / Group / Department)', `
    <form onsubmit="submitNewChat(event)">
      <div class="form-group">
        <label>Chat Type</label>
        <select id="new-chat-type" onchange="toggleChatTypeFields()">
          <option value="personal">Personal (Direct Message)</option>
          <option value="group">Custom Group</option>
          <option value="department">Department Group</option>
        </select>
      </div>
      <div class="form-group" id="chat-dm-user-group">
        <label>Select Colleague</label>
        <select id="new-chat-dm-user">
          ${state.users.filter(u => u.id !== state.user.id).map(u => `<option value="${u.id}">${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
        </select>
      </div>
      <div class="form-group hidden" id="chat-name-group">
        <label>Group / Channel Name</label>
        <input type="text" id="new-chat-name" placeholder="e.g. #urgent-orders or VIP Team" />
      </div>
      <div class="form-group hidden" id="chat-dept-group">
        <label>Department</label>
        <select id="new-chat-dept">
          ${getDepartmentsList().map(d => `<option value="${d}">${d}</option>`).join('')}
        </select>
      </div>
      <button type="submit" class="btn btn-primary btn-full">Create Chat</button>
    </form>
  `);
}

function toggleChatTypeFields() {
  const type = document.getElementById('new-chat-type').value;
  document.getElementById('chat-dm-user-group').classList.toggle('hidden', type !== 'personal');
  document.getElementById('chat-name-group').classList.toggle('hidden', type === 'personal');
  document.getElementById('chat-dept-group').classList.toggle('hidden', type !== 'department');
}

async function submitNewChat(e) {
  e.preventDefault();
  const type = document.getElementById('new-chat-type').value;
  let name = document.getElementById('new-chat-name').value.trim();
  let members = [state.user.id];
  let department = '';

  if (type === 'personal') {
    const uid = document.getElementById('new-chat-dm-user').value;
    const target = state.users.find(u => u.id === uid);
    if (!target) return showToast('No colleague selected', 'error');
    name = target.name;
    members.push(uid);
  } else if (type === 'department') {
    department = document.getElementById('new-chat-dept').value;
    if (!name) name = '#' + department.toLowerCase();
  } else if (!name) {
    return showToast('Please enter a group name', 'error');
  }

  const res = await apiRequest('createChatRoom', {
    companyId: state.user.companyId, name, type, department, members, createdBy: state.user.name
  });
  if (res.ok) {
    state.chatRooms.push(res.room);
    state.activeRoomId = res.room.id;
    closeModal();
    renderCurrentPage();
  }
}

// ==========================================
// 4. WORK (PENDING & TASK WORK)
// ==========================================

function isApprovalLinkedTask(t) {
  if (!t) return false;
  return String(t.description || '').includes('[ApprovalId:') || String(t.title || '').startsWith('[Approval]');
}

const ORDER_STAGE_POSITIONS = {
  AccountCheck: { role: 'Accountant', department: 'Finance', label: 'Account Check' },
  WarehouseCheck: { role: 'Warehouse', department: 'Warehouse', label: 'Warehouse Check Stock' },
  StockControllerCheck: { role: 'Stock Controller', department: 'Warehouse', label: 'Stock Controller Confirm' },
  LogisticsRoute: { role: 'Logistics', department: 'Logistics', label: 'Logistics Route & Driver' },
  DeliveryStart: { role: 'Delivery', department: 'Delivery', label: 'Delivery Start' },
  POD: { role: 'Delivery', department: 'Delivery', label: 'Complete POD' }
};

function normRoleName(r) {
  return String(r || '').trim().toLowerCase().replace(/\s+/g, '');
}

function getVisibleWorkTasks() {
  const meId = state.user?.id;
  const meName = String(state.user?.name || '').trim().toLowerCase();
  const meRole = String(state.user?.role || '').trim().toLowerCase();
  const meDept = String(state.user?.department || '').trim().toLowerCase();
  const isAdmin = state.user?.role === 'Admin';

  const baseTasks = state.tasks.filter(t => !isApprovalLinkedTask(t));
  const virtualOrderTasks = [];
  (state.saleOrders || []).forEach(o => {
    if (!o || o.stage === 'Completed') return;
    const pos = ORDER_STAGE_POSITIONS[o.stage];
    if (!pos) return;
    const hasExisting = baseTasks.some(t =>
      t.status !== 'Completed' &&
      String(t.description || '').includes(`[OrderId:${o.id}]`) &&
      String(t.description || '').includes(`[OrderStage:${o.stage}]`)
    );
    if (hasExisting) return;
    let assignee = null;
    if ((o.stage === 'DeliveryStart' || o.stage === 'POD') && o.driverId) {
      assignee = state.users.find(u => u.id === o.driverId);
    }
    if (!assignee) {
      assignee = state.users.find(u => normRoleName(u.role) === normRoleName(pos.role)) || state.users.find(u => u.department === pos.department);
    }
    virtualOrderTasks.push({
      id: `vord_${o.id}_${o.stage}`,
      title: `[Order ${o.orderNo}] ${pos.label} — ${o.customerName}`,
      description: `[OrderId:${o.id}][OrderStage:${o.stage}] ${o.customerPhone || ''} • ${o.customerAddress || ''} • Total ${formatMoney(o.totalAmount)}`,
      assigneeId: assignee ? assignee.id : '',
      assigneeName: assignee ? assignee.name : pos.role,
      department: pos.department,
      priority: 'High',
      dueDate: '',
      status: 'Pending',
      createdBy: o.createdBy || 'System',
      _isVirtualOrderTask: true
    });
  });

  const combined = [...virtualOrderTasks, ...baseTasks];
  const orderTaskMap = new Map();
  combined.forEach(t => {
    const m = String(t.description || '').match(/\[OrderId:([^\]]+)\]/);
    if (!m) return;
    const oid = m[1];
    const ord = (state.saleOrders || []).find(x => x.id === oid);
    const curStage = ord ? ord.stage : '';
    const stgM = String(t.description || '').match(/\[OrderStage:([^\]]+)\]/);
    const tStage = stgM ? stgM[1] : '';
    const score = (curStage && curStage !== 'Completed' && tStage === curStage ? 10 : 0) +
      (t.status !== 'Completed' ? 5 : 0) +
      (tStage === 'POD' ? 2 : 0);
    const prev = orderTaskMap.get(oid);
    if (!prev || score > prev.score) {
      orderTaskMap.set(oid, { task: t, score });
    }
  });
  const deduped = [];
  const emittedOrderIds = new Set();
  combined.forEach(t => {
    const m = String(t.description || '').match(/\[OrderId:([^\]]+)\]/);
    if (!m) {
      deduped.push(t);
      return;
    }
    const oid = m[1];
    if (emittedOrderIds.has(oid)) return;
    const chosen = orderTaskMap.get(oid)?.task;
    if (chosen && chosen.id === t.id) {
      emittedOrderIds.add(oid);
      deduped.push(t);
    }
  });

  return deduped.filter(t => {
    if (isAdmin) return true;
    if (t.assigneeId && t.assigneeId === meId) return true;
    if (String(t.createdBy || '').trim().toLowerCase() === meName) return true;
    const stgMatch = String(t.description || '').match(/\[OrderStage:([^\]]+)\]/);
    if (stgMatch) {
      const stageKey = stgMatch[1];
      const pos = ORDER_STAGE_POSITIONS[stageKey];
      if (pos) {
        if (normRoleName(meRole) === normRoleName(pos.role)) return true;
        if (stageKey !== 'StockControllerCheck' && meDept === pos.department.toLowerCase()) return true;
      }
    }
    return false;
  });
}

function getApprovedWorkItems() {
  const meId = state.user?.id;
  const meName = String(state.user?.name || '').trim().toLowerCase();
  const items = [];
  const seenKeys = new Set();

  (state.saleOrders || []).forEach(o => {
    if (!o) return;
    let hist = [];
    try { hist = JSON.parse(o.stageHistoryJson || '[]'); } catch (e) {}
    if (!Array.isArray(hist)) hist = [];
    hist.forEach(entry => {
      if (!entry || entry.stage === 'SaleStart') return;
      const actor = String(entry.actor || '').trim().toLowerCase();
      if (!meName || actor !== meName) return;
      const key = `ord_${o.id}_${entry.stage}`;
      if (seenKeys.has(key)) return;
      seenKeys.add(key);
      const pos = ORDER_STAGE_POSITIONS[entry.stage];
      const stageLabel = pos ? pos.label : entry.stage;
      items.push({
        id: `apr_ord_${o.id}_${entry.stage}`,
        title: `[Order ${o.orderNo}] ${stageLabel} — ${o.customerName}`,
        description: `[OrderId:${o.id}][OrderStage:${entry.stage}] ${entry.note || ''} • Total ${formatMoney(o.totalAmount)}`,
        assigneeName: entry.actor || state.user.name,
        department: pos ? pos.department : 'Sales',
        priority: 'High',
        dueDate: entry.at ? formatTime(entry.at) : '-',
        status: 'Approved',
        _orderId: o.id,
        _isApprovedItem: true
      });
    });
  });

  (state.approvals || []).forEach(a => {
    if (!a) return;
    const approvedByMe = hasUserApproved(a, meName) || (a.status === 'Approved' && isUserInApproval(a));
    if (!approvedByMe) return;
    const key = `apr_${a.id}`;
    if (seenKeys.has(key)) return;
    seenKeys.add(key);
    items.push({
      id: `apr_flow_${a.id}`,
      title: `[Approval] ${a.title}`,
      description: `${a.type || 'Approval'} • Requester: ${a.requesterName || '-'} • Amount: ${formatMoney(a.amount)}`,
      assigneeName: state.user?.name || '-',
      department: 'Approvals',
      priority: 'Normal',
      dueDate: a.createdAt ? formatTime(a.createdAt) : '-',
      status: 'Approved',
      _approvalId: a.id,
      _isApprovedItem: true
    });
  });

  (state.tasks || []).filter(t => !isApprovalLinkedTask(t)).forEach(t => {
    if (t.status !== 'Completed') return;
    const isMine = (t.assigneeId && t.assigneeId === meId) || (meName && String(t.assigneeName || '').trim().toLowerCase() === meName);
    if (!isMine) return;
    const ordMatch = String(t.description || '').match(/\[OrderId:([^\]]+)\]/);
    const stgMatch = String(t.description || '').match(/\[OrderStage:([^\]]+)\]/);
    if (ordMatch && stgMatch && seenKeys.has(`ord_${ordMatch[1]}_${stgMatch[1]}`)) return;
    items.push({
      ...t,
      status: 'Approved',
      _isApprovedItem: true
    });
  });

  return items;
}

function toggleWorkDateSort() {
  state.workDateSort = (state.workDateSort || 'desc') === 'desc' ? 'asc' : 'desc';
  renderCurrentPage();
}

function getWorkTaskTimestamp(t) {
  if (!t) return 0;
  const ordMatch = String(t.description || '').match(/\[OrderId:([^\]]+)\]/);
  const ordId = t._orderId || (ordMatch ? ordMatch[1] : '');
  const ord = ordId ? state.saleOrders.find(x => x.id === ordId) : null;
  const raw = (ord && ord.createdAt) || t.createdAt || t.dueDate || '';
  const ts = raw ? new Date(raw).getTime() : 0;
  return Number.isFinite(ts) ? ts : 0;
}

function renderWork() {
  const isAdmin = String(state.user?.role || '').trim().toLowerCase() === 'admin';
  const sortDir = state.workDateSort || 'desc';
  const filters = ['All', 'Pending', 'In Progress', 'Completed', 'My Tasks', 'Approved'];
  const list = (state.workFilter === 'Approved'
    ? getApprovedWorkItems()
    : getVisibleWorkTasks().filter(t => {
        if (state.workFilter === 'My Tasks') return t.assigneeId === state.user.id;
        if (state.workFilter !== 'All') return t.status === state.workFilter;
        return true;
      })
  ).slice().sort((a, b) => {
    const ta = getWorkTaskTimestamp(a);
    const tb = getWorkTaskTimestamp(b);
    return sortDir === 'asc' ? ta - tb : tb - ta;
  });

  return `
    <div class="flex-between" style="flex-wrap:wrap;gap:8px;margin-bottom:14px;">
      <div class="pill-tabs" style="margin-bottom:0;">
        ${filters.map(f => `<button class="pill-tab ${state.workFilter === f ? 'active' : ''}" onclick="setWorkFilter('${f}')">${f}</button>`).join('')}
      </div>
      <button type="button" class="btn btn-secondary btn-sm" onclick="toggleWorkDateSort()" title="Toggle sort by date">
        ${sortDir === 'desc' ? '📅 Date: Newest ↓' : '📅 Date: Oldest ↑'}
      </button>
    </div>
    <div class="card">
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Task</th><th>Assignee</th><th>Department</th><th>Priority</th>
              <th style="cursor:pointer;" onclick="toggleWorkDateSort()" title="Sort by date">Due Date ${sortDir === 'desc' ? '↓' : '↑'}</th>
              <th>Status</th><th>Action</th>
            </tr>
          </thead>
          <tbody>
            ${list.length === 0 ? '<tr><td colspan="7" class="muted">No tasks found.</td></tr>' : list.map(t => {
              const ordMatch = String(t.description || '').match(/\[OrderId:([^\]]+)\]/);
              const ordId = t._orderId || (ordMatch ? ordMatch[1] : '');
              const ord = ordId ? state.saleOrders.find(x => x.id === ordId) : null;
              const cleanDesc = String(t.description || '').replace(/\[OrderId:[^\]]+\]/g, '').replace(/\[OrderStage:[^\]]+\]/g, '').trim();
              const dateStr = (ord && ord.createdAt) ? formatTime(ord.createdAt) : (t.createdAt ? formatTime(t.createdAt) : '');
              return `
              <tr>
                <td>
                  ${t._approvalId ? `<strong style="cursor:pointer;color:var(--primary);" onclick="openApprovalDetailModal('${t._approvalId}')">${escapeHtml(t.title)}</strong>` : ord ? `<strong style="cursor:pointer;color:var(--primary);" onclick="openSaleOrderDetailModal('${ord.id}', true)">${escapeHtml(t.title)}</strong>` : `<strong>${escapeHtml(t.title)}</strong>`}
                  <div class="muted">${escapeHtml(cleanDesc)}</div>
                  ${dateStr ? `<div class="muted" style="font-size:11.5px;margin-top:2px;">🕒 ${escapeHtml(dateStr)}</div>` : ''}
                </td>
                <td>${escapeHtml(t.assigneeName)}</td>
                <td>${escapeHtml(t.department)}</td>
                <td><span class="badge ${t.priority === 'Urgent' || t.priority === 'High' ? 'badge-red' : 'badge-blue'}">${escapeHtml(t.priority)}</span></td>
                <td>${escapeHtml(t.dueDate || dateStr || '-')}</td>
                <td><span class="badge ${t.status === 'Completed' || t.status === 'Approved' ? 'badge-green' : t.status === 'In Progress' ? 'badge-blue' : 'badge-yellow'}">${escapeHtml(t.status)}</span></td>
                <td>
                  ${t._isApprovedItem ? `<span class="badge badge-green">✓ Approved</span>`
                    : ord && t.status !== 'Completed' ? renderOrderStageAction(ord)
                    : ord && t.status === 'Completed' ? `<span class="badge badge-green">✓ Completed</span>`
                    : isAdmin ? `<span class="muted" style="font-size:12px;">—</span>`
                    : `<select onchange="changeTaskStatus('${t.id}', this.value)" style="padding:4px 8px;border-radius:6px;border:1px solid var(--border);">
                    <option ${t.status === 'Pending' ? 'selected' : ''}>Pending</option>
                    <option ${t.status === 'In Progress' ? 'selected' : ''}>In Progress</option>
                    <option ${t.status === 'Completed' ? 'selected' : ''}>Completed</option>
                  </select>`}
                </td>
              </tr>
            `; }).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function setWorkFilter(f) { state.workFilter = f; renderCurrentPage(); }

async function changeTaskStatus(taskId, status) {
  const res = await apiRequest('updateTaskStatus', { taskId, status });
  if (res.ok) {
    const t = state.tasks.find(x => x.id === taskId);
    if (t) t.status = status;
    updateBadges();
    renderCurrentPage();
    showToast('Task updated to ' + status, 'success');
  }
}

function openNewTaskModal() {
  openModal('Create Work Task', `
    <form onsubmit="submitNewTask(event)">
      <div class="form-group"><label>Task Title</label><input type="text" id="task-title" required /></div>
      <div class="form-group"><label>Description</label><textarea id="task-desc" rows="2"></textarea></div>
      <div class="form-row">
        <div class="form-group">
          <label>Assign To</label>
          <select id="task-assignee">
            ${state.users.map(u => `<option value="${u.id}">${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
          </select>
        </div>
        <div class="form-group">
          <label>Department</label>
          <select id="task-dept">${getDepartmentsList().map(d => `<option>${d}</option>`).join('')}</select>
        </div>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Priority</label>
          <select id="task-priority"><option>Low</option><option selected>Medium</option><option>High</option><option>Urgent</option></select>
        </div>
        <div class="form-group"><label>Due Date</label><input type="date" id="task-due" /></div>
      </div>
      <button type="submit" class="btn btn-primary btn-full">Create Task</button>
    </form>
  `);
}

async function submitNewTask(e) {
  e.preventDefault();
  const uid = document.getElementById('task-assignee').value;
  const assignee = state.users.find(u => u.id === uid);
  const res = await apiRequest('createTask', {
    companyId: state.user.companyId,
    title: document.getElementById('task-title').value,
    description: document.getElementById('task-desc').value,
    assigneeId: uid,
    assigneeName: assignee ? assignee.name : 'Unassigned',
    department: document.getElementById('task-dept').value,
    priority: document.getElementById('task-priority').value,
    dueDate: document.getElementById('task-due').value,
    createdBy: state.user.name
  });
  if (res.ok) {
    state.tasks.unshift(res.task);
    closeModal();
    updateBadges();
    renderCurrentPage();
    showToast('Task created', 'success');
  }
}

// ==========================================
// 5. APPROVALS
// ==========================================

function isUserInApproval(a) {
  if (!a || !state.user) return false;
  if (state.user.role === 'Admin') return true;
  const me = String(state.user.name || '').trim().toLowerCase();
  if (!me) return false;
  if (String(a.requesterName || '').trim().toLowerCase() === me) return true;
  if (String(a.approverName || '').trim().toLowerCase() === me) return true;
  const steps = parseApprovalFlowSteps(a.description, a.approverName);
  if (steps.some(s => s.name.trim().toLowerCase() === me)) return true;
  if (String(a.description || '').toLowerCase().includes('@' + me)) return true;
  return false;
}

function hasUserApproved(a, me) {
  if (!a || !me) return false;
  const lines = String(a.comment || '').split('\n').map(s => s.trim().toLowerCase());
  return lines.some(l => l.startsWith('✅ approved by ') && l.includes('by ' + me + ' '));
}

function getFilteredApprovals() {
  const me = String(state.user?.name || '').trim().toLowerCase();
  const q = String(state.approvalSearch || '').trim().toLowerCase();
  return state.approvals.filter(a => {
    let matchesTab = false;
    if (state.approvalFilter === 'Pending') {
      matchesTab = a.status === 'Pending' && getCurrentApprovalStepName(a).trim().toLowerCase() === me;
    } else if (state.approvalFilter === 'Approved') {
      matchesTab = isUserInApproval(a) && (a.status === 'Approved' || (a.status === 'Pending' && hasUserApproved(a, me)));
    } else if (state.approvalFilter === 'All') {
      matchesTab = isUserInApproval(a);
    } else {
      matchesTab = isUserInApproval(a) && a.status === state.approvalFilter;
    }
    if (!matchesTab) return false;
    if (!q) return true;
    return (
      String(a.id || '').toLowerCase().includes(q) ||
      String(a.title || '').toLowerCase().includes(q) ||
      String(a.type || '').toLowerCase().includes(q) ||
      String(a.requesterName || '').toLowerCase().includes(q) ||
      String(getCurrentApprovalStepName(a) || a.approverName || '').toLowerCase().includes(q)
    );
  });
}

function renderApprovalRowsHtml(list) {
  if (!list.length) return '<tr><td colspan="7" class="muted">No approvals in this view.</td></tr>';
  return list.map(a => {
    const raw = String(a.description || '');
    const markerIdx = raw.indexOf('\n__APR_FILES__:');
    const textOnly = (markerIdx >= 0 ? raw.slice(0, markerIdx) : raw)
      .replace(/\[(?:Template:[^|\]]+\|\s*)?Flow:[^\]]+\]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
    let fileCount = 0;
    if (markerIdx >= 0) {
      try { fileCount = JSON.parse(raw.slice(markerIdx + '\n__APR_FILES__:'.length)).length; } catch (e) {}
    }
    const canAct = canUserDecideApproval(a);
    return `
      <tr onclick="openApprovalDetailModal('${a.id}')" style="cursor:pointer;" title="Click to view full details">
        <td>
          <span class="badge badge-purple">${escapeHtml(a.type)}</span>
          <div class="muted" style="font-size:11px;margin-top:4px;white-space:nowrap;">${formatTime(a.createdAt)}</div>
          <div style="font-size:10.5px;color:#64748b;margin-top:2px;font-family:monospace;">${escapeHtml(a.id)}</div>
        </td>
        <td style="max-width:340px;">
          <strong>${escapeHtml(a.title)}</strong>
          <div class="muted" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(textOnly || 'No details')}</div>
          ${fileCount > 0 ? `<span class="badge badge-blue" style="margin-top:4px;font-size:11px;">📎 ${fileCount} attachment${fileCount > 1 ? 's' : ''}</span>` : ''}
        </td>
        <td><strong>${formatMoney(a.amount)}</strong></td>
        <td>${escapeHtml(a.requesterName)}</td>
        <td>${escapeHtml(getCurrentApprovalStepName(a) || a.approverName)}</td>
        <td><span class="badge ${a.status === 'Approved' ? 'badge-green' : a.status === 'Rejected' ? 'badge-red' : 'badge-yellow'}">${escapeHtml(a.status)}</span></td>
        <td onclick="event.stopPropagation()">
          ${canAct ? `
            <div class="flex" style="gap:6px;">
              <button type="button" class="btn btn-success btn-sm" onclick="decideApproval('${a.id}','Approved')">Approve</button>
              <button type="button" class="btn btn-danger btn-sm" onclick="decideApproval('${a.id}','Rejected')">Reject</button>
            </div>
          ` : `<span class="muted" style="font-size:12px;">—</span>`}
        </td>
      </tr>
    `;
  }).join('');
}

function updateApprovalsTable() {
  const tbody = document.getElementById('apr-table-tbody');
  if (tbody) tbody.innerHTML = renderApprovalRowsHtml(getFilteredApprovals());
}

function renderApprovals() {
  const filters = ['Pending', 'Approved', 'Rejected', 'All'];
  const list = getFilteredApprovals();
  const templates = getApprovalTemplates();
  const pendingCount = state.approvals.filter(a => canUserDecideApproval(a)).length;

  return `
    <div class="flex-between" style="flex-wrap:wrap;gap:8px;margin-bottom:10px;">
      <div class="pill-tabs" style="margin-bottom:0;">
        ${filters.map(f => `<button class="pill-tab ${state.approvalFilter === f ? 'active' : ''}" onclick="setApprovalFilter('${f}')">${f === 'Pending' ? `Pending (${pendingCount})` : f}</button>`).join('')}
      </div>
      <div class="flex" style="gap:8px;flex-wrap:wrap;">
        <input type="text" id="apr-search-input" value="${escapeHtml(state.approvalSearch || '')}" oninput="state.approvalSearch=this.value;updateApprovalsTable();" placeholder="🔍 Search Approval ID or title..." style="padding:6px 11px;border:1px solid var(--border);border-radius:8px;font-size:13px;min-width:210px;" />
        <button type="button" class="btn btn-secondary btn-sm" onclick="openCreateApprovalTemplateModal()">🧩 Create Template (${templates.length})</button>
      </div>
    </div>
    <div class="card">
      <div class="table-wrap">
        <table>
          <thead>
            <tr><th>Type</th><th>Title &amp; Details</th><th>Amount</th><th>Requester</th><th>Approver</th><th>Status</th><th>Action</th></tr>
          </thead>
          <tbody id="apr-table-tbody">
            ${renderApprovalRowsHtml(list)}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function setApprovalFilter(f) { state.approvalFilter = f; renderCurrentPage(); }

const DEFAULT_APPROVAL_SUBJECTS = [
  { key: 'Expense', icon: '💰', bg: '#dcfce7', color: '#16a34a', label: 'Expense' },
  { key: 'Purchase', icon: '🛒', bg: '#e0f2fe', color: '#0284c7', label: 'Purchase' },
  { key: 'Discount', icon: '🏷️', bg: '#fef3c7', color: '#d97706', label: 'Discount' },
  { key: 'Leave / OT', icon: '🌴', bg: '#f3e8ff', color: '#9333ea', label: 'Leave / OT' },
  { key: 'Stock Adjustment', icon: '📦', bg: '#fee2e2', color: '#dc2626', label: 'Stock Adjust' },
  { key: 'Approver', icon: '👤', bg: '#dbeafe', color: '#2563eb', label: 'Approver Step' }
];

function getApprovalSubjects() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_approval_subjects_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (e) {}
  return DEFAULT_APPROVAL_SUBJECTS.map(s => ({ ...s }));
}

function saveApprovalSubjects(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_approval_subjects_' + cid, JSON.stringify(list)); } catch (e) {}
}

function renderApprovalPaletteHtml() {
  const list = getApprovalSubjects();
  const penSvg = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>`;
  const trashSvg = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>`;
  return `
    <div style="font-size:11.5px;font-weight:700;color:#475569;text-transform:uppercase;letter-spacing:0.4px;width:100%;">Subjects (Drag or Tap)</div>
    ${list.map((s, idx) => `
      <div class="n8n-palette-item" draggable="true" ondragstart="onAprDragStart(event, '${escapeHtml(s.key)}')" onclick="applyAprPaletteItem('${escapeHtml(s.key)}')">
        <span class="flex" style="gap:7px;min-width:0;flex:1;">
          <span style="width:25px;height:25px;border-radius:7px;background:${s.bg};color:${s.color};display:inline-flex;align-items:center;justify-content:center;flex-shrink:0;">${s.icon}</span>
          <span style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(s.label)}</span>
        </span>
        <span class="n8n-palette-actions">
          <button type="button" class="n8n-pal-btn" onclick="event.stopPropagation();editApprovalSubject(${idx})" title="Edit Subject">${penSvg}</button>
          <button type="button" class="n8n-pal-btn del" onclick="event.stopPropagation();deleteApprovalSubject(${idx})" title="Delete Subject">${trashSvg}</button>
        </span>
      </div>
    `).join('')}
    <button type="button" class="btn btn-secondary btn-sm" style="width:100%;margin-top:4px;border-style:dashed;font-weight:700;color:#2563eb;" onclick="createApprovalSubject()">
      + Create Subject
    </button>
    <div style="margin-top:auto;padding-top:8px;border-top:1px solid var(--border);">
      <label style="font-size:11px;font-weight:700;color:#475569;display:block;margin-bottom:4px;">Template Name</label>
      <input type="text" id="apr-tpl-name" value="${escapeHtml(window._aprStudio?.templateName || '')}" oninput="if(window._aprStudio) window._aprStudio.templateName = this.value" placeholder="e.g. Purchase Flow" style="width:100%;padding:7px 9px;border:1px solid var(--border);border-radius:8px;font-size:12.5px;margin-bottom:8px;" />
      <button type="submit" class="btn btn-primary btn-full btn-sm">💾 Save Template</button>
    </div>
  `;
}

function refreshApprovalPalette() {
  const pal = document.getElementById('apr-palette-box');
  if (pal) pal.innerHTML = renderApprovalPaletteHtml();
}

function createApprovalSubject() {
  const name = (prompt('New Subject Name (e.g. Travel, IT Request, Petty Cash):', '') || '').trim();
  if (!name) return;
  const list = getApprovalSubjects();
  if (list.some(s => s.key.toLowerCase() === name.toLowerCase())) {
    return showToast('Subject already exists.', 'error');
  }
  const icons = ['📌', '🧾', '🚚', '💼', '🛠️', '✨'];
  const icon = icons[list.length % icons.length];
  list.push({ key: name, icon, bg: '#eff6ff', color: '#2563eb', label: name });
  saveApprovalSubjects(list);
  refreshApprovalPalette();
  showToast('Subject created!', 'success');
}

function editApprovalSubject(idx) {
  const list = getApprovalSubjects();
  const item = list[idx];
  if (!item) return;
  const next = (prompt('Edit Subject Name:', item.label) || '').trim();
  if (!next) return;
  const oldKey = item.key;
  item.label = next;
  if (item.key !== 'Approver') item.key = next;
  saveApprovalSubjects(list);
  if (window._aprStudio && window._aprStudio.type === oldKey) {
    window._aprStudio.type = item.key;
  }
  refreshApprovalPalette();
  refreshAprStudio();
}

function deleteApprovalSubject(idx) {
  const list = getApprovalSubjects();
  const item = list[idx];
  if (!item) return;
  if (list.length <= 1) return showToast('Keep at least one subject.', 'error');
  if (!confirm(`Delete subject "${item.label}"?`)) return;
  list.splice(idx, 1);
  saveApprovalSubjects(list);
  refreshApprovalPalette();
}

function initDefaultAprGraph(defaultApproverId) {
  return {
    subjectDropped: false,
    type: 'Expense',
    amount: '0',
    title: '',
    desc: '',
    selectedNode: '',
    nextId: 1,
    nodes: [
      { id: 'subject', kind: 'subject', x: 18, y: 112 },
      { id: 'apr_0', kind: 'approver', x: 184, y: 104, userId: defaultApproverId },
      { id: 'if_node', kind: 'if', x: 356, y: 108 },
      { id: 'approved', kind: 'approved', x: 526, y: 38 },
      { id: 'rejected', kind: 'rejected', x: 526, y: 176 }
    ],
    edges: [
      { from: 'subject', to: 'apr_0', fromSide: 'right', toSide: 'left', color: '#94a3b8' },
      { from: 'apr_0', to: 'if_node', fromSide: 'right', toSide: 'left', color: '#94a3b8' },
      { from: 'if_node', to: 'approved', fromSide: 'right', toSide: 'left', color: '#16a34a', label: 'true' },
      { from: 'if_node', to: 'rejected', fromSide: 'right', toSide: 'left', color: '#dc2626', label: 'false' }
    ]
  };
}

function getAprPortCoord(nodeEl, side) {
  const x = nodeEl.offsetLeft;
  const y = nodeEl.offsetTop;
  const w = nodeEl.offsetWidth || 128;
  const h = nodeEl.offsetHeight || 88;
  if (side === 'top') return { x: x + w / 2, y: y };
  if (side === 'bottom') return { x: x + w / 2, y: y + h };
  if (side === 'left') return { x: x, y: y + h / 2 };
  return { x: x + w, y: y + h / 2 };
}

function renderAprEdgesSvg() {
  const svg = document.getElementById('apr-edges-svg');
  const stage = document.getElementById('apr-free-stage');
  const st = window._aprStudio;
  if (!svg || !stage || !st) return;

  let maxW = stage.clientWidth || 680;
  let maxH = stage.clientHeight || 325;
  st.nodes.forEach(n => {
    maxW = Math.max(maxW, n.x + 165);
    maxH = Math.max(maxH, n.y + 135);
  });
  stage.style.minWidth = maxW + 'px';
  stage.style.minHeight = maxH + 'px';
  svg.setAttribute('width', String(maxW));
  svg.setAttribute('height', String(maxH));
  svg.style.width = maxW + 'px';
  svg.style.height = maxH + 'px';
  svg.removeAttribute('viewBox');

  let html = '';
  st.edges.forEach(ed => {
    const elFrom = document.getElementById('apr-node-' + ed.from);
    const elTo = document.getElementById('apr-node-' + ed.to);
    if (!elFrom || !elTo) return;
    const p1 = getAprPortCoord(elFrom, ed.fromSide || 'right');
    const p2 = getAprPortCoord(elTo, ed.toSide || 'left');
    let c1x = p1.x, c1y = p1.y, c2x = p2.x, c2y = p2.y;
    const dx = Math.max(36, Math.abs(p2.x - p1.x) * 0.45);
    const dy = Math.max(36, Math.abs(p2.y - p1.y) * 0.45);
    if ((ed.fromSide || 'right') === 'bottom') c1y += dy;
    else if (ed.fromSide === 'top') c1y -= dy;
    else if (ed.fromSide === 'left') c1x -= dx;
    else c1x += dx;

    if ((ed.toSide || 'left') === 'top') c2y -= dy;
    else if (ed.toSide === 'bottom') c2y += dy;
    else if (ed.toSide === 'right') c2x += dx;
    else c2x -= dx;

    const col = ed.color || '#94a3b8';
    html += `<path d="M ${p1.x} ${p1.y} C ${c1x} ${c1y}, ${c2x} ${c2y}, ${p2.x} ${p2.y}" fill="none" stroke="${col}" stroke-width="2"/>`;
    html += `<circle cx="${p1.x}" cy="${p1.y}" r="3" fill="${col}"/>`;
    html += `<circle cx="${p2.x}" cy="${p2.y}" r="3.5" fill="${col}"/>`;
    if (ed.label) {
      const mx = (p1.x + p2.x) / 2;
      const my = (p1.y + p2.y) / 2 - 5;
      html += `<text x="${mx}" y="${my}" text-anchor="middle" font-size="10" font-weight="700" fill="${col}">${escapeHtml(ed.label)}</text>`;
    }
  });
  if (_aprWire && _aprWire.moved) {
    html += `<path d="M ${_aprWire.startX} ${_aprWire.startY} L ${_aprWire.curX} ${_aprWire.curY}" fill="none" stroke="#2563eb" stroke-width="2.2" stroke-dasharray="5,4"/>`;
  }
  svg.innerHTML = html;
}

function isAprPortConnected(nodeId, side) {
  const st = window._aprStudio;
  if (!st) return false;
  return st.edges.some(ed =>
    (ed.from === nodeId && (ed.fromSide || 'right') === side) ||
    (ed.to === nodeId && (ed.toSide || 'left') === side)
  );
}

function renderApprovalFlowCanvas() {
  const st = window._aprStudio || initDefaultAprGraph(state.users[0]?.id || '');
  const subjects = getApprovalSubjects();
  const subjMeta = subjects.find(s => s.key === st.type) || subjects[0] || DEFAULT_APPROVAL_SUBJECTS[0];

  const dupIcon = `<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>`;
  const fourPlusPorts = (nodeId) => ['top', 'right', 'bottom', 'left'].map(side => {
    const connected = isAprPortConnected(nodeId, side);
    if (connected) {
      return `<button type="button" class="n8n-port-dot ${side}" onmousedown="startAprWireDrag(event, '${nodeId}', '${side}', true)" ontouchstart="startAprWireDrag(event, '${nodeId}', '${side}', true)" title="Drag to connect more"></button>`;
    }
    return `<button type="button" class="n8n-port-plus ${side}" onmousedown="startAprWireDrag(event, '${nodeId}', '${side}', false)" ontouchstart="startAprWireDrag(event, '${nodeId}', '${side}', false)" title="Click to add or Drag to connect">+</button>`;
  }).join('');

  const nodesHtml = st.nodes.map(n => {
    if (n.kind === 'subject') {
      if (!st.subjectDropped) {
        return `
          <div id="apr-node-${n.id}" class="n8n-drop-zone" style="position:absolute;left:${n.x}px;top:${n.y}px;z-index:2;cursor:grab;"
            onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')"
            ondragover="onAprDragOver(event)" ondragleave="onAprDragLeave(event)" ondrop="onAprDrop(event)">
            ${fourPlusPorts(n.id)}
            <span style="font-size:18px;margin-bottom:2px;">⬇</span>
            <span>Drop Subject Here</span>
          </div>
        `;
      }
      return `
        <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;"
          onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
          ${fourPlusPorts(n.id)}
          <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
          <button type="button" class="n8n-node-remove" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();clearAprSubjectNode()" title="Remove">×</button>
          <div class="n8n-node-icon" style="background:${subjMeta.bg};color:${subjMeta.color};">${subjMeta.icon}</div>
          <div class="n8n-node-title">${escapeHtml(st.type)}</div>
          <div class="n8n-node-sub">${escapeHtml(st.title || ('$' + Number(st.amount || 0).toFixed(2)))}</div>
        </div>
      `;
    }
    if (n.kind === 'approver') {
      const aprIdx = st.nodes.filter(x => x.kind === 'approver').findIndex(x => x.id === n.id);
      const totalApr = st.nodes.filter(x => x.kind === 'approver').length;
      const boxTitle = n.label !== undefined && n.label !== '' ? n.label : `Approver ${aprIdx + 1}`;
      const inpW = Math.max(110, (String(boxTitle).length + 2) * 7.5);
      return `
        <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;"
          onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
          ${fourPlusPorts(n.id)}
          <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
          ${totalApr > 1 ? `<button type="button" class="n8n-node-remove" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();removeAprNodeById('${n.id}')" title="Remove Step">×</button>` : ''}
          <div class="n8n-node-icon" style="background:#dbeafe;color:#2563eb;">👤</div>
          <input type="text" value="${escapeHtml(boxTitle)}" placeholder="Custom title..."
            onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()"
            oninput="updateAprCustomLabel('${n.id}', this.value, this)"
            style="width:${inpW}px;min-width:110px;max-width:316px;display:block;margin:0 auto 4px;font-size:12px;font-weight:700;text-align:center;border:1px solid transparent;border-radius:6px;padding:2px 4px;background:transparent;color:#0f172a;"
            onfocus="this.style.borderColor='#93c5fd';this.style.background='#f8fafc';" onblur="this.style.borderColor='transparent';this.style.background='transparent';" />
          <select class="n8n-node-select" onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()" onchange="updateAprNodeUser('${n.id}', this.value)">
            ${state.users.map(u => `<option value="${u.id}" ${u.id === n.userId ? 'selected' : ''}>${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
          </select>
        </div>
      `;
    }
    if (n.kind === 'custom') {
      const boxTitle = n.label || 'Custom Task';
      const inpW = Math.max(110, (String(boxTitle).length + 2) * 7.5);
      return `
        <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;border-color:#c7d2fe;"
          onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
          ${fourPlusPorts(n.id)}
          <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
          <button type="button" class="n8n-node-remove" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();removeAprNodeById('${n.id}')" title="Remove">×</button>
          <div class="n8n-node-icon" style="background:#eef2ff;color:#4f46e5;">📌</div>
          <input type="text" value="${escapeHtml(boxTitle)}" placeholder="Subject / Task..."
            onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()"
            oninput="updateAprCustomLabel('${n.id}', this.value, this)"
            style="width:${inpW}px;min-width:110px;max-width:316px;display:block;margin:0 auto 4px;font-size:11.5px;font-weight:700;text-align:center;border:1px solid var(--border);border-radius:6px;padding:2px 5px;background:#f8fafc;color:#0f172a;" />
          <select class="n8n-node-select" onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()" onchange="updateAprNodeUser('${n.id}', this.value)">
            ${state.users.map(u => `<option value="${u.id}" ${u.id === n.userId ? 'selected' : ''}>${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
          </select>
        </div>
      `;
    }
    if (n.kind === 'if') {
      const boxTitle = n.label || 'IF Decision';
      const inpW = Math.max(110, (String(boxTitle).length + 2) * 7.5);
      return `
        <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;"
          onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
          ${fourPlusPorts(n.id)}
          <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
          <div class="n8n-node-icon" style="background:#fef3c7;color:#d97706;">🔀</div>
          <input type="text" value="${escapeHtml(boxTitle)}" placeholder="Title..."
            onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()"
            oninput="updateAprCustomLabel('${n.id}', this.value, this)"
            style="width:${inpW}px;min-width:110px;max-width:316px;display:block;margin:0 auto;font-size:12px;font-weight:700;text-align:center;border:1px solid transparent;border-radius:6px;padding:2px 4px;background:transparent;color:#0f172a;"
            onfocus="this.style.borderColor='#fcd34d';this.style.background='#fffbeb';" onblur="this.style.borderColor='transparent';this.style.background='transparent';" />
          <div class="n8n-node-sub">Approve / Reject</div>
        </div>
      `;
    }
    if (n.kind === 'approved') {
      const boxTitle = n.label || 'Approved';
      const inpW = Math.max(96, (String(boxTitle).length + 2) * 7.2);
      return `
        <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;min-width:112px;padding:8px 6px;border-color:#86efac;"
          onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
          ${fourPlusPorts(n.id)}
          <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
          <div class="n8n-node-icon" style="width:28px;height:28px;font-size:14px;background:#dcfce7;color:#16a34a;margin-bottom:4px;">✅</div>
          <input type="text" value="${escapeHtml(boxTitle)}" placeholder="Title..."
            onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()"
            oninput="updateAprCustomLabel('${n.id}', this.value, this)"
            style="width:${inpW}px;min-width:96px;max-width:316px;display:block;margin:0 auto;font-size:11.5px;font-weight:700;text-align:center;border:1px solid transparent;border-radius:6px;padding:1px 3px;background:transparent;color:#0f172a;"
            onfocus="this.style.borderColor='#86efac';this.style.background='#f0fdf4';" onblur="this.style.borderColor='transparent';this.style.background='transparent';" />
        </div>
      `;
    }
    const rejTitle = n.label || 'Rejected';
    const rejW = Math.max(96, (String(rejTitle).length + 2) * 7.2);
    return `
      <div id="apr-node-${n.id}" class="n8n-node ${st.selectedNode === n.id ? 'active-step' : ''}" style="left:${n.x}px;top:${n.y}px;min-width:112px;padding:8px 6px;border-color:#fca5a5;"
        onmousedown="startAprNodeDrag(event, '${n.id}')" ontouchstart="startAprNodeDrag(event, '${n.id}')" onclick="event.stopPropagation();selectAprStudioNode('${n.id}')">
        ${fourPlusPorts(n.id)}
        <button type="button" class="n8n-node-dup" onmousedown="event.stopPropagation()" onclick="event.stopPropagation();duplicateAprNode('${n.id}')" title="Duplicate">${dupIcon}</button>
        <div class="n8n-node-icon" style="width:28px;height:28px;font-size:14px;background:#fee2e2;color:#dc2626;margin-bottom:4px;">❌</div>
        <input type="text" value="${escapeHtml(rejTitle)}" placeholder="Title..."
          onmousedown="event.stopPropagation()" ontouchstart="event.stopPropagation()" onclick="event.stopPropagation()"
          oninput="updateAprCustomLabel('${n.id}', this.value, this)"
          style="width:${rejW}px;min-width:96px;max-width:316px;display:block;margin:0 auto;font-size:11.5px;font-weight:700;text-align:center;border:1px solid transparent;border-radius:6px;padding:1px 3px;background:transparent;color:#0f172a;"
          onfocus="this.style.borderColor='#fca5a5';this.style.background='#fef2f2';" onblur="this.style.borderColor='transparent';this.style.background='transparent';" />
      </div>
    `;
  }).join('');

  setTimeout(renderAprEdgesSvg, 0);
  return `
    <div id="apr-free-stage" class="n8n-free-stage">
      <svg id="apr-edges-svg" class="n8n-edges-svg"></svg>
      ${nodesHtml}
    </div>
  `;
}

let _aprDrag = null;
let _aprWire = null;

function startAprWireDrag(e, nodeId, side, isConnected) {
  e.stopPropagation();
  const stage = document.getElementById('apr-free-stage');
  const nodeEl = document.getElementById('apr-node-' + nodeId);
  if (!stage || !nodeEl) return;
  const pt = e.touches ? e.touches[0] : e;
  const p = getAprPortCoord(nodeEl, side);
  _aprWire = {
    fromId: nodeId,
    fromSide: side,
    isConnected,
    startClientX: pt.clientX,
    startClientY: pt.clientY,
    startX: p.x,
    startY: p.y,
    curX: p.x,
    curY: p.y,
    moved: false
  };
  if (!e.touches) e.preventDefault();
}

function finishAprWireDrag(clientX, clientY) {
  if (!_aprWire) return;
  const w = _aprWire;
  _aprWire = null;
  if (!w.moved) {
    if (!w.isConnected) addAprNodeAt(w.fromId, w.fromSide);
    else renderAprEdgesSvg();
    return;
  }
  const st = window._aprStudio;
  if (!st) return;
  const target = st.nodes.find(n => {
    if (n.id === w.fromId) return false;
    const el = document.getElementById('apr-node-' + n.id);
    if (!el) return false;
    const r = el.getBoundingClientRect();
    return clientX >= r.left - 18 && clientX <= r.right + 18 && clientY >= r.top - 18 && clientY <= r.bottom + 18;
  });
  if (target) {
    const el = document.getElementById('apr-node-' + target.id);
    const r = el.getBoundingClientRect();
    const dLeft = Math.abs(clientX - r.left);
    const dRight = Math.abs(clientX - r.right);
    const dTop = Math.abs(clientY - r.top);
    const dBot = Math.abs(clientY - r.bottom);
    const minD = Math.min(dLeft, dRight, dTop, dBot);
    const toSide = minD === dLeft ? 'left' : minD === dRight ? 'right' : minD === dTop ? 'top' : 'bottom';
    const exists = st.edges.some(ed => ed.from === w.fromId && ed.to === target.id && ed.fromSide === w.fromSide && ed.toSide === toSide);
    if (!exists) {
      st.edges.push({ from: w.fromId, to: target.id, fromSide: w.fromSide, toSide, color: '#2563eb' });
    }
    refreshAprStudio();
  } else {
    renderAprEdgesSvg();
  }
}

function duplicateAprNode(nodeId) {
  const st = window._aprStudio;
  if (!st) return;
  const src = st.nodes.find(n => n.id === nodeId);
  if (!src) return;
  const newId = 'apr_' + (st.nextId++);
  const copyKind = src.kind === 'subject' ? 'approver' : src.kind;
  st.nodes.push({
    id: newId,
    kind: copyKind,
    x: src.x + 28,
    y: src.y + 118,
    userId: src.userId || state.users[0]?.id || '',
    label: src.label || ''
  });
  refreshAprStudio();
}

function startAprNodeDrag(e, nodeId) {
  if (e.target && ['SELECT', 'OPTION', 'BUTTON', 'INPUT'].includes(e.target.tagName)) return;
  const st = window._aprStudio;
  const node = st && st.nodes.find(n => n.id === nodeId);
  if (!node) return;
  const pt = e.touches ? e.touches[0] : e;
  _aprDrag = {
    node,
    startX: pt.clientX,
    startY: pt.clientY,
    origX: node.x,
    origY: node.y
  };
  if (!e.touches) e.preventDefault();
}

window.addEventListener('mousemove', (e) => {
  if (_aprWire) {
    const stage = document.getElementById('apr-free-stage');
    if (stage) {
      const sr = stage.getBoundingClientRect();
      _aprWire.curX = e.clientX - sr.left;
      _aprWire.curY = e.clientY - sr.top;
      if (Math.hypot(e.clientX - _aprWire.startClientX, e.clientY - _aprWire.startClientY) > 6) {
        _aprWire.moved = true;
      }
      renderAprEdgesSvg();
    }
    return;
  }
  if (!_aprDrag) return;
  const dx = e.clientX - _aprDrag.startX;
  const dy = e.clientY - _aprDrag.startY;
  _aprDrag.node.x = Math.max(8, Math.round(_aprDrag.origX + dx));
  _aprDrag.node.y = Math.max(8, Math.round(_aprDrag.origY + dy));
  const el = document.getElementById('apr-node-' + _aprDrag.node.id);
  if (el) { el.style.left = _aprDrag.node.x + 'px'; el.style.top = _aprDrag.node.y + 'px'; }
  renderAprEdgesSvg();
});

window.addEventListener('mouseup', (e) => {
  if (_aprWire) finishAprWireDrag(e.clientX, e.clientY);
  _aprDrag = null;
});

window.addEventListener('touchmove', (e) => {
  if (_aprWire && e.touches && e.touches[0]) {
    const pt = e.touches[0];
    const stage = document.getElementById('apr-free-stage');
    if (stage) {
      const sr = stage.getBoundingClientRect();
      _aprWire.curX = pt.clientX - sr.left;
      _aprWire.curY = pt.clientY - sr.top;
      if (Math.hypot(pt.clientX - _aprWire.startClientX, pt.clientY - _aprWire.startClientY) > 6) {
        _aprWire.moved = true;
      }
      renderAprEdgesSvg();
    }
    return;
  }
  if (!_aprDrag || !e.touches || !e.touches[0]) return;
  const pt = e.touches[0];
  _aprDrag.node.x = Math.max(8, Math.round(_aprDrag.origX + (pt.clientX - _aprDrag.startX)));
  _aprDrag.node.y = Math.max(8, Math.round(_aprDrag.origY + (pt.clientY - _aprDrag.startY)));
  const el = document.getElementById('apr-node-' + _aprDrag.node.id);
  if (el) { el.style.left = _aprDrag.node.x + 'px'; el.style.top = _aprDrag.node.y + 'px'; }
  renderAprEdgesSvg();
}, { passive: true });

window.addEventListener('touchend', (e) => {
  if (_aprWire) {
    const pt = (e.changedTouches && e.changedTouches[0]) || { clientX: 0, clientY: 0 };
    finishAprWireDrag(pt.clientX, pt.clientY);
  }
  _aprDrag = null;
});

function addAprNodeAt(anchorId, side) {
  const st = window._aprStudio;
  if (!st) return;
  const anchor = st.nodes.find(n => n.id === anchorId);
  if (!anchor) return;
  const newId = 'apr_' + (st.nextId++);
  let nx = anchor.x;
  let ny = anchor.y;
  let toSide = 'left';
  if (side === 'bottom') { ny = anchor.y + 128; toSide = 'top'; }
  else if (side === 'top') { ny = Math.max(12, anchor.y - 128); toSide = 'bottom'; }
  else if (side === 'left') { nx = Math.max(12, anchor.x - 165); toSide = 'right'; }
  else { nx = anchor.x + 165; toSide = 'left'; }

  st.nodes.push({ id: newId, kind: 'approver', x: nx, y: ny, userId: state.users[0]?.id || '' });
  st.edges.push({ from: anchorId, to: newId, fromSide: side, toSide: toSide, color: '#2563eb' });
  refreshAprStudio();
}

function removeAprNodeById(nodeId) {
  const st = window._aprStudio;
  if (!st) return;
  st.nodes = st.nodes.filter(n => n.id !== nodeId);
  st.edges = st.edges.filter(ed => ed.from !== nodeId && ed.to !== nodeId);
  refreshAprStudio();
}

function updateAprNodeUser(nodeId, userId) {
  const st = window._aprStudio;
  if (!st) return;
  const node = st.nodes.find(n => n.id === nodeId);
  if (node) node.userId = userId;
}

function updateAprCustomLabel(nodeId, val, inpEl = null) {
  const st = window._aprStudio;
  if (!st) return;
  const node = st.nodes.find(n => n.id === nodeId);
  if (node) node.label = val;
  if (inpEl) {
    const minW = (node && (node.kind === 'approved' || node.kind === 'rejected')) ? 96 : 110;
    const w = Math.min(316, Math.max(minW, (String(val || '').length + 2) * 7.5));
    inpEl.style.width = w + 'px';
    renderAprEdgesSvg();
  }
}

function renderAprNodeInspector() {
  const st = window._aprStudio;
  if (!st || !st.selectedNode) return '';
  const node = st.nodes.find(n => n.id === st.selectedNode);
  if (!node) return '';

  if (node.kind === 'subject' && st.subjectDropped) {
    return `
      <div class="n8n-floating-inspector" onclick="event.stopPropagation()">
        <div class="flex-between mb-1">
          <strong style="font-size:12.5px;color:#2563eb;">📝 ${escapeHtml(st.type)} Details</strong>
          <button type="button" class="btn btn-ghost btn-sm" onclick="selectAprStudioNode('')">✕</button>
        </div>
        <div class="form-row" style="gap:8px;margin-bottom:6px;">
          <div class="form-group" style="margin-bottom:0;">
            <label style="font-size:11.5px;">Subject / Type</label>
            <select id="apr-type" onchange="syncAprStudioFields()" style="padding:6px 8px;font-size:13px;">
              ${getApprovalSubjects().filter(s => s.key !== 'Approver').map(s => `<option value="${escapeHtml(s.key)}" ${st.type === s.key ? 'selected' : ''}>${escapeHtml(s.label)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group" style="margin-bottom:0;"><label style="font-size:11.5px;">Amount ($)</label><input type="number" step="0.01" id="apr-amount" value="${escapeHtml(st.amount)}" oninput="syncAprStudioFields()" style="padding:6px 8px;font-size:13px;" /></div>
        </div>
        <div class="form-row" style="gap:8px;">
          <div class="form-group" style="margin-bottom:0;"><label style="font-size:11.5px;">Title</label><input type="text" id="apr-title" value="${escapeHtml(st.title)}" oninput="syncAprStudioFields()" placeholder="Approval title..." style="padding:6px 8px;font-size:13px;" required /></div>
          <div class="form-group" style="margin-bottom:0;"><label style="font-size:11.5px;">Details</label><input type="text" id="apr-desc" value="${escapeHtml(st.desc)}" oninput="syncAprStudioFields()" placeholder="Details / justification..." style="padding:6px 8px;font-size:13px;" /></div>
        </div>
      </div>
    `;
  }

  if (node.kind === 'approver') {
    const aprIdx = st.nodes.filter(x => x.kind === 'approver').findIndex(x => x.id === node.id);
    return `
      <div class="n8n-floating-inspector" onclick="event.stopPropagation()">
        <div class="flex-between mb-1">
          <strong style="font-size:12.5px;color:#2563eb;">👤 Approver ${aprIdx + 1}</strong>
          <button type="button" class="btn btn-ghost btn-sm" onclick="selectAprStudioNode('')">✕</button>
        </div>
        <select class="n8n-node-select" style="margin-top:0;padding:7px 10px;font-size:13px;" onchange="updateAprNodeUser('${node.id}', this.value);refreshAprStudio();">
          ${state.users.map(u => `<option value="${u.id}" ${u.id === node.userId ? 'selected' : ''}>${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
        </select>
      </div>
    `;
  }

  const infoMap = {
    if: { icon: '🔀', title: 'IF Decision Node', desc: 'Routes the workflow to Approved (true) or Rejected (false).' },
    approved: { icon: '✅', title: 'Approved Output', desc: 'Marks the request as Approved and notifies the requester.' },
    rejected: { icon: '❌', title: 'Rejected Output', desc: 'Marks the request as Rejected and records any comment.' }
  };
  const info = infoMap[node.kind] || { icon: 'ℹ️', title: 'Workflow Node', desc: 'Drag to move or use + ports to connect steps.' };
  return `
    <div class="n8n-floating-inspector" onclick="event.stopPropagation()">
      <div class="flex-between">
        <div>
          <strong style="font-size:12.5px;">${info.icon} ${info.title}</strong>
          <div class="muted" style="font-size:12px;">${info.desc}</div>
        </div>
        <button type="button" class="btn btn-ghost btn-sm" onclick="selectAprStudioNode('')">✕</button>
      </div>
    </div>
  `;
}

function syncAprStudioFields() {
  const st = window._aprStudio;
  if (!st) return;
  const t = document.getElementById('apr-type');
  const a = document.getElementById('apr-amount');
  const ti = document.getElementById('apr-title');
  const d = document.getElementById('apr-desc');
  if (t) st.type = t.value;
  if (a) st.amount = a.value;
  if (ti) st.title = ti.value;
  if (d) st.desc = d.value;
  const canvas = document.getElementById('apr-flow-canvas');
  if (canvas) canvas.innerHTML = renderApprovalFlowCanvas();
}

function refreshAprStudio() {
  const canvas = document.getElementById('apr-flow-canvas');
  const insp = document.getElementById('apr-node-inspector-wrap');
  if (canvas) canvas.innerHTML = renderApprovalFlowCanvas();
  if (insp) insp.innerHTML = renderAprNodeInspector();
}

function onAprDragStart(e, key) {
  e.dataTransfer.setData('text/plain', key);
}

function onAprDragOver(e) {
  e.preventDefault();
  e.currentTarget.classList.add('drag-over');
}

function onAprDragLeave(e) {
  e.currentTarget.classList.remove('drag-over');
}

function onAprDrop(e) {
  e.preventDefault();
  e.currentTarget.classList.remove('drag-over');
  const key = e.dataTransfer.getData('text/plain');
  if (key) applyAprPaletteItem(key);
}

function applyAprPaletteItem(key) {
  const st = window._aprStudio;
  if (!st) return;
  if (key === 'Approver') {
    const lastApr = [...st.nodes].reverse().find(n => n.kind === 'approver') || st.nodes[0];
    addAprNodeAt(lastApr.id, 'bottom');
    return;
  }
  st.type = key;
  st.subjectDropped = true;
  st.selectedNode = 'subject';
  refreshAprStudio();
  setTimeout(() => document.getElementById('apr-title')?.focus(), 40);
}

function clearAprSubjectNode() {
  if (!window._aprStudio) return;
  window._aprStudio.subjectDropped = false;
  window._aprStudio.selectedNode = '';
  refreshAprStudio();
}

function selectAprStudioNode(nodeKey) {
  if (!window._aprStudio) return;
  window._aprStudio.selectedNode = nodeKey;
  refreshAprStudio();
}

function insertApprovalFlowStep(idx) {
  const st = window._aprStudio;
  if (!st) return;
  const pos = Math.max(0, Math.min(st.steps.length, Number(idx) || 0));
  st.steps.splice(pos, 0, state.users[0]?.id || '');
  refreshAprStudio();
}

function removeApprovalFlowStep(idx) {
  const st = window._aprStudio;
  if (!st || st.steps.length <= 1) return;
  st.steps.splice(idx, 1);
  refreshAprStudio();
}

function updateApprovalFlowStep(idx, userId) {
  if (!window._aprStudio) return;
  window._aprStudio.steps[idx] = userId;
}

function getApprovalTemplates() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_approval_templates_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {}
  return [];
}

function saveApprovalTemplatesList(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_approval_templates_' + cid, JSON.stringify(list)); } catch (e) {}
}

function openCreateApprovalTemplateModal(editTplId = '') {
  const defaultApprover = (state.users.find(u => u.role === 'Admin') || state.users[0] || {}).id || '';
  const templates = getApprovalTemplates();
  const editing = editTplId ? templates.find(t => t.id === editTplId) : null;
  if (editing && editing.studioState) {
    window._aprStudio = JSON.parse(JSON.stringify(editing.studioState));
    window._aprStudio.editingTemplateId = editing.id;
    window._aprStudio.templateName = editing.name;
  } else {
    window._aprStudio = initDefaultAprGraph(defaultApprover);
    window._aprStudio.editingTemplateId = '';
    window._aprStudio.templateName = '';
  }

  const tplChips = templates.length > 0 ? `
    <div class="flex" style="gap:6px;flex-wrap:wrap;margin-bottom:8px;">
      <span class="muted" style="font-size:12px;font-weight:600;">Saved Templates:</span>
      ${templates.map(t => `
        <span class="badge badge-blue" style="display:inline-flex;align-items:center;gap:5px;cursor:pointer;padding:4px 9px;" onclick="openCreateApprovalTemplateModal('${t.id}')">
          <span>🧩 ${escapeHtml(t.name)}</span>
          <span onclick="event.stopPropagation();deleteApprovalTemplate('${t.id}')" style="color:#dc2626;font-weight:800;margin-left:3px;" title="Delete Template">×</span>
        </span>
      `).join('')}
    </div>
  ` : '';

  openModal('Create Approval Template', `
    ${tplChips}
    <form onsubmit="saveApprovalTemplate(event)">
      <div class="n8n-studio">
        <div id="apr-flow-canvas" class="n8n-flow-canvas" style="margin-bottom:0;" onclick="onAprCanvasBlankClick(event)" oncontextmenu="onAprCanvasContextMenu(event)" ondragover="event.preventDefault()" ondrop="onAprDrop(event)">
          ${renderApprovalFlowCanvas()}
        </div>
        <div id="apr-palette-box" class="n8n-palette">
          ${renderApprovalPaletteHtml()}
        </div>
        <div id="apr-node-inspector-wrap">
          ${renderAprNodeInspector()}
        </div>
      </div>
    </form>
  `, 'screen');
  setTimeout(renderAprEdgesSvg, 30);
}

function deleteApprovalTemplate(tplId) {
  if (!confirm('Delete this approval template?')) return;
  const list = getApprovalTemplates().filter(t => t.id !== tplId);
  saveApprovalTemplatesList(list);
  openCreateApprovalTemplateModal('');
}

function saveApprovalTemplate(e) {
  e.preventDefault();
  const st = window._aprStudio;
  if (!st || !st.subjectDropped) {
    return showToast('Please drop or select a Subject node in the flow first.', 'error');
  }
  const nameInput = document.getElementById('apr-tpl-name');
  const tplName = (nameInput ? nameInput.value : st.templateName || '').trim() || `${st.type} Flow`;
  const aprNodes = st.nodes.filter(n => n.kind === 'approver' || n.kind === 'custom');
  const steps = aprNodes.map(n => {
    const u = state.users.find(x => x.id === n.userId);
    return {
      userId: n.userId,
      userName: u ? u.name : 'Manager',
      taskLabel: (n.label || '').trim()
    };
  });

  const list = getApprovalTemplates();
  const tplObj = {
    id: st.editingTemplateId || ('tpl_' + Date.now()),
    name: tplName,
    type: st.type,
    steps,
    studioState: JSON.parse(JSON.stringify(st)),
    updatedAt: new Date().toISOString()
  };
  const idx = list.findIndex(t => t.id === tplObj.id);
  if (idx >= 0) list[idx] = tplObj;
  else list.push(tplObj);
  saveApprovalTemplatesList(list);
  closeModal();
  renderCurrentPage();
  showToast(`Template "${tplName}" saved!`, 'success');
}

function onAprCanvasBlankClick(e) {
  closeAprCanvasContextMenu();
  if (!e.target.closest('.n8n-node, .n8n-drop-zone')) {
    selectAprStudioNode('');
  }
}

function closeAprCanvasContextMenu() {
  document.getElementById('apr-ctx-menu')?.remove();
}

function onAprCanvasContextMenu(e) {
  if (e.target.closest('.n8n-node, .n8n-drop-zone')) return;
  e.preventDefault();
  e.stopPropagation();
  closeAprCanvasContextMenu();

  const canvas = document.getElementById('apr-flow-canvas');
  const stage = document.getElementById('apr-free-stage');
  if (!canvas || !stage) return;
  const rect = stage.getBoundingClientRect();
  const x = Math.max(12, Math.round(e.clientX - rect.left - 70));
  const y = Math.max(12, Math.round(e.clientY - rect.top - 40));

  const subjects = getApprovalSubjects();
  const menu = document.createElement('div');
  menu.id = 'apr-ctx-menu';
  menu.style.cssText = `position:fixed;z-index:9999;min-width:210px;background:#fff;border:1px solid var(--border);border-radius:12px;box-shadow:0 12px 32px rgba(15,23,42,0.18);padding:6px;font-size:13px;left:${Math.min(window.innerWidth - 225, e.clientX)}px;top:${Math.min(window.innerHeight - 280, e.clientY)}px;`;
  menu.onclick = (ev) => ev.stopPropagation();
  menu.innerHTML = `
    <div style="font-size:10.5px;font-weight:700;color:#64748b;text-transform:uppercase;padding:4px 8px;">Add Custom Node</div>
    <button type="button" class="btn btn-ghost btn-sm" style="width:100%;justify-content:flex-start;gap:8px;font-weight:600;color:#4f46e5;" onclick="addAprCustomNodeAtPos('custom', ${x}, ${y}, 'Custom Task')">
      <span>📌</span><span>Add Custom Subject / Task</span>
    </button>
    <button type="button" class="btn btn-ghost btn-sm" style="width:100%;justify-content:flex-start;gap:8px;font-weight:600;" onclick="addAprCustomNodeAtPos('approver', ${x}, ${y})">
      <span>👤</span><span>Add Person (Approver)</span>
    </button>
    <button type="button" class="btn btn-ghost btn-sm" style="width:100%;justify-content:flex-start;gap:8px;font-weight:600;" onclick="addAprCustomNodeAtPos('if', ${x}, ${y})">
      <span>🔀</span><span>Add IF Decision</span>
    </button>
    <div style="border-top:1px solid var(--border);margin:5px 0;"></div>
    <div style="font-size:10.5px;font-weight:700;color:#64748b;text-transform:uppercase;padding:3px 8px;">Subjects (Set Person &amp; Task)</div>
    <div style="max-height:150px;overflow-y:auto;">
      ${subjects.map(s => `
        <button type="button" class="btn btn-ghost btn-sm" style="width:100%;justify-content:flex-start;gap:8px;" onclick="addAprCustomNodeAtPos('custom', ${x}, ${y}, '${escapeHtml(s.label)}')">
          <span>${s.icon}</span><span>${escapeHtml(s.label)}</span>
        </button>
      `).join('')}
    </div>
  `;
  document.body.appendChild(menu);
  setTimeout(() => document.addEventListener('click', closeAprCanvasContextMenu, { once: true }), 0);
}

function addAprCustomNodeAtPos(kind, x, y, label = '') {
  closeAprCanvasContextMenu();
  const st = window._aprStudio;
  if (!st) return;
  const newId = 'apr_' + (st.nextId++);
  st.nodes.push({
    id: newId,
    kind,
    x,
    y,
    userId: state.users[0]?.id || '',
    label: label || 'Custom Task'
  });
  st.selectedNode = newId;
  refreshAprStudio();
}

function openApprovalDetailModal(approvalId) {
  const a = state.approvals.find(x => x.id === approvalId);
  if (!a) return;
  const flowSteps = parseApprovalFlowSteps(a.description, a.approverName);
  const commentsList = String(a.comment || '').split('\n').map(s => s.trim()).filter(Boolean);
  const approvedEntries = commentsList.filter(l => l.startsWith('✅ Approved by '));

  const activityItemsHtml = [];
  flowSteps.forEach((step, idx) => {
    const stepName = step.name;
    const stepTitle = step.title || a.title;
    const uObj = state.users.find(u => (u.name || '').toLowerCase() === stepName.toLowerCase()) || { name: stepName };
    const matchLine = approvedEntries.find(l => l.toLowerCase().includes('by ' + stepName.toLowerCase() + ' '));
    const rejLine = commentsList.find(l => l.startsWith('❌ Rejected by ') && l.toLowerCase().includes('by ' + stepName.toLowerCase() + ' '));
    const rawDecision = matchLine || rejLine || '';
    const dashIdx = rawDecision.indexOf(' — ');
    const badgeText = dashIdx >= 0 ? rawDecision.slice(0, dashIdx) : rawDecision;
    const decisionNote = dashIdx >= 0 ? rawDecision.slice(dashIdx + 3).trim() : '';
    const statusBadge = matchLine
      ? `<span class="badge badge-green">${escapeHtml(badgeText)}</span>`
      : rejLine
        ? `<span class="badge badge-red">${escapeHtml(badgeText)}</span>`
        : `<span class="badge badge-yellow">⏳ Pending</span>`;
    const bg = matchLine ? '#f0fdf4' : rejLine ? '#fef2f2' : '#f8fafc';
    const bd = matchLine ? '#bbf7d0' : rejLine ? '#fecaca' : 'var(--border)';

    activityItemsHtml.push(`
      <div style="display:flex;align-items:flex-start;justify-content:space-between;flex-wrap:wrap;gap:8px;padding:10px 12px;border-radius:10px;background:${bg};border:1px solid ${bd};">
        <div style="min-width:0;flex:1;">
          <div style="font-size:13px;font-weight:700;color:#0f172a;margin-bottom:4px;">${escapeHtml(stepTitle)}</div>
          <div class="flex" style="gap:8px;align-items:center;">
            ${renderAvatar(uObj, 26, 11)}
            <span style="font-size:12.5px;font-weight:600;color:#334155;">${idx + 1}. ${escapeHtml(stepName)}</span>
          </div>
          ${decisionNote ? `<div style="margin-top:6px;padding:6px 10px;border-radius:8px;background:rgba(255,255,255,0.85);border:1px solid ${bd};font-size:12.5px;color:#0f172a;">💬 ${highlightMentionsHtml(decisionNote)}</div>` : ''}
        </div>
        <div>${statusBadge}</div>
      </div>
    `);
  });

  const commentItemsHtml = [];
  const extraComments = commentsList.filter(l => !l.startsWith('✅ Approved by ') && !l.startsWith('❌ Rejected by '));
  extraComments.forEach(line => {
    const fileMarker = '__CMT_FILE__:';
    const fIdx = line.indexOf(fileMarker);
    const textPart = fIdx >= 0 ? line.slice(0, fIdx).trim() : line;
    let fileHtml = '';
    if (fIdx >= 0) {
      try {
        const cf = JSON.parse(line.slice(fIdx + fileMarker.length));
        if (cf.isImage) {
          fileHtml = `<div style="margin-top:6px;"><img src="${escapeHtml(cf.url)}" onclick="openMediaFullModal('image','${escapeHtml(cf.url)}')" style="width:90px;height:90px;object-fit:cover;border-radius:8px;border:1px solid var(--border);cursor:pointer;" /></div>`;
        } else {
          fileHtml = `<div style="margin-top:6px;"><a href="${escapeHtml(cf.previewUrl || cf.url)}" target="_blank" rel="noopener" class="badge badge-blue" style="text-decoration:none;">📎 ${escapeHtml(cf.name || 'File')}</a></div>`;
        }
      } catch (e) {}
    }
    commentItemsHtml.push(`<div style="padding:8px 12px;border-radius:10px;background:#eff6ff;border:1px solid #bfdbfe;color:#0f172a;font-size:13px;font-weight:500;"><div>${highlightMentionsHtml(textPart)}</div>${fileHtml}</div>`);
  });

  const aprParts = parseApprovalDescriptionParts(a.description, true);
  window._aprCommentPendingFile = null;
  openModal(`${a.type} — ${a.title}`, `
    <div style="display:flex;flex-direction:column;gap:14px;">
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;padding:12px 14px;background:linear-gradient(135deg,#f8fafc,#eff6ff);border:1px solid #dbeafe;border-radius:12px;">
        <div class="flex" style="gap:8px;flex-wrap:wrap;align-items:center;">
          <span class="badge badge-purple">${escapeHtml(a.type)}</span>
          <span class="badge ${a.status === 'Approved' ? 'badge-green' : a.status === 'Rejected' ? 'badge-red' : 'badge-yellow'}">${escapeHtml(a.status)}</span>
          <code style="font-size:11px;color:#64748b;background:#fff;padding:2px 7px;border-radius:6px;border:1px solid var(--border);">${escapeHtml(a.id)}</code>
          <span style="font-size:12px;color:#475569;font-weight:600;">🕒 Submitted: ${formatTime(a.createdAt)}</span>
        </div>
        <div style="text-align:right;">
          <div class="muted" style="font-size:11px;">Total Amount</div>
          <strong style="font-size:18px;color:var(--primary);">${formatMoney(a.amount)}</strong>
        </div>
      </div>

      <div style="border:1px solid var(--border);border-radius:12px;padding:12px;background:#fff;">
        <div style="font-size:12.5px;font-weight:700;color:#0f172a;margin-bottom:8px;">📝 Details</div>
        <div style="background:var(--surface-alt);padding:10px 12px;border-radius:10px;border:1px solid var(--border);color:#000000;">
          ${aprParts.textHtml}
        </div>
      </div>

      <div style="border:1px solid var(--border);border-radius:12px;padding:12px;background:#fff;">
        <div style="font-size:12.5px;font-weight:700;color:#0f172a;margin-bottom:8px;">📎 Attachments (${aprParts.fileCount})</div>
        ${aprParts.attachmentsHtml || '<div class="muted" style="font-size:12.5px;">No attachments.</div>'}
      </div>

      <div style="border:1px solid var(--border);border-radius:12px;padding:12px;background:#fff;">
        <div class="flex-between" style="flex-wrap:wrap;gap:8px;margin-bottom:10px;">
          <div style="font-size:12.5px;font-weight:700;color:#0f172a;">📋 Approval Activity (${activityItemsHtml.length})</div>
          ${canUserDecideApproval(a) ? `
            <div class="flex" style="gap:6px;">
              <button type="button" class="btn btn-success btn-sm" onclick="decideApproval('${a.id}','Approved')">✅ Approve</button>
              <button type="button" class="btn btn-danger btn-sm" onclick="decideApproval('${a.id}','Rejected')">❌ Reject</button>
            </div>
          ` : ''}
        </div>
        <div style="display:flex;flex-direction:column;gap:6px;">
          ${activityItemsHtml.join('')}
        </div>
      </div>

      <div style="border:1px solid var(--border);border-radius:12px;padding:12px;background:#fff;">
        <div style="font-size:12.5px;font-weight:700;color:#0f172a;margin-bottom:8px;">💬 Comments (${commentItemsHtml.length})</div>
        <div id="apr-comments-feed" style="display:flex;flex-direction:column;gap:6px;margin-bottom:10px;">
          ${commentItemsHtml.length ? commentItemsHtml.join('') : '<div class="muted" style="font-size:12.5px;">No comments yet.</div>'}
        </div>
        <div id="apr-cmt-file-chip" class="hidden" style="margin-bottom:6px;"></div>
        <div style="position:relative;">
          <div id="apr-cmt-mention-list" class="hidden" style="position:absolute;left:0;right:0;bottom:100%;margin-bottom:4px;z-index:60;background:#fff;border:1px solid var(--border);border-radius:10px;box-shadow:0 10px 24px rgba(15,23,42,0.14);max-height:180px;overflow-y:auto;"></div>
          <form class="flex" style="gap:8px;align-items:center;" onsubmit="postApprovalComment(event, '${a.id}')">
            <input type="file" id="apr-cmt-file-input" class="hidden" onchange="onApprovalCommentFileSelect(event)" />
            <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('apr-cmt-file-input').click()" title="Attach File" style="border-radius:10px;padding:8px 11px;">📎</button>
            <input type="text" id="apr-comment-input" oninput="handleStaffMentionInput(this, 'apr-cmt-mention-list')" placeholder="Write a comment... (type @ to mention staff)" style="flex:1;padding:8px 12px;border:1px solid var(--border);border-radius:10px;font-size:13.5px;outline:none;" />
            <button type="submit" id="apr-cmt-post-btn" class="btn btn-primary btn-sm" style="border-radius:10px;padding:8px 16px;">Post</button>
          </form>
        </div>
      </div>
    </div>
  `, true);
  if (showRouteMap) {
    setTimeout(() => initSaleOrderDetailMap(o.id), 40);
  }
}

function initSaleOrderDetailMap(orderId) {
  const el = document.getElementById('so-detail-map');
  if (!el || typeof window.L === 'undefined') return;
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (window._soDetailLeafletMap) {
    try { window._soDetailLeafletMap.remove(); } catch (e) {}
    window._soDetailLeafletMap = null;
  }
  const whOrigin = getLogisticsWarehouseOrigin();
  const custPos = resolveOrderLatLng(o, 0);
  const map = L.map('so-detail-map', { zoomControl: true }).setView([custPos.lat, custPos.lng], 13);
  window._soDetailLeafletMap = map;
  L.tileLayer('https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' }).addTo(map);
  const whIcon = L.divIcon({
    className: 'custom-wh-pin',
    html: '<div style="background:#0f172a;color:#fff;padding:3px 7px;border-radius:7px;font-size:11px;font-weight:700;white-space:nowrap;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">🏭 Warehouse</div>',
    iconSize: [86, 24],
    iconAnchor: [43, 12]
  });
  const custIcon = L.divIcon({
    className: 'custom-ord-pin',
    html: '<div style="width:26px;height:26px;border-radius:50%;background:#2563eb;color:#fff;font-weight:800;font-size:12px;display:flex;align-items:center;justify-content:center;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">📍</div>',
    iconSize: [26, 26],
    iconAnchor: [13, 13]
  });
  L.marker([whOrigin.lat, whOrigin.lng], { icon: whIcon }).addTo(map).bindTooltip(escapeHtml(whOrigin.name || 'Warehouse'));
  L.marker([custPos.lat, custPos.lng], { icon: custIcon }).addTo(map).bindTooltip(`${escapeHtml(o.orderNo)} • ${escapeHtml(o.customerName)}`);
  L.polyline([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]], { color: '#2563eb', weight: 4, opacity: 0.85, dashArray: '8, 6' }).addTo(map);
  map.fitBounds(L.latLngBounds([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]]), { padding: [36, 36], maxZoom: 15 });
}

function onApprovalCommentFileSelect(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const reader = new FileReader();
  reader.onload = async () => {
    const isImg = file.type.startsWith('image/');
    const dataUrl = isImg ? await compressImageDataUrl(reader.result) : reader.result;
    window._aprCommentPendingFile = {
      name: file.name,
      mimeType: isImg ? 'image/jpeg' : (file.type || 'application/octet-stream'),
      isImage: isImg,
      dataUrl
    };
    const chip = document.getElementById('apr-cmt-file-chip');
    if (chip) {
      chip.classList.remove('hidden');
      chip.innerHTML = `<span class="badge badge-blue">📎 ${escapeHtml(file.name)} <span onclick="window._aprCommentPendingFile=null;document.getElementById('apr-cmt-file-chip').classList.add('hidden');" style="cursor:pointer;color:#dc2626;margin-left:4px;">×</span></span>`;
    }
  };
  reader.readAsDataURL(file);
}

async function postApprovalComment(e, approvalId) {
  e.preventDefault();
  const inp = document.getElementById('apr-comment-input');
  const txt = (inp?.value || '').trim();
  const pf = window._aprCommentPendingFile;
  if (!txt && !pf) return;
  const a = state.approvals.find(x => x.id === approvalId);
  if (!a) return;

  const btn = document.getElementById('apr-cmt-post-btn');
  let fileTag = '';
  if (pf) {
    if (btn) { btn.disabled = true; btn.textContent = 'Uploading...'; }
    const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
    let fileMeta = { name: pf.name, isImage: pf.isImage, url: pf.dataUrl };
    if (state.sheetUrl || isAppsScriptHost) {
      try {
        const up = await apiRequest('uploadChatMedia', {
          base64Data: String(pf.dataUrl || '').replace(/^data:.*?;base64,/, ''),
          mimeType: pf.mimeType,
          fileName: pf.name,
          folderId: state.driveFolderId || ''
        });
        if (up && up.ok) {
          fileMeta = { name: pf.name, isImage: pf.isImage, url: pf.isImage ? up.imageUrl : up.downloadUrl, previewUrl: up.previewUrl };
        }
      } catch (err) {}
    }
    fileTag = ' __CMT_FILE__:' + JSON.stringify(fileMeta);
  }

  const entry = `💬 ${state.user.name} • ${formatTime(new Date().toISOString())}: ${txt || pf.name}${fileTag}`;
  const fullComment = (a.comment ? a.comment + '\n' : '') + entry;
  if (inp) inp.value = '';
  window._aprCommentPendingFile = null;
  const res = await apiRequest('decideApproval', { approvalId, decision: a.status || 'Pending', comment: fullComment });
  if (btn) { btn.disabled = false; btn.textContent = 'Post'; }
  if (res.ok) {
    a.comment = fullComment;
    saveLocalCache();
    openApprovalDetailModal(approvalId);
    showToast('Comment posted!', 'success');
  } else {
    showToast(res.error || 'Could not post comment.', 'error');
  }
}

function parseApprovalDescriptionParts(rawDesc, blackText = false) {
  const raw = String(rawDesc || '');
  const marker = '\n__APR_FILES__:';
  const idx = raw.indexOf(marker);
  let textPart = idx >= 0 ? raw.slice(0, idx) : raw;
  textPart = textPart.replace(/\[(?:Template:[^|\]]+\|\s*)?Flow:[^\]]+\]/g, '').trim();
  let files = [];
  if (idx >= 0) {
    try { files = JSON.parse(raw.slice(idx + marker.length)); } catch (e) {}
  }
  const highlighted = escapeHtml(textPart).replace(/@([A-Za-z0-9_.\- ]+?)(?=\s|$|,|\.)/g, '<span style="color:#2563eb;font-weight:700;">@$1</span>');
  const thumbImages = [];
  const filePills = [];
  files.forEach(f => {
    if (f.isImage && thumbImages.length < 10) {
      thumbImages.push(f);
    } else if (f.isImage) {
      filePills.push(`<span onclick="openMediaFullModal('image','${escapeHtml(f.url)}')" class="badge badge-blue" style="cursor:pointer;padding:6px 11px;font-size:12.5px;">🖼️ ${escapeHtml(f.name)}</span>`);
    } else {
      filePills.push(`<a href="${escapeHtml(f.previewUrl || f.url)}" target="_blank" rel="noopener" class="badge badge-blue" style="text-decoration:none;cursor:pointer;padding:6px 11px;font-size:12.5px;">📎 ${escapeHtml(f.name)}</a>`);
    }
  });
  const imagesGridHtml = thumbImages.length > 0 ? `
    <div style="display:grid;grid-template-columns:repeat(5, minmax(0, 1fr));gap:10px;width:100%;">
      ${thumbImages.map(f => `<img src="${escapeHtml(f.url)}" onclick="openMediaFullModal('image','${escapeHtml(f.url)}')" title="${escapeHtml(f.name)}" style="width:100%;aspect-ratio:1/1;object-fit:cover;border-radius:10px;border:1px solid var(--border);cursor:pointer;display:block;" />`).join('')}
    </div>
  ` : '';
  const filesRowHtml = filePills.length > 0 ? `
    <div class="flex" style="gap:8px;flex-wrap:wrap;${imagesGridHtml ? 'margin-top:10px;' : ''}">
      ${filePills.join('')}
    </div>
  ` : '';
  const textHtml = `<div style="white-space:pre-line;color:${blackText ? '#000000' : 'var(--muted)'};font-size:13.5px;line-height:1.5;">${highlighted || '<span style="color:#64748b;">No details</span>'}</div>`;
  return { textHtml, attachmentsHtml: `${imagesGridHtml}${filesRowHtml}`, fileCount: files.length };
}

function renderApprovalDescription(rawDesc, blackText = false) {
  const parts = parseApprovalDescriptionParts(rawDesc, blackText);
  return `${parts.textHtml}${parts.attachmentsHtml ? `<div style="margin-top:10px;">${parts.attachmentsHtml}</div>` : ''}`;
}

function onNewApprovalTemplateChange() {
  const sel = document.getElementById('apr-select-tpl');
  const preview = document.getElementById('apr-tpl-preview');
  const titleEl = document.getElementById('apr-sub-title');
  const amtEl = document.getElementById('apr-sub-amount');
  const descEl = document.getElementById('apr-sub-desc');
  const modalTitle = document.getElementById('modal-title');
  if (!sel || !preview) return;
  const templates = getApprovalTemplates();
  const tpl = templates.find(t => t.id === sel.value);
  if (!tpl) {
    preview.innerHTML = '';
    return;
  }
  const stData = tpl.studioState || {};
  if (titleEl) titleEl.value = stData.title || tpl.name || '';
  if (amtEl && stData.amount !== undefined) amtEl.value = stData.amount || '0';
  if (descEl && stData.desc) {
    descEl.value = stData.desc;
    autoResizeTextarea(descEl);
  }
  if (modalTitle) modalTitle.textContent = `Submit Approval Request — ${tpl.name}`;

  const flowText = (tpl.steps || []).map((s, i) => `${i + 1}. ${s.userName}`).join(' → ');
  preview.innerHTML = `
    <div style="background:var(--surface-alt);border:1px solid var(--border);border-radius:10px;padding:10px 12px;margin-bottom:12px;">
      <div style="font-size:12px;font-weight:700;color:#2563eb;">Subject: ${escapeHtml(tpl.type)}</div>
      <div class="muted" style="font-size:12.5px;margin-top:3px;">Flow: ${escapeHtml(flowText || 'Default Approver')}</div>
    </div>
  `;
}

function renderApprovalFilesPreview() {
  const box = document.getElementById('apr-files-preview');
  if (!box) return;
  const files = window._aprPendingFiles || [];
  if (files.length === 0) {
    box.innerHTML = '<div class="muted" style="font-size:12px;">No files attached.</div>';
    return;
  }
  box.innerHTML = `
    <div class="flex" style="gap:8px;flex-wrap:wrap;margin-top:6px;">
      ${files.map((f, i) => f.isImage ? `
        <div style="position:relative;width:58px;height:58px;">
          <img src="${f.dataUrl}" onclick="openMediaFullModal('image','${f.dataUrl}')" style="width:58px;height:58px;object-fit:cover;border-radius:8px;border:1px solid var(--border);cursor:pointer;" title="${escapeHtml(f.name)}" />
          <button type="button" onclick="removeApprovalPendingFile(${i})" style="position:absolute;top:-6px;right:-6px;width:18px;height:18px;border-radius:50%;border:none;background:#dc2626;color:#fff;font-size:11px;cursor:pointer;line-height:1;">×</button>
        </div>
      ` : `
        <div style="display:inline-flex;align-items:center;gap:6px;padding:5px 10px;border-radius:8px;background:var(--surface-alt);border:1px solid var(--border);font-size:12.5px;">
          <span onclick="openApprovalFilePopup(${i})" style="cursor:pointer;font-weight:600;color:#2563eb;">📎 ${escapeHtml(f.name)}</span>
          <button type="button" onclick="removeApprovalPendingFile(${i})" style="border:none;background:transparent;color:#dc2626;font-weight:700;cursor:pointer;">×</button>
        </div>
      `).join('')}
    </div>
  `;
}

function openApprovalFilePopup(idx) {
  const f = (window._aprPendingFiles || [])[idx];
  if (!f) return;
  const win = window.open('', '_blank');
  if (win) {
    win.document.write(`<title>${escapeHtml(f.name)}</title><iframe src="${f.dataUrl}" style="border:0;width:100%;height:100vh;"></iframe>`);
  } else {
    showToast(`File: ${f.name} (${f.mimeType})`, 'info');
  }
}

function removeApprovalPendingFile(idx) {
  if (!window._aprPendingFiles) return;
  window._aprPendingFiles.splice(idx, 1);
  renderApprovalFilesPreview();
}

function handleApprovalFilesSelect(e) {
  const picked = Array.from(e.target.files || []);
  e.target.value = '';
  if (!picked.length) return;
  window._aprPendingFiles = window._aprPendingFiles || [];

  picked.forEach(file => {
    const reader = new FileReader();
    reader.onload = async () => {
      if (file.type.startsWith('image/')) {
        const compressed = await compressImageDataUrl(reader.result);
        window._aprPendingFiles.push({ name: file.name, mimeType: 'image/jpeg', isImage: true, dataUrl: compressed });
        renderApprovalFilesPreview();
      } else {
        window._aprPendingFiles.push({ name: file.name, mimeType: file.type || 'application/octet-stream', isImage: false, dataUrl: reader.result });
        renderApprovalFilesPreview();
      }
    };
    reader.readAsDataURL(file);
  });
}

function autoResizeTextarea(el) {
  if (!el) return;
  el.style.height = 'auto';
  const maxH = 320;
  el.style.height = Math.max(74, Math.min(maxH, el.scrollHeight)) + 'px';
  el.style.overflowY = el.scrollHeight > maxH ? 'auto' : 'hidden';
}

function highlightMentionsHtml(text) {
  return escapeHtml(String(text || '')).replace(/@([A-Za-z0-9_.\- ]+?)(?=\s|$|,|\.)/g, '<span style="color:#2563eb;font-weight:700;">@$1</span>');
}

function handleStaffMentionInput(el, boxId) {
  const box = document.getElementById(boxId);
  if (!el || !box) return;
  const pos = el.selectionStart || 0;
  const before = el.value.slice(0, pos);
  const m = before.match(/@([^\s@]*)$/);
  if (!m) {
    box.classList.add('hidden');
    return;
  }
  const q = m[1].toLowerCase();
  const matches = state.users.filter(u => !q || (u.name || '').toLowerCase().includes(q));
  if (matches.length === 0) {
    box.classList.add('hidden');
    return;
  }
  const inputId = el.id;
  box.innerHTML = matches.slice(0, 8).map(u => `
    <button type="button" onclick="insertStaffMention('${escapeHtml(inputId)}','${escapeHtml(boxId)}','${escapeHtml(u.name)}')" style="width:100%;border:none;background:transparent;padding:7px 10px;text-align:left;cursor:pointer;display:flex;align-items:center;gap:8px;border-bottom:1px solid var(--border);">
      ${renderAvatar(u, 24, 10)}
      <strong style="font-size:13px;">${escapeHtml(u.name)}</strong>
      <span class="muted" style="font-size:11.5px;">${escapeHtml(u.role)}</span>
    </button>
  `).join('');
  box.classList.remove('hidden');
}

function insertStaffMention(inputId, boxId, name) {
  const el = document.getElementById(inputId);
  const box = document.getElementById(boxId);
  if (!el) return;
  const pos = el.selectionStart || el.value.length;
  const before = el.value.slice(0, pos).replace(/@([^\s@]*)$/, '@' + name + ' ');
  const after = el.value.slice(pos);
  el.value = before + after;
  if (el.tagName === 'TEXTAREA') autoResizeTextarea(el);
  if (box) box.classList.add('hidden');
  el.focus();
  el.setSelectionRange(before.length, before.length);
}

function onApprovalDescInput(el) {
  autoResizeTextarea(el);
  handleStaffMentionInput(el, 'apr-mention-list');
}

function insertApprovalMention(name) {
  insertStaffMention('apr-sub-desc', 'apr-mention-list', name);
}

function openNewApprovalModal() {
  const templates = getApprovalTemplates();
  if (templates.length === 0) {
    openModal('New Approval', `
      <div style="text-align:center;padding:14px 8px;">
        <div style="font-size:32px;margin-bottom:8px;">🧩</div>
        <div style="font-size:16px;font-weight:700;margin-bottom:6px;">No Approval Templates Yet</div>
        <p class="muted" style="margin-bottom:16px;">Please create an approval flow template first using <strong>Create Template</strong>.</p>
        <button type="button" class="btn btn-primary" onclick="openCreateApprovalTemplateModal()">🧩 Create Template</button>
      </div>
    `);
    return;
  }
  window._aprPendingFiles = [];
  openModal('Submit Approval Request', `
    <form onsubmit="submitNewApproval(event)">
      <div class="form-group">
        <label>Select Approval Template</label>
        <select id="apr-select-tpl" onchange="onNewApprovalTemplateChange()" required>
          ${templates.map(t => `<option value="${escapeHtml(t.id)}">${escapeHtml(t.name)} (${escapeHtml(t.type)})</option>`).join('')}
        </select>
      </div>
      <div id="apr-tpl-preview"></div>
      <div class="form-row">
        <div class="form-group"><label>Title</label><input type="text" id="apr-sub-title" placeholder="Enter approval title..." required /></div>
        <div class="form-group"><label>Amount ($)</label><input type="number" step="0.01" id="apr-sub-amount" value="0" /></div>
      </div>
      <div class="form-group" style="position:relative;">
        <label>Details / Justification <span class="muted">(type @ to mention staff)</span></label>
        <textarea id="apr-sub-desc" rows="2" placeholder="Describe details... (type @name to mention staff)" style="min-height:74px;overflow-y:hidden;resize:none;" oninput="onApprovalDescInput(this)"></textarea>
        <div id="apr-mention-list" class="hidden" style="position:absolute;left:0;right:0;top:100%;z-index:50;background:#fff;border:1px solid var(--border);border-radius:10px;box-shadow:0 10px 24px rgba(15,23,42,0.14);max-height:180px;overflow-y:auto;"></div>
      </div>
      <div class="form-group">
        <div class="flex-between" style="margin-bottom:4px;">
          <label style="margin-bottom:0;">Attachments (Images / Files)</label>
          <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('apr-file-input').click()">📎 Upload File</button>
        </div>
        <input type="file" id="apr-file-input" multiple class="hidden" onchange="handleApprovalFilesSelect(event)" />
        <div id="apr-files-preview"></div>
      </div>
      <button type="submit" id="apr-sub-btn" class="btn btn-primary btn-full">Submit Approval Request</button>
    </form>
  `);
  onNewApprovalTemplateChange();
  renderApprovalFilesPreview();
}

async function submitNewApproval(e) {
  e.preventDefault();
  const tplId = document.getElementById('apr-select-tpl')?.value || '';
  const tpl = getApprovalTemplates().find(t => t.id === tplId);
  if (!tpl) return showToast('Please select a template.', 'error');
  const steps = tpl.steps || [];
  const firstStep = steps[0] || { userId: state.users[0]?.id || '', userName: state.users[0]?.name || 'Manager' };
  let desc = (document.getElementById('apr-sub-desc')?.value || '').trim();
  if (steps.length > 0) {
    const stepNames = steps.map((s, i) => `${i + 1}. ${s.userName}${s.taskLabel ? '::' + s.taskLabel : ''}`).join(' → ');
    desc = (desc ? desc + '\n' : '') + `[Template: ${tpl.name} | Flow: ${stepNames}]`;
  }

  const pendingFiles = window._aprPendingFiles || [];
  const subBtn = document.getElementById('apr-sub-btn');
  if (pendingFiles.length > 0) {
    if (subBtn) { subBtn.disabled = true; subBtn.textContent = 'Uploading files...'; }
    const uploadedFiles = [];
    const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
    for (const f of pendingFiles) {
      if (state.sheetUrl || isAppsScriptHost) {
        try {
          const up = await apiRequest('uploadChatMedia', {
            base64Data: String(f.dataUrl || '').replace(/^data:.*?;base64,/, ''),
            mimeType: f.mimeType,
            fileName: f.name,
            folderId: state.driveFolderId || ''
          });
          if (up && up.ok) {
            uploadedFiles.push({
              name: f.name,
              isImage: f.isImage,
              url: f.isImage ? up.imageUrl : up.downloadUrl,
              previewUrl: up.previewUrl
            });
            continue;
          }
        } catch (err) {}
      }
      uploadedFiles.push({ name: f.name, isImage: f.isImage, url: f.dataUrl });
    }
    desc += '\n__APR_FILES__:' + JSON.stringify(uploadedFiles);
  }

  const res = await apiRequest('createApproval', {
    companyId: state.user.companyId,
    type: tpl.type,
    title: document.getElementById('apr-sub-title').value,
    amount: document.getElementById('apr-sub-amount').value,
    description: desc,
    requesterId: state.user.id,
    requesterName: state.user.name,
    approverId: firstStep.userId,
    approverName: firstStep.userName
  });
  if (subBtn) { subBtn.disabled = false; subBtn.textContent = 'Submit Approval Request'; }
  if (res.ok) {
    window._aprPendingFiles = [];
    state.approvals.unshift(res.approval);
    closeModal();
    saveLocalCache();
    updateBadges();
    renderCurrentPage();
    showToast('Approval request submitted!', 'success');
  }
}

function parseApprovalFlowSteps(rawDesc, fallbackApprover = '') {
  const flowMatch = String(rawDesc || '').match(/\[(?:Template:[^|\]]+\|\s*)?Flow:\s*([^\]]+)\]/);
  if (!flowMatch) {
    return fallbackApprover ? [{ name: fallbackApprover, title: '' }] : [];
  }
  return flowMatch[1]
    .split('→')
    .map(s => s.trim().replace(/^\d+\.\s*/, ''))
    .filter(Boolean)
    .map(item => {
      const sep = item.indexOf('::');
      if (sep >= 0) {
        return { name: item.slice(0, sep).trim(), title: item.slice(sep + 2).trim() };
      }
      return { name: item.trim(), title: '' };
    });
}

function getCurrentApprovalStepName(a) {
  if (!a) return '';
  const flowSteps = parseApprovalFlowSteps(a.description, a.approverName);
  const lines = String(a.comment || '').split('\n').map(s => s.trim());
  const nextStep = flowSteps.find(st => !lines.some(l => l.startsWith('✅ Approved by ') && l.toLowerCase().includes('by ' + st.name.toLowerCase() + ' ')));
  return (nextStep && nextStep.name) || a.approverName || '';
}

function canUserDecideApproval(a) {
  if (!a || a.status !== 'Pending' || !state.user) return false;
  const me = String(state.user.name || '').trim().toLowerCase();
  const lines = String(a.comment || '').split('\n').map(s => s.trim());
  const alreadyApproved = lines.some(l => l.startsWith('✅ Approved by ') && l.toLowerCase().includes('by ' + me + ' '));
  if (alreadyApproved) return false;
  const curStep = getCurrentApprovalStepName(a).trim().toLowerCase();
  return curStep === me;
}

async function decideApprovalFromWork(taskId, approvalId, decision) {
  openApprovalDecisionModal(approvalId, decision, taskId);
}

function decideApproval(approvalId, decision) {
  openApprovalDecisionModal(approvalId, decision, '');
}

function openApprovalDecisionModal(approvalId, decision, taskId = '') {
  const a = state.approvals.find(x => x.id === approvalId);
  if (!a) return;
  window._aprDecisionFiles = [];
  const isApprove = decision === 'Approved';
  openModal(`${isApprove ? '✅ Approve' : '❌ Reject'} — ${a.title}`, `
    <form onsubmit="submitApprovalDecision(event, '${a.id}', '${decision}', '${escapeHtml(taskId)}')" style="display:flex;flex-direction:column;gap:12px;">
      <div style="font-size:13px;color:var(--text-muted);">
        You are about to mark <strong>${escapeHtml(a.title)}</strong> as <strong style="color:${isApprove ? '#16a34a' : '#dc2626'};">${escapeHtml(decision)}</strong>.
      </div>
      <div style="position:relative;">
        <label style="display:block;font-size:12.5px;font-weight:700;margin-bottom:5px;">Comment (Optional — type @ to mention staff)</label>
        <textarea id="apr-decision-note" rows="3" placeholder="Write a comment... (type @name to mention staff)" oninput="autoResizeTextarea(this);handleStaffMentionInput(this,'apr-decision-mention-list');" style="width:100%;padding:10px 12px;border:1px solid var(--border);border-radius:10px;font-size:13.5px;resize:none;"></textarea>
        <div id="apr-decision-mention-list" class="hidden" style="position:absolute;left:0;right:0;top:100%;z-index:60;background:#fff;border:1px solid var(--border);border-radius:10px;box-shadow:0 10px 24px rgba(15,23,42,0.14);max-height:180px;overflow-y:auto;"></div>
      </div>
      <div>
        <div class="flex-between" style="margin-bottom:6px;">
          <label style="font-size:12.5px;font-weight:700;">Images &amp; Files (Optional)</label>
          <input type="file" id="apr-decision-file-input" multiple class="hidden" onchange="handleDecisionFilesSelect(event)" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('apr-decision-file-input').click()">📎 Add Image / File</button>
        </div>
        <div id="apr-decision-files-preview" style="display:flex;flex-wrap:wrap;gap:8px;"></div>
      </div>
      <div class="flex" style="justify-content:flex-end;gap:8px;margin-top:4px;">
        <button type="button" class="btn btn-secondary" onclick="closeModal()">Cancel</button>
        <button type="submit" id="apr-decision-submit-btn" class="btn ${isApprove ? 'btn-success' : 'btn-danger'}">${isApprove ? '✅ Confirm Approve' : '❌ Confirm Reject'}</button>
      </div>
    </form>
  `);
}

function handleDecisionFilesSelect(e) {
  const picked = Array.from(e.target.files || []);
  e.target.value = '';
  if (!picked.length) return;
  window._aprDecisionFiles = window._aprDecisionFiles || [];
  picked.forEach(file => {
    const reader = new FileReader();
    reader.onload = async () => {
      const isImg = file.type.startsWith('image/');
      const dataUrl = isImg ? await compressImageDataUrl(reader.result) : reader.result;
      window._aprDecisionFiles.push({
        name: file.name,
        mimeType: isImg ? 'image/jpeg' : (file.type || 'application/octet-stream'),
        isImage: isImg,
        dataUrl
      });
      renderDecisionFilesPreview();
    };
    reader.readAsDataURL(file);
  });
}

function renderDecisionFilesPreview() {
  const box = document.getElementById('apr-decision-files-preview');
  if (!box) return;
  const list = window._aprDecisionFiles || [];
  box.innerHTML = list.map((f, idx) => f.isImage
    ? `<div style="position:relative;width:68px;height:68px;border-radius:8px;overflow:hidden;border:1px solid var(--border);"><img src="${f.dataUrl}" style="width:100%;height:100%;object-fit:cover;" /><button type="button" onclick="window._aprDecisionFiles.splice(${idx},1);renderDecisionFilesPreview();" style="position:absolute;top:2px;right:2px;width:18px;height:18px;border-radius:50%;border:none;background:#dc2626;color:#fff;font-size:11px;cursor:pointer;line-height:1;">×</button></div>`
    : `<span class="badge badge-blue">📎 ${escapeHtml(f.name)} <span onclick="window._aprDecisionFiles.splice(${idx},1);renderDecisionFilesPreview();" style="cursor:pointer;color:#dc2626;margin-left:4px;">×</span></span>`
  ).join('');
}

async function submitApprovalDecision(e, approvalId, decision, taskId = '') {
  e.preventDefault();
  const note = (document.getElementById('apr-decision-note')?.value || '').trim();
  const files = window._aprDecisionFiles || [];
  const btn = document.getElementById('apr-decision-submit-btn');
  if (btn) { btn.disabled = true; btn.textContent = files.length ? 'Uploading...' : 'Saving...'; }

  const a = state.approvals.find(x => x.id === approvalId);
  const nowStr = formatTime(new Date().toISOString());
  const autoLine = `${decision === 'Approved' ? '✅ Approved' : '❌ Rejected'} by ${state.user.name} • ${nowStr}${note ? ' — ' + note : ''}`;

  const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
  const extraFileLines = [];
  for (const pf of files) {
    let fileMeta = { name: pf.name, isImage: pf.isImage, url: pf.dataUrl };
    if (state.sheetUrl || isAppsScriptHost) {
      try {
        const up = await apiRequest('uploadChatMedia', {
          base64Data: String(pf.dataUrl || '').replace(/^data:.*?;base64,/, ''),
          mimeType: pf.mimeType,
          fileName: pf.name,
          folderId: state.driveFolderId || ''
        });
        if (up && up.ok) {
          fileMeta = { name: pf.name, isImage: pf.isImage, url: pf.isImage ? up.imageUrl : up.downloadUrl, previewUrl: up.previewUrl };
        }
      } catch (err) {}
    }
    extraFileLines.push(`💬 ${state.user.name} • ${nowStr}: ${pf.name} __CMT_FILE__:${JSON.stringify(fileMeta)}`);
  }

  const additions = [autoLine, ...extraFileLines].join('\n');
  const fullComment = (a && a.comment ? a.comment + '\n' : '') + additions;

  let nextStatus = decision;
  if (decision === 'Approved' && a) {
    const flowSteps = parseApprovalFlowSteps(a.description, a.approverName);
    if (flowSteps.length > 1) {
      const lines = fullComment.split('\n').map(s => s.trim());
      const doneCount = flowSteps.filter(st =>
        lines.some(l => l.startsWith('✅ Approved by ') && l.toLowerCase().includes('by ' + st.name.toLowerCase() + ' '))
      ).length;
      if (doneCount < flowSteps.length) {
        nextStatus = 'Pending';
      }
    }
  }

  const res = await apiRequest('decideApproval', { approvalId, decision: nextStatus, comment: fullComment });
  if (btn) { btn.disabled = false; }
  if (res.ok) {
    if (a) { a.status = nextStatus; a.comment = fullComment; }
    window._aprDecisionFiles = [];
    if (taskId) {
      await changeTaskStatus(taskId, 'Completed');
    }
    closeModal();
    saveLocalCache();
    updateBadges();
    renderCurrentPage();
    showToast(nextStatus === 'Pending' ? 'Your approval was recorded (waiting for remaining approvers).' : `Approval ${nextStatus}`, 'success');
  } else {
    if (btn) { btn.textContent = decision === 'Approved' ? '✅ Confirm Approve' : '❌ Confirm Reject'; }
    showToast(res.error || 'Failed to save decision.', 'error');
  }
}

// ==========================================
// 5B. ATTENDANCE (CHECK IN/OUT & LEAVE)
// ==========================================

function normalizeHm(val, fallback) {
  const s = String(val || '').trim();
  if (!s) return fallback;
  if (/^\d{2}:\d{2}$/.test(s)) return s;
  if (s.includes('T')) {
    const d = new Date(s);
    if (!isNaN(d)) {
      return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
    }
  }
  return fallback;
}

function getAttendanceCfg() {
  const s = state.attendanceSettings || {};
  let workDays = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
  let holidays = [];
  try { if (s.workDaysJson) workDays = JSON.parse(s.workDaysJson); } catch (e) {}
  try { if (s.holidaysJson) holidays = JSON.parse(s.holidaysJson); } catch (e) {}
  return {
    zoneLat: s.zoneLat !== undefined && s.zoneLat !== '' ? Number(s.zoneLat) : null,
    zoneLng: s.zoneLng !== undefined && s.zoneLng !== '' ? Number(s.zoneLng) : null,
    zoneRadius: Number(s.zoneRadius || 100),
    workStart: normalizeHm(s.workStart, '08:00'),
    workEnd: normalizeHm(s.workEnd, '17:00'),
    graceMinutes: Number(s.graceMinutes || 15),
    workDays,
    holidays
  };
}

function haversineMeters(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const toRad = (d) => (d * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
  return Math.round(R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)));
}

function getLocalDateStr(d = new Date()) {
  const dt = (d instanceof Date) ? d : new Date(d);
  if (isNaN(dt)) return new Date().toISOString().slice(0, 10);
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
}

function normalizeAttDate(val) {
  const s = String(val || '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const dt = new Date(s);
  if (!isNaN(dt)) return getLocalDateStr(dt);
  return s.slice(0, 10);
}

function renderAttendance() {
  const cfg = getAttendanceCfg();
  const today = getLocalDateStr();
  const dayNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const todayDay = dayNames[new Date().getDay()];
  const todayHoliday = cfg.holidays.find(h => h.date === today);
  const isWorkDay = cfg.workDays.includes(todayDay) && !todayHoliday;

  const myRecords = state.attendance.filter(r => String(r.userId) === String(state.user.id));
  const todayRec = [...myRecords].reverse().find(r => normalizeAttDate(r.date) === today || (r.checkInTime && getLocalDateStr(r.checkInTime) === today));
  const isCheckedIn = Boolean(todayRec && todayRec.checkInTime && !todayRec.checkOutTime);
  const myLeaves = state.approvals.filter(a => a.requesterId === state.user.id && (a.type === 'Leave' || a.type === 'Leave / OT'));

  const hasZone = cfg.zoneLat !== null && cfg.zoneLng !== null;
  const gps = state.currentGps || null;
  let distText = 'Tap Check In / Out to verify GPS location';
  let insideZone = true;
  if (hasZone && gps) {
    const dist = haversineMeters(gps.lat, gps.lng, cfg.zoneLat, cfg.zoneLng);
    insideZone = dist <= cfg.zoneRadius;
    distText = insideZone
      ? `Inside Zone (${dist}m from office • limit ${cfg.zoneRadius}m)`
      : `Outside Zone (${dist}m away • limit ${cfg.zoneRadius}m)`;
  } else if (!hasZone) {
    distText = 'No location zone set (Any location allowed)';
  }

  const allRecords = state.user.role === 'Admin' ? state.attendance : myRecords;

  return `
    <div class="card">
      <div class="card-header">
        <div>
          <div class="card-title">Today's Attendance (${escapeHtml(today)} • ${todayDay})</div>
          <div class="muted">Work Hours: ${escapeHtml(cfg.workStart)} – ${escapeHtml(cfg.workEnd)} • ${todayHoliday ? `🎉 Holiday: ${escapeHtml(todayHoliday.name)}` : (isWorkDay ? 'Working Day' : 'Day Off')}</div>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" onclick="openLeaveRequestModal()">+ Request Leave</button>
      </div>

      <div class="kpi-grid" style="margin-bottom:14px;">
        <div class="kpi-card">
          <div class="kpi-label">Check In</div>
          <div class="kpi-value" style="font-size:18px;">${todayRec && todayRec.checkInTime ? formatTime(todayRec.checkInTime) : 'Not Yet'}</div>
          <div class="kpi-sub">${todayRec ? escapeHtml(todayRec.status) : '-'}</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Check Out</div>
          <div class="kpi-value" style="font-size:18px;">${todayRec && todayRec.checkOutTime ? formatTime(todayRec.checkOutTime) : 'Not Yet'}</div>
          <div class="kpi-sub">${todayRec && todayRec.checkOutTime ? 'Completed' : '-'}</div>
        </div>
      </div>

      <div class="flex" style="margin-bottom:14px;">
        <button type="button" class="btn btn-success" style="flex:1;${isCheckedIn ? 'opacity:0.55;cursor:not-allowed;' : ''}" ${isCheckedIn ? 'disabled' : ''} onclick="handleAttendanceCheck('IN')">
          ${isCheckedIn ? '🔒 Checked In' : '✓ Check In Now'}
        </button>
        <button type="button" class="btn btn-primary" style="flex:1;${!isCheckedIn ? 'opacity:0.55;cursor:not-allowed;' : ''}" ${!isCheckedIn ? 'disabled' : ''} onclick="handleAttendanceCheck('OUT')">
          ⏹ Check Out Now
        </button>
      </div>

      <div style="background:var(--surface-alt);border:1px solid var(--border);border-radius:10px;padding:12px;">
        <div class="flex-between">
          <div>
            <div class="muted">Location Check-In/Out Zone</div>
            <strong style="color:${insideZone ? 'var(--success)' : 'var(--danger)'};">${escapeHtml(distText)}</strong>
          </div>
          <button type="button" class="btn btn-ghost btn-sm" onclick="refreshAttendanceGps()">📍 Check GPS</button>
        </div>
        ${(gps || hasZone) ? renderMiniGoogleMap(
          gps ? gps.lat : cfg.zoneLat,
          gps ? gps.lng : cfg.zoneLng,
          gps ? `Your GPS (${gps.lat.toFixed(5)}, ${gps.lng.toFixed(5)})` : `Office Zone (${cfg.zoneLat}, ${cfg.zoneLng})`,
          190
        ) : ''}
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="card-header"><div class="card-title">Attendance History (${allRecords.length})</div></div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Date</th><th>Staff</th><th>In</th><th>Out</th><th>Status</th></tr></thead>
            <tbody>
              ${allRecords.length === 0 ? '<tr><td colspan="5" class="muted">No attendance records yet.</td></tr>' : [...allRecords].reverse().slice(0, 20).map(r => `
                <tr>
                  <td>${escapeHtml(normalizeAttDate(r.date))}</td>
                  <td><strong>${escapeHtml(r.userName)}</strong><div class="muted">${escapeHtml(r.staffId || '')}</div></td>
                  <td>${r.checkInTime ? formatTime(r.checkInTime) : '-'}</td>
                  <td>${r.checkOutTime ? formatTime(r.checkOutTime) : '-'}</td>
                  <td>
                    <span class="badge ${r.status === 'Late' ? 'badge-yellow' : 'badge-green'}">${escapeHtml(r.status || 'On Time')}</span>
                    ${r.note ? `<div class="muted" style="font-size:11px;margin-top:3px;">📝 ${escapeHtml(r.note)}</div>` : ''}
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <div class="card-title">My Leave Requests (${myLeaves.length})</div>
          <button type="button" class="link-btn" onclick="navigate('approvals')">View All Approvals →</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Leave</th><th>Details</th><th>Status</th></tr></thead>
            <tbody>
              ${myLeaves.length === 0 ? '<tr><td colspan="3" class="muted">No leave requests submitted.</td></tr>' : myLeaves.map(a => `
                <tr>
                  <td><strong>${escapeHtml(a.title)}</strong></td>
                  <td class="muted">${escapeHtml(a.description)}</td>
                  <td><span class="badge ${a.status === 'Approved' ? 'badge-green' : a.status === 'Rejected' ? 'badge-red' : 'badge-yellow'}">${escapeHtml(a.status)}</span></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  `;
}

function getCurrentGpsPosition() {
  return new Promise((resolve, reject) => {
    if (!navigator.geolocation) return reject(new Error('GPS not supported on this device.'));
    navigator.geolocation.getCurrentPosition(
      pos => resolve({ lat: Number(pos.coords.latitude.toFixed(6)), lng: Number(pos.coords.longitude.toFixed(6)) }),
      err => reject(new Error('Please enable Location / GPS permission on your phone.')),
      { enableHighAccuracy: true, timeout: 10000 }
    );
  });
}

async function refreshAttendanceGps() {
  try {
    state.currentGps = await getCurrentGpsPosition();
    renderCurrentPage();
    showToast('GPS location updated!', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  }
}

async function handleAttendanceCheck(mode) {
  const cfg = getAttendanceCfg();
  const hasZone = cfg.zoneLat !== null && cfg.zoneLng !== null;
  let gps = { lat: '', lng: '' };
  try {
    gps = await getCurrentGpsPosition();
    state.currentGps = gps;
  } catch (err) {
    if (hasZone) return showToast(err.message, 'error');
  }

  if (hasZone) {
    const dist = haversineMeters(gps.lat, gps.lng, cfg.zoneLat, cfg.zoneLng);
    if (dist > cfg.zoneRadius) {
      window._pendingOutsideCheck = { mode, gps, dist, limit: cfg.zoneRadius };
      const label = mode === 'IN' ? 'Check In' : 'Check Out';
      openModal(`Outside Zone — ${label}`, `
        <div style="text-align:center;padding:6px 4px 4px;">
          <div style="width:52px;height:52px;border-radius:50%;background:#fef3c7;color:#d97706;display:inline-flex;align-items:center;justify-content:center;font-size:24px;margin-bottom:10px;border:1px solid #fde68a;">📍</div>
          <div style="font-size:16.5px;font-weight:700;margin-bottom:6px;">Are you sure you want to ${label.toLowerCase()} outside zone?</div>
          <p class="muted" style="font-size:13px;margin-bottom:14px;">You are currently <strong>${dist}m</strong> away from office (limit ${cfg.zoneRadius}m). If you continue, it will be recorded with an Outside Zone remark.</p>
          <div class="form-group" style="text-align:left;margin-bottom:14px;">
            <label>Remark / Reason (optional)</label>
            <input type="text" id="outside-zone-remark" placeholder="e.g. Client visit, delivery, field work..." />
          </div>
          <div class="flex" style="gap:10px;">
            <button type="button" class="btn btn-secondary" style="flex:1;border-radius:10px;" onclick="closeModal()">Cancel</button>
            <button type="button" class="btn btn-primary" style="flex:1;border-radius:10px;" onclick="confirmOutsideZoneCheck()">Yes, ${label}</button>
          </div>
        </div>
      `);
      return;
    }
  }

  await submitAttendanceCheck(mode, gps, '');
}

async function confirmOutsideZoneCheck() {
  const pending = window._pendingOutsideCheck;
  if (!pending) return closeModal();
  const userRemark = (document.getElementById('outside-zone-remark')?.value || '').trim();
  const baseRemark = `Outside Zone (${pending.dist}m / limit ${pending.limit}m)`;
  const fullRemark = userRemark ? `${baseRemark}: ${userRemark}` : baseRemark;
  window._pendingOutsideCheck = null;
  closeModal();
  await submitAttendanceCheck(pending.mode, pending.gps, fullRemark);
}

async function submitAttendanceCheck(mode, gps, note = '') {
  const cfg = getAttendanceCfg();
  const nowDate = new Date();
  const today = getLocalDateStr(nowDate);
  let status = 'On Time';
  if (mode === 'IN') {
    const [sh, sm] = cfg.workStart.split(':').map(Number);
    const limitMins = (sh * 60) + sm + cfg.graceMinutes;
    const nowMins = nowDate.getHours() * 60 + nowDate.getMinutes();
    if (nowMins > limitMins) status = 'Late';
  }

  const res = await apiRequest('checkInOut', {
    companyId: state.user.companyId,
    userId: state.user.id,
    userName: state.user.name,
    staffId: getStaffId(state.user),
    date: today,
    time: nowDate.toISOString(),
    mode,
    lat: gps.lat,
    lng: gps.lng,
    status,
    note
  });
  if (!res.ok) return showToast(res.error, 'error');
  const idx = state.attendance.findIndex(r => r.id === res.record.id);
  if (idx >= 0) state.attendance[idx] = res.record;
  else state.attendance.push(res.record);
  saveLocalCache();
  renderCurrentPage();
  showToast(mode === 'IN' ? `Checked In (${status})!` : 'Checked Out!', 'success');
}

function resolveLeaveApprover() {
  const users = state.users || [];
  const meId = state.user?.id;
  const myDept = String(state.user?.department || '').trim().toLowerCase();
  const others = users.filter(u => u && u.id !== meId);
  const pool = others.length ? others : users;

  const isMgrOrSup = u => {
    const r = String(u.role || '').trim().toLowerCase();
    return r === 'manager' || r === 'supervisor' || r.includes('manager') || r.includes('supervisor');
  };
  const isAdmin = u => String(u.role || '').trim().toLowerCase() === 'admin';

  return (
    pool.find(u => myDept && String(u.department || '').trim().toLowerCase() === myDept && isMgrOrSup(u)) ||
    pool.find(u => isMgrOrSup(u)) ||
    pool.find(u => isAdmin(u)) ||
    users.find(u => isAdmin(u)) ||
    pool[0] ||
    users[0] ||
    null
  );
}

function openLeaveRequestModal() {
  window._leavePendingFiles = [];
  const autoApprover = resolveLeaveApprover();
  const approverLabel = autoApprover
    ? `${autoApprover.name} (${autoApprover.role}${autoApprover.department ? ' • ' + autoApprover.department : ''})`
    : 'Admin';
  openModal('Request Leave Approval', `
    <form onsubmit="submitLeaveRequest(event)">
      <div class="form-group">
        <label>Leave Type</label>
        <select id="leave-type">
          <option>Annual Leave</option>
          <option>Sick Leave</option>
          <option>Personal Leave</option>
          <option>Unpaid Leave</option>
        </select>
      </div>
      <div class="form-row">
        <div class="form-group"><label>From Date</label><input type="date" id="leave-from" required /></div>
        <div class="form-group"><label>To Date</label><input type="date" id="leave-to" required /></div>
      </div>
      <div class="form-group"><label>Reason</label><textarea id="leave-reason" rows="2" placeholder="Reason for leave..." required></textarea></div>
      <div class="form-group">
        <label>Approver (Auto-Assigned)</label>
        <input type="text" value="${escapeHtml(approverLabel)}" readonly style="background:var(--surface-alt);font-weight:600;cursor:default;" />
        <input type="hidden" id="leave-approver" value="${escapeHtml(autoApprover ? autoApprover.id : '')}" />
      </div>
      <div class="form-group">
        <label>Image Reference (Optional)</label>
        <input type="file" id="leave-ref-files" accept="image/*" multiple style="display:none;" onchange="handleLeaveRefFilesSelect(event)" />
        <div class="flex" style="gap:8px;align-items:center;flex-wrap:wrap;">
          <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('leave-ref-files').click()">📎 Upload Image Reference</button>
          <span class="muted" style="font-size:12px;">Attach supporting photo or letter</span>
        </div>
        <div id="leave-ref-preview" style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px;"></div>
      </div>
      <button type="submit" id="leave-submit-btn" class="btn btn-primary btn-full">Submit Leave Request</button>
    </form>
  `);
}

function handleLeaveRefFilesSelect(e) {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  if (!window._leavePendingFiles) window._leavePendingFiles = [];
  files.forEach(file => {
    const reader = new FileReader();
    reader.onload = async () => {
      let dataUrl = reader.result;
      if (String(file.type || '').startsWith('image/')) {
        try { dataUrl = await compressImageDataUrl(dataUrl); } catch (err) {}
      }
      window._leavePendingFiles.push({
        name: file.name,
        mimeType: file.type || 'image/jpeg',
        isImage: true,
        dataUrl
      });
      renderLeaveRefPreview();
    };
    reader.readAsDataURL(file);
  });
  e.target.value = '';
}

function removeLeaveRefFile(idx) {
  if (!window._leavePendingFiles) return;
  window._leavePendingFiles.splice(idx, 1);
  renderLeaveRefPreview();
}

function renderLeaveRefPreview() {
  const box = document.getElementById('leave-ref-preview');
  if (!box) return;
  const list = window._leavePendingFiles || [];
  if (!list.length) { box.innerHTML = ''; return; }
  box.innerHTML = list.map((f, idx) => `
    <div style="position:relative;width:68px;height:68px;border-radius:8px;overflow:hidden;border:1px solid var(--border);background:#f8fafc;">
      <img src="${escapeHtml(f.dataUrl)}" onclick="openMediaFullModal('image','${escapeHtml(f.dataUrl)}')" style="width:100%;height:100%;object-fit:cover;cursor:pointer;" title="${escapeHtml(f.name)}" />
      <button type="button" onclick="removeLeaveRefFile(${idx})" style="position:absolute;top:2px;right:2px;width:18px;height:18px;border-radius:50%;border:none;background:rgba(15,23,42,0.75);color:#fff;font-size:11px;line-height:18px;text-align:center;cursor:pointer;padding:0;">×</button>
    </div>
  `).join('');
}

async function submitLeaveRequest(e) {
  e.preventDefault();
  const subBtn = document.getElementById('leave-submit-btn');
  if (subBtn) { subBtn.disabled = true; subBtn.textContent = 'Submitting...'; }
  const aid = document.getElementById('leave-approver').value;
  const approver = state.users.find(u => u.id === aid) || resolveLeaveApprover();
  const leaveType = document.getElementById('leave-type').value;
  const from = document.getElementById('leave-from').value;
  const to = document.getElementById('leave-to').value;
  let desc = document.getElementById('leave-reason').value;

  const pendingFiles = window._leavePendingFiles || [];
  if (pendingFiles.length > 0) {
    const uploadedFiles = [];
    const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
    for (const f of pendingFiles) {
      if (state.sheetUrl || isAppsScriptHost) {
        try {
          const up = await apiRequest('uploadChatMedia', {
            base64Data: String(f.dataUrl || '').replace(/^data:.*?;base64,/, ''),
            mimeType: f.mimeType,
            fileName: f.name,
            folderId: state.driveFolderId || ''
          });
          if (up && up.ok) {
            uploadedFiles.push({
              name: f.name,
              isImage: true,
              url: up.imageUrl || up.downloadUrl,
              previewUrl: up.previewUrl
            });
            continue;
          }
        } catch (err) {}
      }
      uploadedFiles.push({ name: f.name, isImage: true, url: f.dataUrl });
    }
    desc += '\n__APR_FILES__:' + JSON.stringify(uploadedFiles);
  }

  const res = await apiRequest('createApproval', {
    companyId: state.user.companyId,
    type: 'Leave',
    title: `${leaveType} (${from} to ${to})`,
    amount: 0,
    description: desc,
    requesterId: state.user.id,
    requesterName: state.user.name,
    approverId: aid,
    approverName: approver ? approver.name : 'Manager'
  });
  if (subBtn) { subBtn.disabled = false; subBtn.textContent = 'Submit Leave Request'; }
  if (!res.ok) return showToast(res.error, 'error');
  window._leavePendingFiles = [];
  state.approvals.unshift(res.approval);
  saveLocalCache();
  closeModal();
  updateBadges();
  renderCurrentPage();
  showToast('Leave request submitted to Approvals!', 'success');
}

// ==========================================
// 8. PRODUCTS
// ==========================================

function getFilteredProducts() {
  const q = String(state.productSearch || '').trim().toLowerCase();
  if (!q) return state.products;
  return state.products.filter(p =>
    String(p.sku || '').toLowerCase().includes(q) ||
    String(p.name || '').toLowerCase().includes(q) ||
    String(p.category || '').toLowerCase().includes(q) ||
    String(p.cartonSize || '').toLowerCase().includes(q) ||
    String(p.warehouse || '').toLowerCase().includes(q) ||
    String(p.location || '').toLowerCase().includes(q)
  );
}

function renderProductRowsHtml(list) {
  if (!list.length) return '<tr><td colspan="10" class="muted">No matching products.</td></tr>';
  const todayStr = getLocalDateStr();
  return list.map(p => {
    const inDt = p.stockInDate ? normalizeAttDate(p.stockInDate) : '';
    const expDt = p.expiryDate ? normalizeAttDate(p.expiryDate) : '';
    const isExpired = expDt && expDt < todayStr;
    return `
      <tr onclick="openProductDetailModal('${p.id}')" style="cursor:pointer;" title="Click to view full details">
        <td><code>${escapeHtml(p.sku)}</code></td>
        <td>
          <div class="flex" style="gap:8px;align-items:center;">
            ${p.imageUrl ? `<img src="${escapeHtml(p.imageUrl)}" onclick="event.stopPropagation();openMediaFullModal('image','${escapeHtml(p.imageUrl)}')" style="width:36px;height:36px;object-fit:cover;border-radius:8px;border:1px solid var(--border);cursor:pointer;flex-shrink:0;" />` : `<span style="width:36px;height:36px;border-radius:8px;background:var(--surface-alt);border:1px solid var(--border);display:inline-flex;align-items:center;justify-content:center;font-size:16px;flex-shrink:0;">📦</span>`}
            <strong>${escapeHtml(p.name)}</strong>
          </div>
        </td>
        <td>
          <div>${escapeHtml(p.category)}</div>
          ${(p.warehouse || p.location) ? `<div class="muted" style="font-size:11px;">🏭 ${escapeHtml(p.warehouse || '')}${p.location ? ' • ' + escapeHtml(p.location) : ''}</div>` : ''}
        </td>
        <td>
          <div>${escapeHtml(p.unit)}</div>
          ${p.cartonSize ? `<div class="muted" style="font-size:11px;">📦 ${escapeHtml(p.cartonSize)}</div>` : ''}
        </td>
        <td>${formatMoney(p.cost)}</td>
        <td><strong>${formatMoney(p.price)}</strong></td>
        <td><span class="badge ${Number(p.stock) <= Number(p.reorderLevel) ? 'badge-red' : 'badge-green'}">${p.stock} ${escapeHtml(p.unit)}</span></td>
        <td style="font-size:11.5px;white-space:nowrap;">
          ${inDt ? `<div>In: <strong>${escapeHtml(inDt)}</strong></div>` : ''}
          ${expDt ? `<div style="color:${isExpired ? '#dc2626' : '#475569'};">Exp: <strong>${escapeHtml(expDt)}</strong></div>` : (!inDt ? '<span class="muted">-</span>' : '')}
        </td>
        <td><span class="badge badge-blue">${escapeHtml(p.status)}</span></td>
        <td onclick="event.stopPropagation()"><button class="btn btn-secondary btn-sm" onclick="openProductModal('${p.id}')">Edit</button></td>
      </tr>
    `;
  }).join('');
}

function updateProductsTable() {
  const list = getFilteredProducts();
  const tbody = document.getElementById('prd-table-tbody');
  if (tbody) tbody.innerHTML = renderProductRowsHtml(list);
  const titleEl = document.getElementById('prd-card-title');
  if (titleEl) titleEl.textContent = `Products (${list.length}${state.productSearch ? ' / ' + state.products.length : ''})`;
}

function renderProducts() {
  const list = getFilteredProducts();
  return `
    <div class="card">
      <div class="card-header" style="flex-wrap:wrap;gap:8px;">
        <div id="prd-card-title" class="card-title">Products (${list.length}${state.productSearch ? ' / ' + state.products.length : ''})</div>
        <div class="flex" style="gap:8px;flex-wrap:wrap;">
          <input type="text" id="prd-search-input" value="${escapeHtml(state.productSearch || '')}" oninput="state.productSearch=this.value;updateProductsTable();" placeholder="🔍 Search SKU, name, category..." style="padding:6px 11px;border:1px solid var(--border);border-radius:8px;font-size:13px;min-width:210px;" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="create20SampleProducts()">⚡ Create 20 Products</button>
          <button type="button" class="btn btn-primary btn-sm" onclick="openProductModal()">+ Add Product</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr><th>SKU</th><th>Product Name</th><th>Category</th><th>Unit / Carton</th><th>Cost</th><th>Price</th><th>Stock</th><th>Dates</th><th>Status</th><th>Action</th></tr>
          </thead>
          <tbody id="prd-table-tbody">
            ${renderProductRowsHtml(list)}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

async function create20SampleProducts() {
  if (!confirm('Create 20 products with full info (SKU, Carton Size, Warehouse, Location, Stock In Date, Expiry) into your inventory?')) return;
  const whs = getWarehouses();
  const defWh = (whs[0] && whs[0].name) || 'Main Warehouse';
  const defLoc = (whs[0] && whs[0].location) || 'A-01';
  const todayStr = getLocalDateStr();
  const presets = [
    { name: 'A4 Copy Paper (500 Sheets)', category: 'Office Supplies', unit: 'ream', cartonSize: '5 reams / carton', reorderLevel: 10, cost: 3.20, price: 4.50, stock: 50, expiryDate: '2029-12-31' },
    { name: 'Blue Ballpoint Pen (Box 12)', category: 'Office Supplies', unit: 'box', cartonSize: '24 boxes / carton', reorderLevel: 10, cost: 1.80, price: 3.00, stock: 40, expiryDate: '2028-12-31' },
    { name: 'Heavy Duty Stapler', category: 'Office Supplies', unit: 'pcs', cartonSize: '20 pcs / carton', reorderLevel: 5, cost: 4.50, price: 7.50, stock: 20, expiryDate: '2030-12-31' },
    { name: 'Sticky Notes Pack', category: 'Office Supplies', unit: 'pack', cartonSize: '48 packs / carton', reorderLevel: 10, cost: 0.90, price: 1.80, stock: 60, expiryDate: '2028-12-31' },
    { name: 'Whiteboard Marker Set', category: 'Office Supplies', unit: 'set', cartonSize: '24 sets / carton', reorderLevel: 8, cost: 2.40, price: 4.20, stock: 30, expiryDate: '2028-06-30' },
    { name: 'Wireless Mouse 2.4GHz', category: 'Electronics', unit: 'pcs', cartonSize: '20 pcs / carton', reorderLevel: 5, cost: 8.50, price: 14.00, stock: 25, expiryDate: '2030-12-31' },
    { name: 'USB-C Fast Charging Cable', category: 'Electronics', unit: 'pcs', cartonSize: '50 pcs / carton', reorderLevel: 10, cost: 2.80, price: 6.00, stock: 45, expiryDate: '2030-12-31' },
    { name: 'Mechanical Keyboard', category: 'Electronics', unit: 'pcs', cartonSize: '10 pcs / carton', reorderLevel: 3, cost: 24.00, price: 39.00, stock: 12, expiryDate: '2030-12-31' },
    { name: 'LED Desk Lamp', category: 'Electronics', unit: 'pcs', cartonSize: '12 pcs / carton', reorderLevel: 4, cost: 11.00, price: 18.50, stock: 15, expiryDate: '2030-12-31' },
    { name: '64GB USB Flash Drive', category: 'Electronics', unit: 'pcs', cartonSize: '40 pcs / carton', reorderLevel: 8, cost: 5.50, price: 9.90, stock: 35, expiryDate: '2030-12-31' },
    { name: 'Bottled Drinking Water 500ml (Case 24)', category: 'Food & Beverage', unit: 'case', cartonSize: '24 bottles / case', reorderLevel: 10, cost: 3.50, price: 5.50, stock: 30, expiryDate: '2027-12-31' },
    { name: 'Arabica Coffee Beans 500g', category: 'Food & Beverage', unit: 'bag', cartonSize: '12 bags / carton', reorderLevel: 5, cost: 7.50, price: 12.50, stock: 20, expiryDate: '2027-09-30' },
    { name: 'Green Tea Box (25 Bags)', category: 'Food & Beverage', unit: 'box', cartonSize: '24 boxes / carton', reorderLevel: 6, cost: 2.20, price: 4.00, stock: 25, expiryDate: '2027-11-30' },
    { name: 'Instant Noodle Cup (Pack 6)', category: 'Food & Beverage', unit: 'pack', cartonSize: '12 packs / carton', reorderLevel: 8, cost: 3.00, price: 4.80, stock: 28, expiryDate: '2027-08-31' },
    { name: 'Energy Drink 250ml (Case 24)', category: 'Food & Beverage', unit: 'case', cartonSize: '24 cans / case', reorderLevel: 5, cost: 14.00, price: 21.00, stock: 16, expiryDate: '2027-10-31' },
    { name: 'Packing Tape 48mm', category: 'General', unit: 'roll', cartonSize: '36 rolls / carton', reorderLevel: 12, cost: 0.85, price: 1.50, stock: 80, expiryDate: '2029-06-30' },
    { name: 'Cardboard Shipping Box (Medium)', category: 'General', unit: 'pcs', cartonSize: '25 pcs / bundle', reorderLevel: 20, cost: 0.65, price: 1.20, stock: 100, expiryDate: '2030-12-31' },
    { name: 'Hand Sanitizer 500ml', category: 'General', unit: 'bottle', cartonSize: '12 bottles / carton', reorderLevel: 10, cost: 2.50, price: 4.50, stock: 30, expiryDate: '2028-03-31' },
    { name: 'Microfiber Cleaning Cloth', category: 'General', unit: 'pcs', cartonSize: '50 pcs / carton', reorderLevel: 10, cost: 0.75, price: 1.60, stock: 45, expiryDate: '2030-12-31' },
    { name: 'Thermal Receipt Paper Roll', category: 'General', unit: 'roll', cartonSize: '50 rolls / carton', reorderLevel: 15, cost: 0.95, price: 1.90, stock: 60, expiryDate: '2029-12-31' }
  ];

  openModal('Creating 20 Products', `
    <div style="text-align:center;padding:16px 8px;">
      <div class="sync-icon" style="font-size:28px;animation:spin 0.8s linear infinite;margin-bottom:10px;">↻</div>
      <div id="bulk-prd-status" style="font-weight:700;">Creating product 1 / ${presets.length}...</div>
      <div class="muted mt-1">Please wait while saving to your inventory.</div>
    </div>
  `);

  let created = 0;
  for (let i = 0; i < presets.length; i++) {
    const stEl = document.getElementById('bulk-prd-status');
    if (stEl) stEl.textContent = `Creating product ${i + 1} / ${presets.length}...`;
    const item = presets[i];
    const wh = whs[i % whs.length] || { name: defWh, location: defLoc };
    const res = await apiRequest('saveProduct', {
      companyId: state.user.companyId,
      sku: generateAutoSku(),
      name: item.name,
      category: item.category,
      unit: item.unit,
      cartonSize: item.cartonSize,
      warehouse: wh.name,
      location: wh.location,
      stockInDate: todayStr,
      expiryDate: item.expiryDate,
      actorName: state.user ? state.user.name : 'System',
      reorderLevel: item.reorderLevel,
      cost: item.cost,
      price: item.price,
      stock: item.stock,
      status: 'Active'
    });
    if (res && res.ok && res.product) {
      state.products.push(res.product);
      created++;
    }
  }
  saveLocalCache();
  updateBadges();
  closeModal();
  renderCurrentPage();
  showToast(`Created ${created} products!`, created > 0 ? 'success' : 'error');
}

function getProductCategories() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  let saved = [];
  try {
    const raw = localStorage.getItem('sc_product_categories_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) saved = parsed;
    }
  } catch (e) {}
  if (saved.length === 0) saved = ['General', 'Electronics', 'Office Supplies', 'Food & Beverage'];
  const set = new Set(saved.map(x => String(x || '').trim()).filter(Boolean));
  (state.products || []).forEach(p => {
    const c = String(p.category || '').trim();
    if (c) set.add(c);
  });
  return Array.from(set);
}

function saveProductCategories(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  const clean = Array.from(new Set(list.map(x => String(x || '').trim()).filter(Boolean)));
  try { localStorage.setItem('sc_product_categories_' + cid, JSON.stringify(clean)); } catch (e) {}
}

function generateAutoSku() {
  let maxNum = 0;
  (state.products || []).forEach(p => {
    const m = String(p.sku || '').match(/(\d+)\s*$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  const next = Math.max(maxNum + 1, (state.products || []).length + 1);
  return 'SKU-' + String(next).padStart(4, '0');
}

function renderWarehousesPage() {
  const warehouses = getWarehouses();
  return `
    <div class="card">
      <div class="card-header">
        <div>
          <div class="card-title">Warehouse Locations (${warehouses.length})</div>
          <div class="muted">Set storage zones (Warehouse Name + Location Number) for keeping stock</div>
        </div>
      </div>
      <form onsubmit="addWarehouseZone(event)" class="flex" style="gap:8px;flex-wrap:wrap;margin-bottom:14px;align-items:flex-end;">
        <div class="form-group" style="margin-bottom:0;flex:1;min-width:160px;">
          <label style="font-size:11.5px;">Warehouse Name</label>
          <input type="text" id="wh-name-inp" placeholder="e.g. Main Warehouse, Cold Room" required />
        </div>
        <div class="form-group" style="margin-bottom:0;width:140px;">
          <label style="font-size:11.5px;">Location Number</label>
          <input type="text" id="wh-loc-inp" placeholder="e.g. A-01, R2-S3" required />
        </div>
        <div class="form-group" style="margin-bottom:0;flex:1;min-width:200px;">
          <label style="font-size:11.5px;">GPS Location (Lat, Lng)</label>
          <div class="flex" style="gap:6px;">
            <input type="text" id="wh-gps-inp" placeholder="e.g. 11.556374, 104.928209" style="flex:1;" />
            <button type="button" class="btn btn-secondary btn-sm" onclick="fillWarehouseGpsInput('wh-gps-inp')" title="Use current GPS">📍 GPS</button>
          </div>
        </div>
        <button type="submit" class="btn btn-primary btn-sm">+ Add Location</button>
      </form>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Warehouse Name</th><th>Location Number</th><th>GPS Location</th><th>Products Stored</th><th>Action</th></tr></thead>
          <tbody>
            ${warehouses.length === 0 ? '<tr><td colspan="5" class="muted">No warehouse locations yet.</td></tr>' : warehouses.map(w => {
              const count = state.products.filter(p => (p.warehouse || '') === w.name && (p.location || '') === w.location).length;
              return `
                <tr>
                  <td><strong>🏭 ${escapeHtml(w.name)}</strong></td>
                  <td><code>${escapeHtml(w.location)}</code></td>
                  <td>${w.gps ? `<a href="https://maps.google.com/?q=${encodeURIComponent(w.gps)}" target="_blank" rel="noopener" style="color:var(--primary);font-weight:600;text-decoration:none;font-size:12.5px;">📍 ${escapeHtml(w.gps)} ↗</a>` : '<span class="muted" style="font-size:12px;">Not set</span>'}</td>
                  <td><span class="badge badge-blue">${count} product${count !== 1 ? 's' : ''}</span></td>
                  <td>
                    <div class="flex" style="gap:6px;">
                      <button type="button" class="btn btn-secondary btn-sm" onclick="openEditWarehouseZoneModal('${w.id}')">✏️ Edit</button>
                      <button type="button" class="btn btn-ghost btn-sm" style="color:#dc2626;" onclick="deleteWarehouseZone('${w.id}')">Delete</button>
                    </div>
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function openProductDetailModal(productId) {
  const p = state.products.find(x => x.id === productId);
  if (!p) return;
  const inDt = p.stockInDate ? normalizeAttDate(p.stockInDate) : '-';
  const expDt = p.expiryDate ? normalizeAttDate(p.expiryDate) : '-';
  const todayStr = getLocalDateStr();
  const isExpired = p.expiryDate && expDt !== '-' && expDt < todayStr;
  const isLow = Number(p.stock) <= Number(p.reorderLevel);

  openModal(`${p.name}`, `
    <div style="display:flex;flex-direction:column;gap:14px;">
      <div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap;padding:14px;border-radius:12px;background:linear-gradient(135deg,#f8fafc,#eff6ff);border:1px solid #dbeafe;">
        ${p.imageUrl
          ? `<img src="${escapeHtml(p.imageUrl)}" onclick="openMediaFullModal('image','${escapeHtml(p.imageUrl)}')" style="width:96px;height:96px;object-fit:cover;border-radius:12px;border:1px solid var(--border);cursor:pointer;flex-shrink:0;" title="Click to zoom" />`
          : `<div style="width:96px;height:96px;border-radius:12px;background:#fff;border:1px solid var(--border);display:flex;align-items:center;justify-content:center;font-size:38px;flex-shrink:0;">📦</div>`}
        <div style="flex:1;min-width:180px;">
          <div class="flex" style="gap:6px;flex-wrap:wrap;margin-bottom:6px;">
            <code style="font-size:12px;font-weight:700;background:#fff;padding:2px 8px;border-radius:6px;border:1px solid var(--border);">${escapeHtml(p.sku)}</code>
            <span class="badge badge-purple">${escapeHtml(p.category || 'General')}</span>
            <span class="badge badge-blue">${escapeHtml(p.status || 'Active')}</span>
          </div>
          <div style="font-size:18px;font-weight:800;color:#0f172a;margin-bottom:4px;">${escapeHtml(p.name)}</div>
          <div class="muted" style="font-size:12.5px;">
            ${(p.warehouse || p.location) ? `🏭 <strong>${escapeHtml(p.warehouse || '-')}</strong>${p.location ? ` • Location: <code>${escapeHtml(p.location)}</code>` : ''}` : '🏭 No warehouse location set'}
          </div>
        </div>
        <div style="text-align:right;">
          <div class="muted" style="font-size:11px;">Sale Price</div>
          <strong style="font-size:22px;color:var(--primary);">${formatMoney(p.price)}</strong>
        </div>
      </div>

      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;">
        <div style="padding:10px 12px;border-radius:10px;border:1px solid var(--border);background:#fff;">
          <div class="muted" style="font-size:11px;">Current Stock</div>
          <div style="font-size:16px;font-weight:800;color:${isLow ? '#dc2626' : '#16a34a'};margin-top:2px;">${p.stock} ${escapeHtml(p.unit)}</div>
          <div class="muted" style="font-size:11px;">Reorder Level: ${p.reorderLevel}</div>
        </div>
        <div style="padding:10px 12px;border-radius:10px;border:1px solid var(--border);background:#fff;">
          <div class="muted" style="font-size:11px;">Cost Price</div>
          <div style="font-size:16px;font-weight:800;color:#0f172a;margin-top:2px;">${formatMoney(p.cost)}</div>
          <div class="muted" style="font-size:11px;">Unit: ${escapeHtml(p.unit)}</div>
        </div>
        <div style="padding:10px 12px;border-radius:10px;border:1px solid var(--border);background:#fff;">
          <div class="muted" style="font-size:11px;">Size Cartons</div>
          <div style="font-size:14px;font-weight:700;color:#0f172a;margin-top:4px;">${escapeHtml(p.cartonSize || '-')}</div>
        </div>
        <div style="padding:10px 12px;border-radius:10px;border:1px solid var(--border);background:#fff;">
          <div class="muted" style="font-size:11px;">Stock In / Expired Date</div>
          <div style="font-size:12.5px;color:#0f172a;margin-top:4px;">In: <strong>${escapeHtml(inDt)}</strong></div>
          <div style="font-size:12.5px;color:${isExpired ? '#dc2626' : '#0f172a'};">Exp: <strong>${escapeHtml(expDt)}</strong></div>
        </div>
      </div>

      <div class="flex" style="justify-content:flex-end;gap:8px;">
        <button type="button" class="btn btn-secondary" onclick="closeModal()">Close</button>
        <button type="button" class="btn btn-primary" onclick="openProductModal('${p.id}')">✏️ Edit Product</button>
      </div>
    </div>
  `, true);
  if (showRouteMap) {
    setTimeout(() => initSaleOrderDetailMap(o.id), 40);
  }
}

function initSaleOrderDetailMap(orderId) {
  const el = document.getElementById('so-detail-map');
  if (!el || typeof window.L === 'undefined') return;
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (window._soDetailLeafletMap) {
    try { window._soDetailLeafletMap.remove(); } catch (e) {}
    window._soDetailLeafletMap = null;
  }
  const whOrigin = getLogisticsWarehouseOrigin();
  const custPos = resolveOrderLatLng(o, 0);
  const map = L.map('so-detail-map', { zoomControl: true }).setView([custPos.lat, custPos.lng], 13);
  window._soDetailLeafletMap = map;
  L.tileLayer('https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' }).addTo(map);
  const whIcon = L.divIcon({
    className: 'custom-wh-pin',
    html: '<div style="background:#0f172a;color:#fff;padding:3px 7px;border-radius:7px;font-size:11px;font-weight:700;white-space:nowrap;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">🏭 Warehouse</div>',
    iconSize: [86, 24],
    iconAnchor: [43, 12]
  });
  const custIcon = L.divIcon({
    className: 'custom-ord-pin',
    html: '<div style="width:26px;height:26px;border-radius:50%;background:#2563eb;color:#fff;font-weight:800;font-size:12px;display:flex;align-items:center;justify-content:center;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">📍</div>',
    iconSize: [26, 26],
    iconAnchor: [13, 13]
  });
  L.marker([whOrigin.lat, whOrigin.lng], { icon: whIcon }).addTo(map).bindTooltip(escapeHtml(whOrigin.name || 'Warehouse'));
  L.marker([custPos.lat, custPos.lng], { icon: custIcon }).addTo(map).bindTooltip(`${escapeHtml(o.orderNo)} • ${escapeHtml(o.customerName)}`);
  L.polyline([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]], { color: '#2563eb', weight: 4, opacity: 0.85, dashArray: '8, 6' }).addTo(map);
  map.fitBounds(L.latLngBounds([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]]), { padding: [36, 36], maxZoom: 15 });
}

function getWarehouses() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_warehouses_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (e) {}
  return [{ id: 'wh_default_1', name: 'Main Warehouse', location: 'A-01' }];
}

function saveWarehouses(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_warehouses_' + cid, JSON.stringify(list)); } catch (e) {}
}

function fillWarehouseGpsInput(inputId) {
  if (!navigator.geolocation) {
    return showToast('Geolocation is not supported on this device.', 'error');
  }
  showToast('Getting GPS location...', 'info');
  navigator.geolocation.getCurrentPosition(
    (pos) => {
      const coords = `${pos.coords.latitude.toFixed(6)}, ${pos.coords.longitude.toFixed(6)}`;
      const inp = document.getElementById(inputId);
      if (inp) inp.value = coords;
      showToast('GPS captured: ' + coords, 'success');
    },
    (err) => {
      showToast('Could not get GPS: ' + (err.message || 'Permission denied'), 'error');
    },
    { enableHighAccuracy: true, timeout: 10000 }
  );
}

function addWarehouseZone(e) {
  e.preventDefault();
  const name = (document.getElementById('wh-name-inp')?.value || '').trim();
  const location = (document.getElementById('wh-loc-inp')?.value || '').trim();
  const gps = (document.getElementById('wh-gps-inp')?.value || '').trim();
  if (!name || !location) return;
  const list = getWarehouses();
  if (list.some(w => w.name.toLowerCase() === name.toLowerCase() && w.location.toLowerCase() === location.toLowerCase())) {
    return showToast('This warehouse & location already exists.', 'error');
  }
  list.push({ id: 'wh_' + Date.now(), name, location, gps });
  saveWarehouses(list);
  renderCurrentPage();
  showToast(`Added ${name} (${location})!`, 'success');
}

function openEditWarehouseZoneModal(whId) {
  const list = getWarehouses();
  const w = list.find(x => x.id === whId);
  if (!w) return;
  openModal(`Edit Warehouse Location — ${w.name}`, `
    <form onsubmit="saveEditWarehouseZone(event, '${whId}')">
      <div class="form-group">
        <label>Warehouse Name</label>
        <input type="text" id="edit-wh-name" value="${escapeHtml(w.name)}" required />
      </div>
      <div class="form-group">
        <label>Location Number</label>
        <input type="text" id="edit-wh-loc" value="${escapeHtml(w.location)}" required />
      </div>
      <div class="form-group">
        <label>GPS Location (Lat, Lng)</label>
        <div class="flex" style="gap:6px;">
          <input type="text" id="edit-wh-gps" value="${escapeHtml(w.gps || '')}" placeholder="e.g. 11.556374, 104.928209" style="flex:1;" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="fillWarehouseGpsInput('edit-wh-gps')">📍 Use GPS</button>
        </div>
      </div>
      <button type="submit" class="btn btn-primary btn-full">💾 Save Warehouse Location</button>
    </form>
  `);
}

function saveEditWarehouseZone(e, whId) {
  e.preventDefault();
  const list = getWarehouses();
  const idx = list.findIndex(x => x.id === whId);
  if (idx < 0) return;
  list[idx] = {
    ...list[idx],
    name: (document.getElementById('edit-wh-name')?.value || '').trim(),
    location: (document.getElementById('edit-wh-loc')?.value || '').trim(),
    gps: (document.getElementById('edit-wh-gps')?.value || '').trim()
  };
  saveWarehouses(list);
  closeModal();
  renderCurrentPage();
  showToast('Warehouse location updated!', 'success');
}

function deleteWarehouseZone(whId) {
  const list = getWarehouses().filter(w => w.id !== whId);
  saveWarehouses(list);
  renderCurrentPage();
  showToast('Warehouse location removed.', 'info');
}

function onProductWarehouseChange(whName) {
  const locSel = document.getElementById('prd-location');
  if (!locSel) return;
  const zones = getWarehouses().filter(w => !whName || w.name === whName);
  locSel.innerHTML = `<option value="">-- Select Location --</option>` +
    zones.map(w => `<option value="${escapeHtml(w.location)}">${escapeHtml(w.location)}</option>`).join('');
  if (zones.length === 1) locSel.value = zones[0].location;
}

function openProductModal(productId = '') {
  const p = productId ? state.products.find(x => x.id === productId) : null;
  const categories = getProductCategories();
  const currentCat = p ? (p.category || 'General') : (categories[0] || 'General');
  const autoSku = p ? p.sku : generateAutoSku();
  const warehouses = getWarehouses();
  const whNames = Array.from(new Set(warehouses.map(w => w.name)));
  const curWh = p ? (p.warehouse || '') : (whNames[0] || '');
  const curLoc = p ? (p.location || '') : '';
  const locOptions = warehouses.filter(w => !curWh || w.name === curWh).map(w => w.location);
  if (curLoc && !locOptions.includes(curLoc)) locOptions.push(curLoc);
  window._pendingProductImage = null;
  const curImg = p && p.imageUrl ? p.imageUrl : '';
  openModal(p ? 'Edit Product' : 'Add New Product', `
    <form onsubmit="submitProduct(event, '${productId}')">
      <div style="display:flex;align-items:center;gap:12px;margin-bottom:12px;padding:10px;border:1px solid var(--border);border-radius:10px;background:var(--surface-alt);">
        <div id="prd-image-preview" style="width:58px;height:58px;border-radius:10px;border:1px solid var(--border);background:#fff;overflow:hidden;display:flex;align-items:center;justify-content:center;flex-shrink:0;">
          ${curImg ? `<img src="${escapeHtml(curImg)}" style="width:100%;height:100%;object-fit:cover;" />` : `<span style="font-size:24px;">📦</span>`}
        </div>
        <div style="flex:1;">
          <div style="font-size:12.5px;font-weight:700;margin-bottom:4px;">Product Image</div>
          <input type="file" id="prd-image-file" accept="image/*" class="hidden" onchange="handleProductImageSelect(event)" />
          <div class="flex" style="gap:6px;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('prd-image-file').click()">📷 Upload Image</button>
            ${curImg ? `<button type="button" class="btn btn-ghost btn-sm" style="color:#dc2626;" onclick="clearProductImage()">Remove</button>` : ''}
          </div>
        </div>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>SKU (Auto)</label>
          <input type="text" id="prd-sku" value="${escapeHtml(autoSku)}" required />
        </div>
        <div class="form-group">
          <label>Category</label>
          <select id="prd-cat" required>
            ${categories.map(c => `<option value="${escapeHtml(c)}" ${c === currentCat ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="form-group"><label>Product Name</label><input type="text" id="prd-name" value="${p ? escapeHtml(p.name) : ''}" required /></div>
      <div class="form-row">
        <div class="form-group">
          <label>Warehouse</label>
          <select id="prd-warehouse" onchange="onProductWarehouseChange(this.value)">
            <option value="">-- Select Warehouse --</option>
            ${whNames.map(wn => `<option value="${escapeHtml(wn)}" ${wn === curWh ? 'selected' : ''}>${escapeHtml(wn)}</option>`).join('')}
          </select>
        </div>
        <div class="form-group">
          <label>Location Number</label>
          <select id="prd-location">
            <option value="">-- Select Location --</option>
            ${locOptions.map(ln => `<option value="${escapeHtml(ln)}" ${ln === curLoc ? 'selected' : ''}>${escapeHtml(ln)}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="form-row">
        <div class="form-group"><label>Unit</label><input type="text" id="prd-unit" value="${p ? escapeHtml(p.unit) : 'pcs'}" required /></div>
        <div class="form-group"><label>Size Cartons</label><input type="text" id="prd-carton" value="${p ? escapeHtml(p.cartonSize || '') : ''}" placeholder="e.g. 24 pcs / carton (40×30×25 cm)" /></div>
      </div>
      <div class="form-row">
        <div class="form-group"><label>Reorder Level</label><input type="number" id="prd-reorder" value="${p ? p.reorderLevel : 5}" required /></div>
        <div class="form-group"><label>Cost ($)</label><input type="number" step="0.01" id="prd-cost" value="${p ? p.cost : 0}" required /></div>
      </div>
      <div class="form-row">
        <div class="form-group"><label>Sale Price ($)</label><input type="number" step="0.01" id="prd-price" value="${p ? p.price : 0}" required /></div>
        ${p ? '<div class="form-group"></div>' : `<div class="form-group"><label>Opening Stock</label><input type="number" id="prd-stock" value="0" /></div>`}
      </div>
      <div class="form-row">
        <div class="form-group"><label>Stock In Date (Auto)</label><input type="date" id="prd-stock-in-date" value="${p && p.stockInDate ? escapeHtml(normalizeAttDate(p.stockInDate)) : getLocalDateStr()}" /></div>
        <div class="form-group"><label>Expired Date</label><input type="date" id="prd-expiry-date" value="${p && p.expiryDate ? escapeHtml(normalizeAttDate(p.expiryDate)) : ''}" /></div>
      </div>
      <button type="submit" id="prd-save-btn" class="btn btn-primary btn-full">Save Product</button>
    </form>
  `);
}

function handleProductImageSelect(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file || !file.type.startsWith('image/')) return;
  const reader = new FileReader();
  reader.onload = async () => {
    const compressed = await compressImageDataUrl(reader.result);
    window._pendingProductImage = { name: file.name, dataUrl: compressed, cleared: false };
    const prev = document.getElementById('prd-image-preview');
    if (prev) prev.innerHTML = `<img src="${compressed}" style="width:100%;height:100%;object-fit:cover;" />`;
  };
  reader.readAsDataURL(file);
}

function clearProductImage() {
  window._pendingProductImage = { cleared: true, dataUrl: '' };
  const prev = document.getElementById('prd-image-preview');
  if (prev) prev.innerHTML = `<span style="font-size:24px;">📦</span>`;
}

async function submitProduct(e, id) {
  e.preventDefault();
  const btn = document.getElementById('prd-save-btn');
  if (btn) { btn.disabled = true; btn.textContent = 'Saving...'; }

  const existing = id ? state.products.find(x => x.id === id) : null;
  let imageUrl = existing ? (existing.imageUrl || '') : '';
  if (window._pendingProductImage) {
    if (window._pendingProductImage.cleared) {
      imageUrl = '';
    } else if (window._pendingProductImage.dataUrl) {
      imageUrl = window._pendingProductImage.dataUrl;
      const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
      if (state.sheetUrl || isAppsScriptHost) {
        try {
          if (btn) btn.textContent = 'Uploading image...';
          const up = await apiRequest('uploadChatMedia', {
            base64Data: String(imageUrl).replace(/^data:.*?;base64,/, ''),
            mimeType: 'image/jpeg',
            fileName: window._pendingProductImage.name || 'product.jpg',
            folderId: state.driveFolderId || ''
          });
          if (up && up.ok && up.imageUrl) imageUrl = up.imageUrl;
        } catch (err) {}
      }
    }
  }

  const payload = {
    id: id || undefined,
    companyId: state.user.companyId,
    sku: document.getElementById('prd-sku').value,
    name: document.getElementById('prd-name').value,
    category: document.getElementById('prd-cat').value,
    unit: document.getElementById('prd-unit').value,
    cartonSize: document.getElementById('prd-carton').value.trim(),
    imageUrl,
    stockInDate: document.getElementById('prd-stock-in-date')?.value || getLocalDateStr(),
    expiryDate: document.getElementById('prd-expiry-date')?.value || '',
    warehouse: document.getElementById('prd-warehouse')?.value || '',
    location: document.getElementById('prd-location')?.value || '',
    actorName: state.user ? state.user.name : 'System',
    reorderLevel: document.getElementById('prd-reorder').value,
    cost: document.getElementById('prd-cost').value,
    price: document.getElementById('prd-price').value,
    stock: document.getElementById('prd-stock') ? document.getElementById('prd-stock').value : undefined,
    status: 'Active'
  };
  const res = await apiRequest('saveProduct', payload);
  if (btn) { btn.disabled = false; btn.textContent = 'Save Product'; }
  if (res.ok) {
    window._pendingProductImage = null;
    if (id) {
      const idx = state.products.findIndex(x => x.id === id);
      if (idx >= 0) state.products[idx] = res.product;
    } else {
      state.products.push(res.product);
    }
    closeModal();
    updateBadges();
    renderCurrentPage();
    showToast('Product saved', 'success');
  }
}

// ==========================================
// 6. STOCK CONTROLLER
// ==========================================

function setStockTab(tab) {
  state.stockTab = tab;
  renderCurrentPage();
}

function getCycleCountStore() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_cycle_counts_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (e) {}
  return { nextRoundNumber: 1, nextCountDate: '', nextCategory: 'All', activeRound: null, history: [] };
}

function saveCycleCountStore(store) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_cycle_counts_' + cid, JSON.stringify(store)); } catch (e) {}
}

function renderStockController() {
  const lowStock = state.products.filter(p => Number(p.stock) <= Number(p.reorderLevel));
  const activeTab = state.stockTab || 'levels';
  const ccStore = getCycleCountStore();
  const activeRound = ccStore.activeRound;

  const pendingStockConfirms = (state.saleOrders || []).filter(o => o.stage === 'StockControllerCheck');
  let contentHtml = '';
  if (activeTab === 'levels') {
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div class="card-title">Current Inventory Levels (${state.products.length})</div>
          <button class="btn btn-primary btn-sm" onclick="openStockMovementModal()">+ Stock In / Out</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Product</th><th>Stock</th><th>Reorder</th><th>Quick Action</th></tr></thead>
            <tbody>
              ${state.products.length === 0 ? '<tr><td colspan="4" class="muted">No products found.</td></tr>' : state.products.map(p => `
                <tr>
                  <td><strong>${escapeHtml(p.name)}</strong><div class="muted">${escapeHtml(p.sku)} • ${escapeHtml(p.category || 'General')}</div></td>
                  <td><span class="badge ${Number(p.stock) <= Number(p.reorderLevel) ? 'badge-red' : 'badge-green'}">${p.stock} ${escapeHtml(p.unit)}</span></td>
                  <td>${p.reorderLevel}</td>
                  <td><button class="btn btn-secondary btn-sm" onclick="openStockMovementModal('${p.id}')">Adjust</button></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (activeTab === 'ledger') {
    contentHtml = `
      <div class="card">
        <div class="card-header"><div class="card-title">Stock Movement Ledger (${state.stockMovements.length})</div></div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Time</th><th>Product</th><th>Type</th><th>Qty</th><th>Stock</th><th>Reason</th></tr></thead>
            <tbody>
              ${state.stockMovements.length === 0 ? '<tr><td colspan="6" class="muted">No stock movements recorded yet.</td></tr>' : [...state.stockMovements].reverse().slice(0, 50).map(m => `
                <tr>
                  <td class="muted">${formatTime(m.createdAt)}</td>
                  <td>${escapeHtml(m.productName)}</td>
                  <td><span class="badge ${m.type === 'IN' ? 'badge-green' : m.type === 'OUT' ? 'badge-red' : 'badge-blue'}">${m.type}</span></td>
                  <td>${m.qty}</td>
                  <td>${m.previousStock} → <strong>${m.newStock}</strong></td>
                  <td class="muted">${escapeHtml(m.reason)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (activeTab === 'cycle') {
    const cats = ['All', ...getProductCategories()];
    const q = String(state.cycleCountSearch || '').trim().toLowerCase();
    const countedCount = activeRound ? activeRound.items.filter(it => it.countedQty !== '' && it.countedQty !== null && it.countedQty !== undefined).length : 0;
    const filteredItems = activeRound
      ? activeRound.items.filter(it => !q || String(it.name || '').toLowerCase().includes(q) || String(it.sku || '').toLowerCase().includes(q))
      : [];

    contentHtml = `
      <div class="card">
        <div class="card-header" style="flex-wrap:wrap;gap:10px;">
          <div>
            <div class="card-title">Cycle Count — ${activeRound ? `Round #${activeRound.roundNumber} (In Progress)` : `Next: Round #${ccStore.nextRoundNumber || 1}`}</div>
            <div class="muted">${activeRound ? `Started by ${escapeHtml(activeRound.startedBy)} • ${formatTime(activeRound.startedAt)} • Counted ${countedCount} / ${activeRound.items.length}` : 'Set next round date/category and start physical quantity counting'}</div>
          </div>
          ${!activeRound ? `
            <button type="button" class="btn btn-primary btn-sm" onclick="startCycleCountRound()">▶ Start Count (Round #${ccStore.nextRoundNumber || 1})</button>
          ` : `
            <div class="flex" style="gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary btn-sm" onclick="saveCycleCountProgress()">💾 Save Progress</button>
              <button type="button" class="btn btn-success btn-sm" onclick="completeCycleCountRound(true)">✅ Complete &amp; Apply Stock</button>
              <button type="button" class="btn btn-ghost btn-sm" style="color:#dc2626;" onclick="cancelCycleCountRound()">✕ Cancel</button>
            </div>
          `}
        </div>

        <div style="background:var(--surface-alt);border:1px solid var(--border);border-radius:10px;padding:12px;margin-bottom:14px;">
          <div style="font-size:12px;font-weight:700;color:#0f172a;margin-bottom:8px;">📅 Set Data Count for Next Round</div>
          <div class="flex" style="gap:10px;flex-wrap:wrap;align-items:flex-end;">
            <div class="form-group" style="margin-bottom:0;min-width:170px;">
              <label style="font-size:11.5px;">Next Count Date</label>
              <input type="date" id="cc-next-date" value="${escapeHtml(ccStore.nextCountDate || '')}" />
            </div>
            <div class="form-group" style="margin-bottom:0;min-width:170px;">
              <label style="font-size:11.5px;">Category Scope</label>
              <select id="cc-next-cat">
                ${cats.map(c => `<option value="${escapeHtml(c)}" ${(ccStore.nextCategory || 'All') === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
              </select>
            </div>
            <button type="button" class="btn btn-secondary btn-sm" onclick="saveCycleCountSchedule()">💾 Save Next Round</button>
          </div>
        </div>

        ${activeRound ? `
          <div class="flex-between" style="margin-bottom:10px;gap:8px;flex-wrap:wrap;">
            <input type="text" id="cc-search-input" value="${escapeHtml(state.cycleCountSearch || '')}" oninput="state.cycleCountSearch=this.value;renderCurrentPage();" placeholder="🔍 Search SKU or product..." style="padding:7px 11px;border:1px solid var(--border);border-radius:8px;font-size:13px;min-width:220px;" />
            <span class="badge badge-blue">Counted: ${countedCount} / ${activeRound.items.length}</span>
          </div>
          <div class="table-wrap">
            <table>
              <thead>
                <tr><th>Product</th><th>System Qty</th><th>Counted Qty</th><th>Diff</th><th>Note</th></tr>
              </thead>
              <tbody>
                ${filteredItems.length === 0 ? '<tr><td colspan="5" class="muted">No matching products.</td></tr>' : filteredItems.map(it => {
                  const hasVal = it.countedQty !== '' && it.countedQty !== null && it.countedQty !== undefined;
                  const diff = hasVal ? Number(it.countedQty) - Number(it.systemQty) : null;
                  const diffHtml = diff === null
                    ? '<span class="muted">-</span>'
                    : diff === 0
                      ? '<span class="badge badge-green">0</span>'
                      : diff > 0
                        ? `<span class="badge badge-blue">+${diff}</span>`
                        : `<span class="badge badge-red">${diff}</span>`;
                  return `
                    <tr>
                      <td><strong>${escapeHtml(it.name)}</strong><div class="muted">${escapeHtml(it.sku)} • ${escapeHtml(it.category || 'General')}</div></td>
                      <td><strong>${it.systemQty}</strong> ${escapeHtml(it.unit)}</td>
                      <td>
                        <input type="number" min="0" step="1" value="${hasVal ? escapeHtml(String(it.countedQty)) : ''}" placeholder="Qty..."
                          oninput="updateCycleCountItem('${it.productId}', 'countedQty', this.value)"
                          style="width:90px;padding:5px 8px;border:1px solid var(--border);border-radius:8px;font-size:13px;font-weight:700;" />
                      </td>
                      <td id="cc-diff-${it.productId}">${diffHtml}</td>
                      <td>
                        <input type="text" value="${escapeHtml(it.note || '')}" placeholder="Note..."
                          oninput="updateCycleCountItem('${it.productId}', 'note', this.value)"
                          style="width:140px;padding:5px 8px;border:1px solid var(--border);border-radius:8px;font-size:12.5px;" />
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        ` : ''}
      </div>

      <div class="card">
        <div class="card-header"><div class="card-title">Past Cycle Count Rounds (${(ccStore.history || []).length})</div></div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Round</th><th>Completed</th><th>Staff</th><th>Counted</th><th>Next Round Date</th><th>Action</th></tr></thead>
            <tbody>
              ${(ccStore.history || []).length === 0 ? '<tr><td colspan="6" class="muted">No completed cycle counts yet.</td></tr>' : [...ccStore.history].reverse().map(h => `
                <tr>
                  <td><strong>Round #${h.roundNumber}</strong></td>
                  <td class="muted">${formatTime(h.completedAt)}</td>
                  <td>${escapeHtml(h.completedBy || h.startedBy)}</td>
                  <td><span class="badge badge-green">${h.countedItems} / ${h.totalItems}</span></td>
                  <td>${escapeHtml(h.nextCountDate || '-')}</td>
                  <td><button type="button" class="btn btn-secondary btn-sm" onclick="viewCycleCountHistory('${h.id}')">View</button></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (activeTab === 'confirmations') {
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">Stock Controller Confirmations (${pendingStockConfirms.length})</div>
            <div class="muted">Verify deducted warehouse stock from Sale Orders and confirm to continue to Logistics</div>
          </div>
        </div>
        ${pendingStockConfirms.length === 0 ? '<p class="muted">No orders waiting for Stock Controller confirmation.</p>' : pendingStockirmsHtml(pendingStockConfirms)}
      </div>
    `;
  }

  return `
    ${lowStock.length ? `
      <div class="card" style="border-color:var(--warning); background:var(--warning-soft);margin-bottom:14px;">
        <strong>⚠ Low Stock Alert (${lowStock.length} items):</strong>
        ${lowStock.map(p => `<span class="badge badge-red" style="margin-left:6px;">${escapeHtml(p.name)}: ${p.stock} left</span>`).join('')}
      </div>
    ` : ''}

    <div class="settings-layout">
      <div class="card settings-menu">
        <button type="button" class="settings-menu-btn ${activeTab === 'levels' ? 'active' : ''}" onclick="setStockTab('levels')">
          <span>📦</span><span>Inventory Levels</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'confirmations' ? 'active' : ''}" onclick="setStockTab('confirmations')">
          <span>✅</span><span>Stock Confirm (${pendingStockConfirms.length})</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'ledger' ? 'active' : ''}" onclick="setStockTab('ledger')">
          <span>📒</span><span>Movement Ledger</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'cycle' ? 'active' : ''}" onclick="setStockTab('cycle')">
          <span>📋</span><span>Cycle Count</span>
        </button>
      </div>
      <div>
        ${contentHtml}
      </div>
    </div>
  `;
}

function saveCycleCountSchedule() {
  const store = getCycleCountStore();
  store.nextCountDate = document.getElementById('cc-next-date')?.value || '';
  store.nextCategory = document.getElementById('cc-next-cat')?.value || 'All';
  if (store.activeRound) store.activeRound.nextCountDate = store.nextCountDate;
  saveCycleCountStore(store);
  showToast('Next round count schedule saved!', 'success');
}

function startCycleCountRound() {
  const store = getCycleCountStore();
  if (store.activeRound) return;
  const nextDate = document.getElementById('cc-next-date')?.value || store.nextCountDate || '';
  const catScope = document.getElementById('cc-next-cat')?.value || store.nextCategory || 'All';
  store.nextCountDate = nextDate;
  store.nextCategory = catScope;

  const targetProducts = state.products.filter(p => catScope === 'All' || (p.category || 'General') === catScope);
  if (targetProducts.length === 0) {
    return showToast('No products found for the selected category.', 'error');
  }
  store.activeRound = {
    id: 'cc_' + Date.now(),
    roundNumber: store.nextRoundNumber || 1,
    startedBy: state.user ? state.user.name : 'Staff',
    startedAt: new Date().toISOString(),
    nextCountDate: nextDate,
    category: catScope,
    items: targetProducts.map(p => ({
      productId: p.id,
      sku: p.sku,
      name: p.name,
      unit: p.unit || 'pcs',
      category: p.category || 'General',
      systemQty: Number(p.stock || 0),
      countedQty: '',
      note: ''
    }))
  };
  saveCycleCountStore(store);
  renderCurrentPage();
  showToast(`Cycle Count Round #${store.activeRound.roundNumber} started!`, 'success');
}

function updateCycleCountItem(productId, field, value) {
  const store = getCycleCountStore();
  if (!store.activeRound) return;
  const item = store.activeRound.items.find(x => x.productId === productId);
  if (!item) return;
  item[field] = value;
  saveCycleCountStore(store);
  if (field === 'countedQty') {
    const cell = document.getElementById('cc-diff-' + productId);
    if (cell) {
      if (value === '' || value === null) {
        cell.innerHTML = '<span class="muted">-</span>';
      } else {
        const diff = Number(value) - Number(item.systemQty);
        cell.innerHTML = diff === 0
          ? '<span class="badge badge-green">0</span>'
          : diff > 0
            ? `<span class="badge badge-blue">+${diff}</span>`
            : `<span class="badge badge-red">${diff}</span>`;
      }
    }
  }
}

function saveCycleCountProgress() {
  const store = getCycleCountStore();
  if (!store.activeRound) return;
  store.nextCountDate = document.getElementById('cc-next-date')?.value || store.nextCountDate || '';
  store.activeRound.nextCountDate = store.nextCountDate;
  saveCycleCountStore(store);
  showToast('Cycle count progress saved!', 'success');
}

function cancelCycleCountRound() {
  if (!confirm('Cancel current cycle count round?')) return;
  const store = getCycleCountStore();
  store.activeRound = null;
  saveCycleCountStore(store);
  renderCurrentPage();
}

async function completeCycleCountRound(applyStock = true) {
  const store = getCycleCountStore();
  const round = store.activeRound;
  if (!round) return;
  const countedItems = round.items.filter(it => it.countedQty !== '' && it.countedQty !== null && it.countedQty !== undefined);
  if (countedItems.length === 0) {
    return showToast('Please enter at least one counted quantity before completing.', 'error');
  }
  const nextDate = document.getElementById('cc-next-date')?.value || round.nextCountDate || '';

  if (applyStock) {
    for (const it of countedItems) {
      const newQty = Number(it.countedQty);
      if (newQty !== Number(it.systemQty)) {
        try {
          const res = await apiRequest('recordStockMovement', {
            companyId: state.user.companyId,
            productId: it.productId,
            type: 'ADJUST',
            qty: newQty,
            reason: `Cycle Count Round #${round.roundNumber}${it.note ? ' — ' + it.note : ''}`,
            actorName: state.user.name
          });
          if (res && res.ok) {
            const idx = state.products.findIndex(p => p.id === res.product.id);
            if (idx >= 0) state.products[idx] = res.product;
            state.stockMovements.push(res.movement);
          }
        } catch (err) {}
      }
    }
  }

  store.history = store.history || [];
  store.history.push({
    id: round.id,
    roundNumber: round.roundNumber,
    startedBy: round.startedBy,
    startedAt: round.startedAt,
    completedBy: state.user ? state.user.name : 'Staff',
    completedAt: new Date().toISOString(),
    nextCountDate: nextDate,
    category: round.category || 'All',
    totalItems: round.items.length,
    countedItems: countedItems.length,
    items: round.items
  });
  store.nextRoundNumber = Number(round.roundNumber || 1) + 1;
  store.nextCountDate = nextDate;
  store.activeRound = null;
  saveCycleCountStore(store);
  saveLocalCache();
  updateBadges();
  renderCurrentPage();
  showToast(`Cycle Count Round #${round.roundNumber} completed!`, 'success');
}

function viewCycleCountHistory(roundId) {
  const store = getCycleCountStore();
  const h = (store.history || []).find(x => x.id === roundId);
  if (!h) return;
  openModal(`Cycle Count — Round #${h.roundNumber}`, `
    <div style="margin-bottom:10px;" class="muted">
      Completed by <strong>${escapeHtml(h.completedBy || h.startedBy)}</strong> • ${formatTime(h.completedAt)} • Next Round Date: <strong>${escapeHtml(h.nextCountDate || '-')}</strong>
    </div>
    <div class="table-wrap">
      <table>
        <thead><tr><th>Product</th><th>System</th><th>Counted</th><th>Diff</th><th>Note</th></tr></thead>
        <tbody>
          ${(h.items || []).map(it => {
            const hasVal = it.countedQty !== '' && it.countedQty !== null && it.countedQty !== undefined;
            const diff = hasVal ? Number(it.countedQty) - Number(it.systemQty) : null;
            return `
              <tr>
                <td><strong>${escapeHtml(it.name)}</strong><div class="muted">${escapeHtml(it.sku)}</div></td>
                <td>${it.systemQty} ${escapeHtml(it.unit)}</td>
                <td><strong>${hasVal ? it.countedQty : '-'}</strong></td>
                <td>${diff === null ? '-' : diff === 0 ? '<span class="badge badge-green">0</span>' : diff > 0 ? `<span class="badge badge-blue">+${diff}</span>` : `<span class="badge badge-red">${diff}</span>`}</td>
                <td class="muted">${escapeHtml(it.note || '')}</td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    </div>
  `, true);
  if (showRouteMap) {
    setTimeout(() => initSaleOrderDetailMap(o.id), 40);
  }
}

function initSaleOrderDetailMap(orderId) {
  const el = document.getElementById('so-detail-map');
  if (!el || typeof window.L === 'undefined') return;
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (window._soDetailLeafletMap) {
    try { window._soDetailLeafletMap.remove(); } catch (e) {}
    window._soDetailLeafletMap = null;
  }
  const whOrigin = getLogisticsWarehouseOrigin();
  const custPos = resolveOrderLatLng(o, 0);
  const map = L.map('so-detail-map', { zoomControl: true }).setView([custPos.lat, custPos.lng], 13);
  window._soDetailLeafletMap = map;
  L.tileLayer('https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' }).addTo(map);
  const whIcon = L.divIcon({
    className: 'custom-wh-pin',
    html: '<div style="background:#0f172a;color:#fff;padding:3px 7px;border-radius:7px;font-size:11px;font-weight:700;white-space:nowrap;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">🏭 Warehouse</div>',
    iconSize: [86, 24],
    iconAnchor: [43, 12]
  });
  const custIcon = L.divIcon({
    className: 'custom-ord-pin',
    html: '<div style="width:26px;height:26px;border-radius:50%;background:#2563eb;color:#fff;font-weight:800;font-size:12px;display:flex;align-items:center;justify-content:center;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">📍</div>',
    iconSize: [26, 26],
    iconAnchor: [13, 13]
  });
  L.marker([whOrigin.lat, whOrigin.lng], { icon: whIcon }).addTo(map).bindTooltip(escapeHtml(whOrigin.name || 'Warehouse'));
  L.marker([custPos.lat, custPos.lng], { icon: custIcon }).addTo(map).bindTooltip(`${escapeHtml(o.orderNo)} • ${escapeHtml(o.customerName)}`);
  L.polyline([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]], { color: '#2563eb', weight: 4, opacity: 0.85, dashArray: '8, 6' }).addTo(map);
  map.fitBounds(L.latLngBounds([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]]), { padding: [36, 36], maxZoom: 15 });
}

function pendingStockirmsHtml(list) {
  return list.map(o => {
    let items = [];
    try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
    return `
      <div style="border:1px solid var(--border);border-radius:10px;padding:12px;margin-bottom:10px;background:#fff;">
        <div class="flex-between" style="flex-wrap:wrap;gap:8px;margin-bottom:8px;">
          <div>
            <strong style="font-size:15px;">${escapeHtml(o.orderNo)} — ${escapeHtml(o.customerName)}</strong>
            <div class="muted" style="font-size:12px;">🕒 ${formatTime(o.createdAt)} • 📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
          </div>
          <button type="button" class="btn btn-success btn-sm" onclick="confirmStockControllerOrder('${o.id}')">✅ Confirm &amp; Send to Logistics</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Product</th><th>Warehouse / Location</th><th>Deducted Qty</th><th>Remaining Stock</th></tr></thead>
            <tbody>
              ${items.map(it => {
                const p = state.products.find(x => x.id === it.productId);
                return `
                  <tr>
                    <td><strong>${escapeHtml(it.sku ? `[${it.sku}] ` : '')}${escapeHtml(it.name)}</strong></td>
                    <td class="muted">${p && (p.warehouse || p.location) ? `${escapeHtml(p.warehouse || '-')} • ${escapeHtml(p.location || '-')}` : '-'}</td>
                    <td><span class="badge badge-red">-${it.qty}</span></td>
                    <td><strong>${p ? p.stock + ' ' + escapeHtml(p.unit || '') : '-'}</strong></td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  }).join('');
}

async function confirmStockControllerOrder(orderId) {
  await advanceOrderSimple(orderId, 'StockControllerCheck', 'LogisticsRoute', 'Stock Controller verified deducted stock & sent to Logistics');
  renderCurrentPage();
}

function openStockMovementModal(productId = '') {
  openModal('Record Stock Movement', `
    <form onsubmit="submitStockMovement(event)">
      <div class="form-group">
        <label>Product</label>
        <select id="stk-product">
          ${state.products.map(p => `<option value="${p.id}" ${p.id === productId ? 'selected' : ''}>${escapeHtml(p.name)} (Current: ${p.stock})</option>`).join('')}
        </select>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Movement Type</label>
          <select id="stk-type">
            <option value="IN">Stock IN (Receive)</option>
            <option value="OUT">Stock OUT (Issue/Damage)</option>
            <option value="ADJUST">Set Exact Count</option>
          </select>
        </div>
        <div class="form-group"><label>Quantity</label><input type="number" id="stk-qty" min="0" required /></div>
      </div>
      <div class="form-group"><label>Reason / Reference</label><input type="text" id="stk-reason" placeholder="PO-2026-01 or Physical Count" required /></div>
      <button type="submit" class="btn btn-primary btn-full">Apply Stock Update</button>
    </form>
  `);
}

async function submitStockMovement(e) {
  e.preventDefault();
  const res = await apiRequest('recordStockMovement', {
    companyId: state.user.companyId,
    productId: document.getElementById('stk-product').value,
    type: document.getElementById('stk-type').value,
    qty: document.getElementById('stk-qty').value,
    reason: document.getElementById('stk-reason').value,
    actorName: state.user.name
  });
  if (res.ok) {
    const idx = state.products.findIndex(p => p.id === res.product.id);
    if (idx >= 0) state.products[idx] = res.product;
    state.stockMovements.push(res.movement);
    closeModal();
    updateBadges();
    renderCurrentPage();
    showToast('Stock updated', 'success');
  }
}

// ==========================================
// 7. SALE ORDER (6-STAGE PIPELINE)
// ==========================================

function renderSaleOrders() {
  const stageTabs = ['All', 'AccountCheck', 'WarehouseCheck', 'StockControllerCheck', 'LogisticsRoute', 'DeliveryStart', 'POD', 'Completed'];
  const orders = state.saleOrders.filter(o => state.orderFilter === 'All' || o.stage === state.orderFilter);

  return `
    <div class="pill-tabs">
      ${stageTabs.map(s => `<button class="pill-tab ${state.orderFilter === s ? 'active' : ''}" onclick="setOrderFilter('${s}')">${s}</button>`).join('')}
    </div>

    <div class="card">
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Date</th><th>Order No</th><th>Customer</th><th>Items</th><th>Total</th><th>Stage</th>
            </tr>
          </thead>
          <tbody>
            ${orders.length === 0 ? '<tr><td colspan="6" class="muted">No sale orders in this stage.</td></tr>' : orders.map(o => {
              let items = [];
              try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
              return `
              <tr onclick="openSaleOrderDetailModal('${o.id}')" style="cursor:pointer;" title="Click to view order details">
                <td style="white-space:nowrap;font-size:12px;">${formatTime(o.createdAt)}</td>
                <td>
                  <strong>${escapeHtml(o.orderNo)}</strong>
                  <div class="muted" style="font-size:11px;">By ${escapeHtml(o.createdBy)}</div>
                </td>
                <td>
                  <strong>${escapeHtml(o.customerName)}</strong>
                  <div class="muted" style="font-size:11px;">📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
                </td>
                <td><span class="badge badge-blue">${items.length} item${items.length !== 1 ? 's' : ''}</span></td>
                <td><strong>${formatMoney(o.totalAmount)}</strong></td>
                <td><span class="badge ${o.stage === 'Completed' ? 'badge-green' : 'badge-blue'}">${escapeHtml(o.stage)}</span></td>
              </tr>
            `; }).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function getAccountOrderCheckState(orderId) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_acc_checks_' + cid);
    const all = raw ? JSON.parse(raw) : {};
    return all[orderId] || { items: {}, total: false, promo: false, promoNote: '' };
  } catch (e) {
    return { items: {}, total: false, promo: false, promoNote: '' };
  }
}

function saveAccountOrderCheckState(orderId, data) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_acc_checks_' + cid);
    const all = raw ? JSON.parse(raw) : {};
    all[orderId] = data;
    localStorage.setItem('sc_acc_checks_' + cid, JSON.stringify(all));
  } catch (e) {}
}

function toggleAccountOrderCheck(orderId, key) {
  const st = getAccountOrderCheckState(orderId);
  if (key.startsWith('item_')) {
    const idx = key.slice(5);
    st.items = st.items || {};
    st.items[idx] = !st.items[idx];
  } else {
    st[key] = !st[key];
  }
  saveAccountOrderCheckState(orderId, st);
  openSaleOrderDetailModal(orderId, true);
}

function updateAccountOrderPromoNote(orderId, val) {
  const st = getAccountOrderCheckState(orderId);
  st.promoNote = val;
  saveAccountOrderCheckState(orderId, st);
}

async function approveAccountCheckWithChecks(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  const st = getAccountOrderCheckState(orderId);
  const allItemsChecked = items.every((_, idx) => Boolean(st.items && st.items[String(idx)]));
  if (!allItemsChecked || !st.total || !st.promo) {
    return showToast('Please click Checked on all items, Total Price, and Promotion first.', 'error');
  }
  const promoText = st.promoNote ? ` | Promo: ${st.promoNote}` : '';
  await advanceOrderSimple(orderId, 'AccountCheck', 'WarehouseCheck', `Accountant checked all items, total price & promotion${promoText}`);
  closeModal();
}

function openSaleOrderDetailModal(orderId, fromWork = false) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  const currentIdx = ORDER_STAGES.findIndex(s => s.key === o.stage);
  const userRole = String(state.user?.role || '').trim().toLowerCase();
  const isAccountantView = fromWork && o.stage === 'AccountCheck' && (userRole === 'accountant' || userRole === 'admin');
  const chk = getAccountOrderCheckState(orderId);

  const checkBtnHtml = (checked, key) => `
    <button type="button" class="btn btn-sm ${checked ? 'btn-success' : 'btn-secondary'}" onclick="toggleAccountOrderCheck('${o.id}', '${key}')">
      ${checked ? '✅ Checked' : '☐ Check'}
    </button>
  `;

  const showRouteMap = Boolean(o.routeInfo) || ['LogisticsRoute', 'DeliveryStart', 'POD', 'Completed'].includes(o.stage);
  const whOrigin = typeof getLogisticsWarehouseOrigin === 'function' ? getLogisticsWarehouseOrigin() : { lat: 11.556374, lng: 104.928209, name: 'Warehouse' };
  const custPos = typeof resolveOrderLatLng === 'function' ? resolveOrderLatLng(o, 0) : { lat: 11.566374, lng: 104.938209 };

  openModal(`${o.orderNo} — ${o.customerName}`, `
    <div style="display:flex;flex-direction:column;gap:14px;">
      <div class="flex-between" style="flex-wrap:wrap;gap:10px;padding:12px;border-radius:10px;background:var(--surface-alt);border:1px solid var(--border);">
        <div>
          <strong style="font-size:16px;">${escapeHtml(o.orderNo)} — ${escapeHtml(o.customerName)}</strong>
          <div class="muted" style="font-size:12px;margin-top:3px;">🕒 ${formatTime(o.createdAt)} • 📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)} • By ${escapeHtml(o.createdBy)}</div>
          ${o.routeInfo ? `<div class="muted" style="font-size:12px;margin-top:2px;">🚚 ${escapeHtml(o.routeInfo)} (${escapeHtml(o.driverName)})</div>` : ''}
        </div>
        <div style="text-align:right;">
          <strong style="font-size:18px;color:var(--primary);">${formatMoney(o.totalAmount)}</strong>
          <div><span class="badge ${o.stage === 'Completed' ? 'badge-green' : 'badge-blue'}">${escapeHtml(o.stage)}</span></div>
        </div>
      </div>

      <div class="stepper">
        ${ORDER_STAGES.map((st, idx) => `
          <div class="step-item ${idx < currentIdx || o.stage === 'Completed' ? 'done' : idx === currentIdx ? 'current' : ''}">
            ${st.label}
          </div>
        `).join('')}
      </div>

      <div style="border:1px solid var(--border);border-radius:10px;overflow:hidden;">
        <table style="width:100%;">
          <thead>
            <tr>
              <th>Item</th><th>Qty</th><th>Price</th><th>Subtotal</th>
              ${isAccountantView ? '<th style="text-align:right;">Checked</th>' : ''}
            </tr>
          </thead>
          <tbody>
            ${items.map((i, idx) => `
              <tr>
                <td><strong>${escapeHtml(i.sku ? `[${i.sku}] ` : '')}${escapeHtml(i.name)}</strong></td>
                <td>${i.qty}</td>
                <td>${formatMoney(i.price)}</td>
                <td><strong>${formatMoney(i.qty * i.price)}</strong></td>
                ${isAccountantView ? `<td style="text-align:right;">${checkBtnHtml(Boolean(chk.items && chk.items[String(idx)]), 'item_' + idx)}</td>` : ''}
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>

      ${isAccountantView ? `
        <div style="display:flex;flex-direction:column;gap:8px;padding:12px;border-radius:10px;border:1px solid var(--border);background:#f8fafc;">
          <div class="flex-between" style="gap:10px;">
            <div>
              <strong style="font-size:13.5px;color:#0f172a;">Total Price Verification</strong>
              <div style="font-size:15px;font-weight:800;color:var(--primary);">${formatMoney(o.totalAmount)}</div>
            </div>
            ${checkBtnHtml(Boolean(chk.total), 'total')}
          </div>
          <div class="flex-between" style="gap:10px;padding-top:8px;border-top:1px solid var(--border);flex-wrap:wrap;">
            <div style="flex:1;min-width:180px;">
              <strong style="font-size:13.5px;color:#0f172a;display:block;margin-bottom:4px;">Promotion / Discount Check</strong>
              <input type="text" value="${escapeHtml(chk.promoNote || '')}" oninput="updateAccountOrderPromoNote('${o.id}', this.value)" placeholder="Promo / discount note (optional)..." style="width:100%;padding:6px 10px;border:1px solid var(--border);border-radius:8px;font-size:12.5px;" />
            </div>
            ${checkBtnHtml(Boolean(chk.promo), 'promo')}
          </div>
        </div>
      ` : ''}

      ${showRouteMap ? `
        <div style="border:1px solid var(--border);border-radius:10px;overflow:hidden;background:#f8fafc;">
          <div class="flex-between" style="padding:8px 12px;border-bottom:1px solid var(--border);background:#fff;gap:8px;flex-wrap:wrap;">
            <strong style="font-size:12.5px;">🗺 Delivery Route Map${o.routeInfo ? ` — ${escapeHtml(o.routeInfo)}` : ''}</strong>
            <a href="https://www.google.com/maps/dir/${whOrigin.lat},${whOrigin.lng}/${custPos.lat},${custPos.lng}" target="_blank" rel="noopener" class="link-btn" style="font-size:12px;">↗ Google Maps</a>
          </div>
          <div id="so-detail-map" style="height:220px;width:100%;background:#e2e8f0;z-index:1;"></div>
        </div>
      ` : ''}

      <div class="flex-between" style="flex-wrap:wrap;gap:8px;">
        <div class="flex" style="gap:6px;flex-wrap:wrap;">
          <button class="btn btn-ghost btn-sm" onclick="viewOrderHistory('${o.id}')">View Stage Log</button>
          ${(userRole === 'accountant' || userRole === 'admin') ? `<button type="button" class="btn btn-secondary btn-sm" onclick="printSaleOrderInvoiceA4('${o.id}')">🖨️ Print Invoice (A4)</button>` : ''}
        </div>
        ${isAccountantView
          ? `<button type="button" class="btn btn-primary btn-sm" onclick="approveAccountCheckWithChecks('${o.id}')">✓ Account Approve → Warehouse</button>`
          : fromWork
            ? `<div>${renderOrderStageAction(o)}</div>`
            : `<span class="muted" style="font-size:12px;">Approve/process via <strong>Work &amp; Tasks</strong></span>`}
      </div>
    </div>
  `, true);
  if (showRouteMap) {
    setTimeout(() => initSaleOrderDetailMap(o.id), 40);
  }
}

function initSaleOrderDetailMap(orderId) {
  const el = document.getElementById('so-detail-map');
  if (!el || typeof window.L === 'undefined') return;
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (window._soDetailLeafletMap) {
    try { window._soDetailLeafletMap.remove(); } catch (e) {}
    window._soDetailLeafletMap = null;
  }
  const whOrigin = getLogisticsWarehouseOrigin();
  const custPos = resolveOrderLatLng(o, 0);
  const map = L.map('so-detail-map', { zoomControl: true }).setView([custPos.lat, custPos.lng], 13);
  window._soDetailLeafletMap = map;
  L.tileLayer('https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' }).addTo(map);
  const whIcon = L.divIcon({
    className: 'custom-wh-pin',
    html: '<div style="background:#0f172a;color:#fff;padding:3px 7px;border-radius:7px;font-size:11px;font-weight:700;white-space:nowrap;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">🏭 Warehouse</div>',
    iconSize: [86, 24],
    iconAnchor: [43, 12]
  });
  const custIcon = L.divIcon({
    className: 'custom-ord-pin',
    html: '<div style="width:26px;height:26px;border-radius:50%;background:#2563eb;color:#fff;font-weight:800;font-size:12px;display:flex;align-items:center;justify-content:center;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);">📍</div>',
    iconSize: [26, 26],
    iconAnchor: [13, 13]
  });
  L.marker([whOrigin.lat, whOrigin.lng], { icon: whIcon }).addTo(map).bindTooltip(escapeHtml(whOrigin.name || 'Warehouse'));
  L.marker([custPos.lat, custPos.lng], { icon: custIcon }).addTo(map).bindTooltip(`${escapeHtml(o.orderNo)} • ${escapeHtml(o.customerName)}`);
  L.polyline([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]], { color: '#2563eb', weight: 4, opacity: 0.85, dashArray: '8, 6' }).addTo(map);
  map.fitBounds(L.latLngBounds([[whOrigin.lat, whOrigin.lng], [custPos.lat, custPos.lng]]), { padding: [36, 36], maxZoom: 15 });
}

function printSaleOrderInvoiceA4(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  let pod = null;
  try { pod = o.podJson ? JSON.parse(o.podJson) : null; } catch (e) {}
  const customers = typeof getCustomersList === 'function' ? getCustomersList() : [];
  const cust = customers.find(c =>
    (o.customerPhone && String(c.phone || '').trim() === String(o.customerPhone || '').trim()) ||
    (o.customerName && String(c.name || '').trim().toLowerCase() === String(o.customerName || '').trim().toLowerCase())
  );
  const ex = (typeof getDriverOrderExtras === 'function' ? getDriverOrderExtras()[o.id] : null) || {};
  const chk = (typeof getAccountOrderCheckState === 'function' ? getAccountOrderCheckState(o.id) : null) || {};
  const paidAmt = Number(ex.paidAmount || 0);
  const totalAmt = Number(o.totalAmount || 0);
  const balance = Math.max(0, totalAmt - paidAmt);
  const companyName = (state.company && state.company.name) ? state.company.name : 'Small Company';
  const win = window.open('', '_blank', 'width=900,height=1050');
  if (!win) return showToast('Please allow popups to print the A4 invoice.', 'error');

  const rowsHtml = items.map((it, idx) => `
    <tr>
      <td style="text-align:center;">${idx + 1}</td>
      <td><code>${escapeHtml(it.sku || '-')}</code></td>
      <td><strong>${escapeHtml(it.name)}</strong></td>
      <td style="text-align:center;">${it.qty}</td>
      <td style="text-align:right;">${formatMoney(it.price)}</td>
      <td style="text-align:right;"><strong>${formatMoney(Number(it.qty) * Number(it.price))}</strong></td>
    </tr>
  `).join('');

  win.document.write(`<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8" />
  <title>Invoice ${escapeHtml(o.orderNo)} — A4</title>
  <style>
    @page { size: A4 portrait; margin: 14mm; }
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', Arial, sans-serif; color: #0f172a; margin: 0; padding: 20px; background: #f8fafc; font-size: 13px; }
    .a4-sheet { width: 100%; max-width: 210mm; min-height: 270mm; margin: 0 auto; background: #fff; padding: 24px 28px; border: 1px solid #e2e8f0; border-radius: 6px; display: flex; flex-direction: column; justify-content: space-between; }
    .top-actions { max-width: 210mm; margin: 0 auto 12px; display: flex; justify-content: flex-end; gap: 8px; }
    .btn-print { background: #2563eb; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; font-weight: 600; cursor: pointer; font-size: 13px; }
    .header { display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #0f172a; padding-bottom: 14px; margin-bottom: 16px; }
    .company-name { font-size: 22px; font-weight: 800; color: #0f172a; margin: 0 0 4px; }
    .inv-title { font-size: 24px; font-weight: 800; color: #2563eb; text-align: right; margin: 0; letter-spacing: 0.5px; }
    .meta-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 18px; }
    .meta-box { border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px 12px; background: #f8fafc; }
    .meta-box h4 { margin: 0 0 6px; font-size: 11px; text-transform: uppercase; letter-spacing: 0.6px; color: #475569; }
    .meta-line { margin: 3px 0; font-size: 12.5px; }
    table { width: 100%; border-collapse: collapse; margin-bottom: 16px; }
    th { background: #0f172a; color: #fff; text-align: left; padding: 8px 10px; font-size: 12px; text-transform: uppercase; letter-spacing: 0.4px; }
    td { padding: 8px 10px; border-bottom: 1px solid #e2e8f0; font-size: 12.5px; }
    tr:nth-child(even) td { background: #f8fafc; }
    .summary-wrap { display: flex; justify-content: space-between; align-items: flex-start; gap: 20px; margin-top: 8px; }
    .note-box { flex: 1; font-size: 12px; color: #334155; border: 1px dashed #cbd5e1; padding: 10px; border-radius: 6px; min-height: 76px; }
    .totals { width: 250px; border: 1px solid #cbd5e1; border-radius: 6px; overflow: hidden; }
    .tot-row { display: flex; justify-content: space-between; padding: 7px 12px; border-bottom: 1px solid #e2e8f0; font-size: 12.5px; }
    .tot-row.grand { background: #0f172a; color: #fff; font-size: 15px; font-weight: 800; border-bottom: none; }
    .sigs { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-top: 34px; padding-top: 12px; }
    .sig-box { text-align: center; font-size: 11.5px; color: #334155; }
    .sig-line { border-top: 1px solid #64748b; margin-top: 42px; padding-top: 5px; font-weight: 600; }
    @media print {
      body { background: #fff; padding: 0; }
      .top-actions { display: none !important; }
      .a4-sheet { border: none; border-radius: 0; padding: 0; min-height: auto; }
    }
  </style>
</head>
<body>
  <div class="top-actions">
    <button class="btn-print" onclick="window.print()">🖨️ Print A4 Invoice</button>
  </div>
  <div class="a4-sheet">
    <div>
      <div class="header">
        <div>
          <h1 class="company-name">${escapeHtml(companyName)}</h1>
          <div style="color:#475569;font-size:12px;">Sale Order &amp; Delivery Invoice</div>
        </div>
        <div>
          <div class="inv-title">INVOICE</div>
          <div style="text-align:right;font-size:12.5px;margin-top:4px;">
            <div><strong>No:</strong> ${escapeHtml(o.orderNo)}</div>
            <div><strong>Date:</strong> ${escapeHtml(formatTime(o.createdAt))}</div>
            <div><strong>Stage:</strong> ${escapeHtml(o.stage)}</div>
          </div>
        </div>
      </div>

      <div class="meta-grid">
        <div class="meta-box">
          <h4>Bill To / Customer</h4>
          <div class="meta-line"><strong>${escapeHtml(o.customerName)}</strong></div>
          ${cust && cust.customerId ? `<div class="meta-line">Customer ID: <code>${escapeHtml(cust.customerId)}</code> ${cust.addressId ? `• Addr ID: <code>${escapeHtml(cust.addressId)}</code>` : ''}</div>` : ''}
          <div class="meta-line">Phone: ${escapeHtml(o.customerPhone || '-')}</div>
          <div class="meta-line">Address: ${escapeHtml(o.customerAddress || '-')}</div>
        </div>
        <div class="meta-box">
          <h4>Order &amp; Logistics Info</h4>
          <div class="meta-line"><strong>Created By:</strong> ${escapeHtml(o.createdBy || '-')}</div>
          <div class="meta-line"><strong>Driver:</strong> ${escapeHtml(o.driverName || '-')}</div>
          <div class="meta-line"><strong>Vehicle / Route:</strong> ${escapeHtml(o.routeInfo || '-')}</div>
          <div class="meta-line"><strong>Payment Method:</strong> ${escapeHtml(ex.payMethod || 'Pending')}</div>
        </div>
      </div>

      <table>
        <thead>
          <tr>
            <th style="width:40px;text-align:center;">#</th>
            <th style="width:100px;">SKU</th>
            <th>Item Description</th>
            <th style="width:65px;text-align:center;">Qty</th>
            <th style="width:95px;text-align:right;">Unit Price</th>
            <th style="width:105px;text-align:right;">Subtotal</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>

      <div class="summary-wrap">
        <div class="note-box">
          <strong>Notes / Promotion:</strong><br/>
          ${escapeHtml(chk.promoNote || ex.payNote || (pod && pod.notes) || 'Thank you for your business.')}
        </div>
        <div class="totals">
          <div class="tot-row"><span>Subtotal</span><strong>${formatMoney(totalAmt)}</strong></div>
          <div class="tot-row"><span>Paid</span><strong style="color:#16a34a;">${formatMoney(paidAmt)}</strong></div>
          <div class="tot-row"><span>Balance Due</span><strong style="color:${balance > 0 ? '#dc2626' : '#16a34a'};">${formatMoney(balance)}</strong></div>
          <div class="tot-row grand"><span>TOTAL</span><span>${formatMoney(totalAmt)}</span></div>
        </div>
      </div>
    </div>

    <div class="sigs">
      <div class="sig-box"><div class="sig-line">Prepared By (Sales)</div></div>
      <div class="sig-box"><div class="sig-line">Verified By (Accountant)</div></div>
      <div class="sig-box"><div class="sig-line">Delivered By (Driver)</div></div>
      <div class="sig-box">
        ${pod && pod.signature ? `<img src="${pod.signature}" style="max-height:38px;margin-bottom:2px;" />` : ''}
        <div class="sig-line" style="${pod && pod.signature ? 'margin-top:2px;' : ''}">Received By (${escapeHtml((pod && pod.recipient) || 'Customer')})</div>
      </div>
    </div>
  </div>
  <script>setTimeout(function(){ window.print(); }, 300);<\/script>
</body>
</html>`);
  win.document.close();
}

function setOrderFilter(s) { state.orderFilter = s; renderCurrentPage(); }

function canUserActOnOrderStage(stageKey) {
  const role = normRoleName(state.user?.role);
  if (role === 'admin') return true;
  const pos = ORDER_STAGE_POSITIONS[stageKey];
  if (!pos) return false;
  return role === normRoleName(pos.role);
}

function renderOrderStageAction(o) {
  if (o.stage === 'Completed') {
    return `<span class="badge badge-green">✓ Delivered (POD Complete)</span>`;
  }
  if (!canUserActOnOrderStage(o.stage)) {
    const pos = ORDER_STAGE_POSITIONS[o.stage];
    return `<span class="badge badge-yellow">⏳ Pending ${escapeHtml(pos ? pos.role : o.stage)}</span>`;
  }
  switch (o.stage) {
    case 'AccountCheck':
      return `<button class="btn btn-primary btn-sm" onclick="advanceOrderSimple('${o.id}','AccountCheck','WarehouseCheck','Accountant verified product & payment')">✓ Account Approve → Warehouse</button>`;
    case 'WarehouseCheck':
      return `<button class="btn btn-primary btn-sm" onclick="openWarehouseCheckModal('${o.id}')">📦 Warehouse Check Stock</button>`;
    case 'StockControllerCheck':
      return `<button class="btn btn-primary btn-sm" onclick="confirmStockControllerOrder('${o.id}')">✓ Stock Controller Confirm → Logistics</button>`;
    case 'LogisticsRoute':
      return `<button class="btn btn-primary btn-sm" onclick="openLogisticsModal('${o.id}')">🗺 Assign Route &amp; Driver</button>`;
    case 'DeliveryStart':
      return `<button class="btn btn-success btn-sm" onclick="advanceOrderSimple('${o.id}','DeliveryStart','POD','Delivery team started route')">🚚 Delivery Team Start</button>`;
    case 'POD':
      return `<button class="btn btn-success btn-sm" onclick="openPodModal('${o.id}')">✍ Complete POD</button>`;
    default:
      return `<span class="badge badge-green">✓ Delivered (POD Complete)</span>`;
  }
}

function renderOrderProductOptions(query = '') {
  const q = String(query || '').trim().toLowerCase();
  const list = state.products.filter(p =>
    !q ||
    String(p.sku || '').toLowerCase().includes(q) ||
    String(p.name || '').toLowerCase().includes(q)
  );
  if (list.length === 0) return '<option value="">No matching products</option>';
  return list.map(p => `<option value="${p.id}">[${escapeHtml(p.sku || '-')}] ${escapeHtml(p.name)} (${formatMoney(p.price)} | Stock: ${p.stock})</option>`).join('');
}

function renderOrderProductThumb(productId) {
  const p = state.products.find(x => x.id === productId);
  const el = document.getElementById('ord-prod-thumb');
  if (el) {
    el.innerHTML = p && p.imageUrl
      ? `<img src="${escapeHtml(p.imageUrl)}" onclick="openMediaFullModal('image','${escapeHtml(p.imageUrl)}')" style="width:100%;height:100%;object-fit:cover;cursor:pointer;" title="Click to zoom" />`
      : `<span style="font-size:18px;">📦</span>`;
  }
  const stockBadge = document.getElementById('ord-prod-stock-badge');
  if (stockBadge) {
    stockBadge.innerHTML = p
      ? `<span class="badge badge-red" style="font-weight:700;">Stock: ${p.stock} ${escapeHtml(p.unit || '')}</span>`
      : '';
  }
  const qtyInput = document.getElementById('ord-qty');
  if (qtyInput && p) {
    qtyInput.max = Math.max(1, Number(p.stock) || 0);
  }
}

function filterOrderProducts(query) {
  const sel = document.getElementById('ord-prod');
  if (sel) {
    sel.innerHTML = renderOrderProductOptions(query);
    renderOrderProductThumb(sel.value);
  }
  const matchBox = document.getElementById('ord-prod-matches');
  if (!matchBox) return;
  const q = String(query || '').trim().toLowerCase();
  if (!q) {
    matchBox.classList.add('hidden');
    matchBox.innerHTML = '';
    return;
  }
  const matches = state.products.filter(p =>
    String(p.sku || '').toLowerCase().includes(q) ||
    String(p.name || '').toLowerCase().includes(q)
  );
  if (matches.length === 0) {
    matchBox.classList.remove('hidden');
    matchBox.innerHTML = '<div class="muted" style="padding:8px 10px;font-size:12.5px;">No matching products.</div>';
    return;
  }
  matchBox.classList.remove('hidden');
  matchBox.innerHTML = matches.map(p => `
    <div onclick="pickOrderProduct('${p.id}')" style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:7px 10px;border-bottom:1px solid var(--border);cursor:pointer;background:#fff;" onmouseover="this.style.background='#f8fafc'" onmouseout="this.style.background='#fff'">
      <div class="flex" style="gap:8px;align-items:center;min-width:0;flex:1;">
        ${p.imageUrl ? `<img src="${escapeHtml(p.imageUrl)}" style="width:28px;height:28px;object-fit:cover;border-radius:6px;border:1px solid var(--border);flex-shrink:0;" />` : `<span style="width:28px;height:28px;border-radius:6px;background:var(--surface-alt);border:1px solid var(--border);display:inline-flex;align-items:center;justify-content:center;font-size:13px;flex-shrink:0;">📦</span>`}
        <div style="min-width:0;">
          <div style="font-size:12.5px;font-weight:700;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            <code>${escapeHtml(p.sku || '-')}</code> ${escapeHtml(p.name)}
          </div>
          <div class="muted" style="font-size:11px;">${formatMoney(p.price)} • <span style="color:#dc2626;font-weight:700;">Stock: ${p.stock} ${escapeHtml(p.unit || '')}</span></div>
        </div>
      </div>
      <button type="button" class="btn btn-secondary btn-sm" onclick="event.stopPropagation();quickAddOrderProduct('${p.id}')">+ Add</button>
    </div>
  `).join('');
}

function pickOrderProduct(productId) {
  const sel = document.getElementById('ord-prod');
  if (sel) sel.value = productId;
  renderOrderProductThumb(productId);
  document.getElementById('ord-prod-matches')?.classList.add('hidden');
}

function quickAddOrderProduct(productId) {
  pickOrderProduct(productId);
  addOrderLineItem();
}

function getCustomersList() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_customers_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {}
  return [];
}

function saveCustomersList(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_customers_' + cid, JSON.stringify(list)); } catch (e) {}
}

function generateCustomerCode(prefix, list, field) {
  let maxNum = 0;
  list.forEach(c => {
    const m = String(c[field] || '').match(/(\d+)\s*$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  const next = Math.max(maxNum + 1, list.length + 1);
  return prefix + String(next).padStart(4, '0');
}

function getFilteredCustomers() {
  const list = getCustomersList();
  const q = String(state.customerSearch || '').trim().toLowerCase();
  if (!q) return list;
  return list.filter(c =>
    String(c.customerId || '').toLowerCase().includes(q) ||
    String(c.addressId || '').toLowerCase().includes(q) ||
    String(c.name || '').toLowerCase().includes(q) ||
    String(c.phone || '').toLowerCase().includes(q) ||
    String(c.address || '').toLowerCase().includes(q)
  );
}

function renderCustomerRowsHtml(list) {
  if (!list.length) return '<tr><td colspan="7" class="muted">No customers yet. Click "+ Add Customer" to create one.</td></tr>';
  return list.map(c => `
    <tr>
      <td><code style="font-weight:700;color:var(--primary);">${escapeHtml(c.customerId)}</code></td>
      <td><code style="font-weight:700;">${escapeHtml(c.addressId)}</code></td>
      <td>
        <div class="flex" style="gap:8px;align-items:center;">
          ${c.imageUrl ? `<img src="${escapeHtml(c.imageUrl)}" onclick="openMediaFullModal('image','${escapeHtml(c.imageUrl)}')" style="width:36px;height:36px;object-fit:cover;border-radius:8px;border:1px solid var(--border);cursor:pointer;flex-shrink:0;" />` : `<span style="width:36px;height:36px;border-radius:8px;background:var(--surface-alt);border:1px solid var(--border);display:inline-flex;align-items:center;justify-content:center;font-size:16px;flex-shrink:0;">👤</span>`}
          <div>
            <strong>${escapeHtml(c.name)}</strong>
            ${c.channel ? `<div><span class="badge badge-purple" style="font-size:10.5px;">${escapeHtml(c.channel)}</span></div>` : ''}
          </div>
        </div>
      </td>
      <td>${escapeHtml(c.phone || '-')}</td>
      <td style="max-width:260px;">${escapeHtml(c.address || '-')}</td>
      <td style="font-size:11.5px;white-space:nowrap;">
        ${c.gps ? `<a href="https://maps.google.com/?q=${encodeURIComponent(c.gps)}" target="_blank" rel="noopener" class="badge badge-blue" style="text-decoration:none;">📍 ${escapeHtml(c.gps)}</a>` : '<span class="muted">-</span>'}
      </td>
      <td>
        <div class="flex" style="gap:6px;">
          <button type="button" class="btn btn-secondary btn-sm" onclick="openCustomerModal('${c.id}')">Edit</button>
          <button type="button" class="btn btn-ghost btn-sm" style="color:#dc2626;" onclick="deleteCustomer('${c.id}')">Delete</button>
        </div>
      </td>
    </tr>
  `).join('');
}

function updateCustomersTable() {
  const list = getFilteredCustomers();
  const tbody = document.getElementById('cus-table-tbody');
  if (tbody) tbody.innerHTML = renderCustomerRowsHtml(list);
  const titleEl = document.getElementById('cus-card-title');
  const total = getCustomersList().length;
  if (titleEl) titleEl.textContent = `Customers (${list.length}${state.customerSearch ? ' / ' + total : ''})`;
}

function renderCustomers() {
  const list = getFilteredCustomers();
  const total = getCustomersList().length;
  return `
    <div class="card">
      <div class="card-header" style="flex-wrap:wrap;gap:8px;">
        <div id="cus-card-title" class="card-title">Customers (${list.length}${state.customerSearch ? ' / ' + total : ''})</div>
        <div class="flex" style="gap:8px;flex-wrap:wrap;">
          <input type="text" id="cus-search-input" value="${escapeHtml(state.customerSearch || '')}" oninput="state.customerSearch=this.value;updateCustomersTable();" placeholder="🔍 Search Customer ID, Address ID, name..." style="padding:6px 11px;border:1px solid var(--border);border-radius:8px;font-size:13px;min-width:230px;" />
          <button type="button" class="btn btn-primary btn-sm" onclick="openCustomerModal()">+ Add Customer</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr><th>Customer ID</th><th>Address ID</th><th>Customer / Channel</th><th>Phone</th><th>Delivery Address</th><th>GPS</th><th>Action</th></tr>
          </thead>
          <tbody id="cus-table-tbody">
            ${renderCustomerRowsHtml(list)}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function openCustomerModal(id = '') {
  const list = getCustomersList();
  const c = id ? list.find(x => x.id === id) : null;
  const autoCusId = c ? c.customerId : generateCustomerCode('CUS-', list, 'customerId');
  const autoAddrId = c ? c.addressId : generateCustomerCode('ADDR-', list, 'addressId');
  const channels = ['Retail', 'Wholesale', 'Online / Social', 'Distributor', 'VIP', 'Corporate', 'Walk-in'];
  const curChannel = c ? (c.channel || 'Retail') : 'Retail';
  const curImg = c && c.imageUrl ? c.imageUrl : '';
  window._pendingCustomerImage = null;

  openModal(c ? 'Edit Customer' : 'Add Customer', `
    <form onsubmit="submitCustomer(event, '${id}')">
      <div style="display:flex;align-items:center;gap:12px;margin-bottom:12px;padding:10px;border:1px solid var(--border);border-radius:10px;background:var(--surface-alt);">
        <div id="cus-image-preview" style="width:58px;height:58px;border-radius:10px;border:1px solid var(--border);background:#fff;overflow:hidden;display:flex;align-items:center;justify-content:center;flex-shrink:0;">
          ${curImg ? `<img src="${escapeHtml(curImg)}" style="width:100%;height:100%;object-fit:cover;" />` : `<span style="font-size:24px;">👤</span>`}
        </div>
        <div style="flex:1;">
          <div style="font-size:12.5px;font-weight:700;margin-bottom:4px;">Customer / Shop Image</div>
          <input type="file" id="cus-image-file" accept="image/*" class="hidden" onchange="handleCustomerImageSelect(event)" />
          <div class="flex" style="gap:6px;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('cus-image-file').click()">📷 Upload Image</button>
            ${curImg ? `<button type="button" class="btn btn-ghost btn-sm" style="color:#dc2626;" onclick="clearCustomerImage()">Remove</button>` : ''}
          </div>
        </div>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Customer ID (Auto)</label>
          <input type="text" id="cus-cid" value="${escapeHtml(autoCusId)}" required />
        </div>
        <div class="form-group">
          <label>Address ID (Auto)</label>
          <input type="text" id="cus-aid" value="${escapeHtml(autoAddrId)}" required />
        </div>
      </div>
      <div class="form-row">
        <div class="form-group"><label>Customer Name</label><input type="text" id="cus-name" value="${c ? escapeHtml(c.name) : ''}" required /></div>
        <div class="form-group"><label>Phone</label><input type="text" id="cus-phone" value="${c ? escapeHtml(c.phone || '') : ''}" required /></div>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Type / Channel</label>
          <select id="cus-channel">
            ${channels.map(ch => `<option value="${escapeHtml(ch)}" ${ch === curChannel ? 'selected' : ''}>${escapeHtml(ch)}</option>`).join('')}
          </select>
        </div>
        <div class="form-group">
          <label>GPS (Lat, Lng)</label>
          <div class="flex" style="gap:6px;">
            <input type="text" id="cus-gps" value="${c ? escapeHtml(c.gps || '') : ''}" placeholder="11.55640, 104.92820" style="flex:1;" oninput="updateCustomerGpsPreview(this.value)" />
            <button type="button" class="btn btn-secondary btn-sm" onclick="fillCustomerCurrentGps()">📍 GPS</button>
          </div>
        </div>
      </div>
      <div id="cus-gps-map-preview" style="margin-bottom:10px;">
        ${c && c.gps && c.gps.includes(',') ? (() => {
          const parts = c.gps.split(',').map(x => Number(x.trim()));
          return !isNaN(parts[0]) && !isNaN(parts[1]) ? renderMiniGoogleMap(parts[0], parts[1], c.name || 'Customer GPS', 140) : '';
        })() : ''}
      </div>
      <div class="form-group"><label>Delivery Address</label><input type="text" id="cus-addr" value="${c ? escapeHtml(c.address || '') : ''}" required /></div>
      <button type="submit" id="cus-save-btn" class="btn btn-primary btn-full">Save Customer</button>
    </form>
  `);
}

function handleCustomerImageSelect(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file || !file.type.startsWith('image/')) return;
  const reader = new FileReader();
  reader.onload = async () => {
    const compressed = await compressImageDataUrl(reader.result);
    window._pendingCustomerImage = { name: file.name, dataUrl: compressed, cleared: false };
    const prev = document.getElementById('cus-image-preview');
    if (prev) prev.innerHTML = `<img src="${compressed}" style="width:100%;height:100%;object-fit:cover;" />`;
  };
  reader.readAsDataURL(file);
}

function clearCustomerImage() {
  window._pendingCustomerImage = { cleared: true, dataUrl: '' };
  const prev = document.getElementById('cus-image-preview');
  if (prev) prev.innerHTML = `<span style="font-size:24px;">👤</span>`;
}

function updateCustomerGpsPreview(gpsStr) {
  const box = document.getElementById('cus-gps-map-preview');
  if (!box) return;
  const parts = String(gpsStr || '').split(',').map(x => Number(x.trim()));
  if (parts.length === 2 && !isNaN(parts[0]) && !isNaN(parts[1]) && parts[0] !== 0 && parts[1] !== 0) {
    box.innerHTML = renderMiniGoogleMap(parts[0], parts[1], 'Customer Location', 140);
  } else {
    box.innerHTML = '';
  }
}

async function fillCustomerCurrentGps() {
  try {
    const gps = await getCurrentGpsPosition();
    const val = `${gps.lat.toFixed(5)}, ${gps.lng.toFixed(5)}`;
    const inp = document.getElementById('cus-gps');
    if (inp) inp.value = val;
    updateCustomerGpsPreview(val);
    showToast('GPS location captured!', 'success');
  } catch (err) {
    showToast(err.message || 'Could not get GPS.', 'error');
  }
}

async function submitCustomer(e, id = '') {
  e.preventDefault();
  const btn = document.getElementById('cus-save-btn');
  if (btn) { btn.disabled = true; btn.textContent = 'Saving...'; }
  const list = getCustomersList();
  const existing = id ? list.find(x => x.id === id) : null;
  let imageUrl = existing ? (existing.imageUrl || '') : '';
  if (window._pendingCustomerImage) {
    if (window._pendingCustomerImage.cleared) {
      imageUrl = '';
    } else if (window._pendingCustomerImage.dataUrl) {
      imageUrl = window._pendingCustomerImage.dataUrl;
      const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
      if (state.sheetUrl || isAppsScriptHost) {
        try {
          if (btn) btn.textContent = 'Uploading image...';
          const up = await apiRequest('uploadChatMedia', {
            base64Data: String(imageUrl).replace(/^data:.*?;base64,/, ''),
            mimeType: 'image/jpeg',
            fileName: window._pendingCustomerImage.name || 'customer.jpg',
            folderId: state.driveFolderId || ''
          });
          if (up && up.ok && up.imageUrl) imageUrl = up.imageUrl;
        } catch (err) {}
      }
    }
  }

  const obj = {
    id: id || ('cus_' + Date.now()),
    customerId: document.getElementById('cus-cid').value.trim(),
    addressId: document.getElementById('cus-aid').value.trim(),
    name: document.getElementById('cus-name').value.trim(),
    phone: document.getElementById('cus-phone').value.trim(),
    channel: document.getElementById('cus-channel')?.value || 'Retail',
    gps: document.getElementById('cus-gps')?.value.trim() || '',
    imageUrl,
    address: document.getElementById('cus-addr').value.trim(),
    updatedAt: new Date().toISOString()
  };
  const idx = id ? list.findIndex(x => x.id === id) : -1;
  if (idx >= 0) list[idx] = obj;
  else list.unshift(obj);
  window._pendingCustomerImage = null;
  saveCustomersList(list);
  closeModal();
  renderCurrentPage();
  showToast(`Customer "${obj.name}" (${obj.customerId}) saved!`, 'success');
}

function deleteCustomer(id) {
  if (!confirm('Delete this customer?')) return;
  const list = getCustomersList().filter(c => c.id !== id);
  saveCustomersList(list);
  renderCurrentPage();
  showToast('Customer deleted.', 'info');
}

function onOrderCustomerSelect(cusRecordId) {
  const c = getCustomersList().find(x => x.id === cusRecordId);
  const badgeEl = document.getElementById('ord-cust-ids-badge');
  if (!c) {
    if (badgeEl) badgeEl.innerHTML = '';
    return;
  }
  const nameEl = document.getElementById('ord-cust');
  const phoneEl = document.getElementById('ord-phone');
  const addrEl = document.getElementById('ord-addr');
  if (nameEl) nameEl.value = c.name || '';
  if (phoneEl) phoneEl.value = c.phone || '';
  if (addrEl) addrEl.value = c.address || '';
  if (badgeEl) {
    badgeEl.innerHTML = `<span class="badge badge-blue" style="margin-right:6px;">Customer ID: <code>${escapeHtml(c.customerId)}</code></span><span class="badge badge-purple">Address ID: <code>${escapeHtml(c.addressId)}</code></span>`;
  }
}

function renderOrderCustomerOptions(query = '') {
  const q = String(query || '').trim().toLowerCase();
  const customers = getCustomersList().filter(c =>
    !q ||
    String(c.customerId || '').toLowerCase().includes(q) ||
    String(c.addressId || '').toLowerCase().includes(q) ||
    String(c.name || '').toLowerCase().includes(q) ||
    String(c.phone || '').toLowerCase().includes(q)
  );
  const firstOpt = `<option value="">-- Select Saved Customer (${customers.length}) --</option>`;
  if (customers.length === 0) return '<option value="">No matching customers</option>';
  return firstOpt + customers.map(c => `<option value="${escapeHtml(c.id)}">[${escapeHtml(c.customerId)} | ${escapeHtml(c.addressId)}] ${escapeHtml(c.name)} (${escapeHtml(c.phone || '-')})</option>`).join('');
}

function filterOrderCustomers(query) {
  const sel = document.getElementById('ord-cust-select');
  if (!sel) return;
  sel.innerHTML = renderOrderCustomerOptions(query);
  const opts = Array.from(sel.options).filter(o => o.value);
  if (query.trim() && opts.length === 1) {
    sel.value = opts[0].value;
    onOrderCustomerSelect(opts[0].value);
  }
}

function openNewOrderModal() {
  if (!canStartSaleOrder()) {
    return showToast('Only Admin, Sales, and Accountant roles can start a sale order.', 'error');
  }
  const firstProd = state.products[0];
  const customers = getCustomersList();
  openModal('Sale Start Order', `
    <form onsubmit="submitNewOrder(event)">
      ${customers.length > 0 ? `
        <div class="form-group">
          <label>Select Customer (Customer ID • Address ID)</label>
          <input type="text" id="ord-cust-filter" oninput="filterOrderCustomers(this.value)" placeholder="🔍 Type Customer ID, Address ID, name, or phone to filter..." style="margin-bottom:6px;" />
          <select id="ord-cust-select" onchange="onOrderCustomerSelect(this.value)">
            ${renderOrderCustomerOptions('')}
          </select>
          <div id="ord-cust-ids-badge" style="margin-top:6px;"></div>
        </div>
      ` : ''}
      <div class="form-row">
        <div class="form-group"><label>Customer Name</label><input type="text" id="ord-cust" required /></div>
        <div class="form-group"><label>Phone</label><input type="text" id="ord-phone" required /></div>
      </div>
      <div class="form-group"><label>Delivery Address</label><input type="text" id="ord-addr" required /></div>
      <div class="form-group">
        <label>Select Product</label>
        <div style="position:relative;">
          <input type="text" id="ord-prod-filter" oninput="filterOrderProducts(this.value)" placeholder="🔍 Type SKU code or product name to filter..." style="margin-bottom:6px;" />
          <div id="ord-prod-matches" class="hidden" style="margin-bottom:6px;border:1px solid var(--border);border-radius:10px;max-height:190px;overflow-y:auto;background:#fff;box-shadow:0 6px 18px rgba(15,23,42,0.08);"></div>
        </div>
        <div class="flex" style="align-items:center;">
          <div id="ord-prod-thumb" style="width:38px;height:38px;border-radius:8px;border:1px solid var(--border);background:var(--surface-alt);overflow:hidden;display:flex;align-items:center;justify-content:center;flex-shrink:0;">
            ${firstProd && firstProd.imageUrl ? `<img src="${escapeHtml(firstProd.imageUrl)}" onclick="openMediaFullModal('image','${escapeHtml(firstProd.imageUrl)}')" style="width:100%;height:100%;object-fit:cover;cursor:pointer;" />` : `<span style="font-size:18px;">📦</span>`}
          </div>
          <select id="ord-prod" style="flex:2;min-width:0;" onchange="renderOrderProductThumb(this.value)">
            ${renderOrderProductOptions('')}
          </select>
          <span id="ord-prod-stock-badge" style="flex-shrink:0;white-space:nowrap;">
            ${firstProd ? `<span class="badge badge-red" style="font-weight:700;">Stock: ${firstProd.stock} ${escapeHtml(firstProd.unit || '')}</span>` : ''}
          </span>
          <input type="number" id="ord-qty" value="1" min="1" ${firstProd ? `max="${Math.max(1, Number(firstProd.stock) || 0)}"` : ''} style="width:74px;" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="addOrderLineItem()">+ Add</button>
        </div>
      </div>
      <div id="ord-items-preview" class="mb-2 muted">No items added yet.</div>
      <button type="submit" class="btn btn-primary btn-full">Submit Order → Account Check</button>
    </form>
  `, true, true);
  window._draftOrderItems = [];
}

function renderDraftOrderItems() {
  const box = document.getElementById('ord-items-preview');
  if (!box) return;
  const items = window._draftOrderItems || [];
  if (items.length === 0) {
    box.className = 'mb-2 muted';
    box.innerHTML = 'No items added yet.';
    return;
  }
  box.className = 'mb-2';
  const total = items.reduce((s, i) => s + i.qty * i.price, 0);
  box.innerHTML = `
    <div style="border:1px solid var(--border);border-radius:10px;overflow:hidden;background:#fff;">
      <table style="width:100%;border-collapse:collapse;font-size:13px;">
        <thead>
          <tr style="background:var(--surface-alt);border-bottom:1px solid var(--border);">
            <th style="text-align:left;padding:7px 10px;font-size:11px;color:#475569;">ITEM</th>
            <th style="text-align:center;padding:7px 8px;font-size:11px;color:#475569;">QTY</th>
            <th style="text-align:right;padding:7px 10px;font-size:11px;color:#475569;">TOTAL</th>
            <th style="width:32px;"></th>
          </tr>
        </thead>
        <tbody>
          ${items.map((i, idx) => {
            const prod = state.products.find(x => x.id === i.productId);
            const imgUrl = i.imageUrl || (prod && prod.imageUrl) || '';
            return `
            <tr style="border-bottom:1px solid var(--border);">
              <td style="padding:8px 10px;color:#0f172a;font-weight:700;">
                <div class="flex" style="gap:8px;align-items:center;">
                  ${imgUrl ? `<img src="${escapeHtml(imgUrl)}" onclick="openMediaFullModal('image','${escapeHtml(imgUrl)}')" style="width:32px;height:32px;object-fit:cover;border-radius:6px;border:1px solid var(--border);cursor:pointer;flex-shrink:0;" />` : `<span style="width:32px;height:32px;border-radius:6px;background:var(--surface-alt);border:1px solid var(--border);display:inline-flex;align-items:center;justify-content:center;font-size:14px;flex-shrink:0;">📦</span>`}
                  <div>
                    <span style="font-family:monospace;font-size:11.5px;background:#f1f5f9;padding:1px 5px;border-radius:4px;margin-right:4px;color:#0f172a;">${escapeHtml(i.sku || '-')}</span>
                    <span>${escapeHtml(i.name)}</span>
                  </div>
                </div>
              </td>
              <td style="padding:8px;text-align:center;color:#0f172a;font-weight:700;white-space:nowrap;">${i.qty} × ${formatMoney(i.price)}</td>
              <td style="padding:8px 10px;text-align:right;color:#0f172a;font-weight:700;white-space:nowrap;">${formatMoney(i.qty * i.price)}</td>
              <td style="padding:4px;text-align:center;">
                <button type="button" onclick="removeOrderLineItem(${idx})" style="border:none;background:transparent;color:#dc2626;font-weight:800;cursor:pointer;font-size:14px;" title="Remove">×</button>
              </td>
            </tr>
          `; }).join('')}
        </tbody>
      </table>
      <div style="display:flex;justify-content:space-between;align-items:center;padding:8px 12px;background:#f8fafc;color:#0f172a;font-weight:800;font-size:14px;">
        <span>Total (${items.length} item${items.length > 1 ? 's' : ''})</span>
        <span>${formatMoney(total)}</span>
      </div>
    </div>
  `;
}

function removeOrderLineItem(idx) {
  if (!window._draftOrderItems) return;
  window._draftOrderItems.splice(idx, 1);
  renderDraftOrderItems();
}

function addOrderLineItem() {
  const pid = document.getElementById('ord-prod').value;
  const qtyInput = document.getElementById('ord-qty');
  const qty = Math.floor(Number(qtyInput ? qtyInput.value : 1) || 0);
  const p = state.products.find(x => x.id === pid);
  if (!p) return;
  if (qty <= 0) {
    return showToast('Quantity must be at least 1.', 'error');
  }
  const avail = Number(p.stock) || 0;
  if (avail <= 0) {
    return showToast(`"${p.name}" is out of stock (0 available).`, 'error');
  }
  window._draftOrderItems = window._draftOrderItems || [];
  const existing = window._draftOrderItems.find(x => x.productId === p.id);
  const existingQty = existing ? Number(existing.qty) || 0 : 0;
  if (existingQty + qty > avail) {
    const remaining = Math.max(0, avail - existingQty);
    if (qtyInput && remaining > 0) qtyInput.value = remaining;
    return showToast(`Cannot exceed current stock for "${p.name}" (Stock: ${avail}${existingQty > 0 ? `, already added: ${existingQty}` : ''}).`, 'error');
  }
  if (existing) {
    existing.qty += qty;
  } else {
    window._draftOrderItems.push({ productId: p.id, sku: p.sku || '', name: p.name, imageUrl: p.imageUrl || '', qty, price: Number(p.price) });
  }
  renderDraftOrderItems();
}

async function createSaleOrderStageTask(order, stageKey) {
  const pos = ORDER_STAGE_POSITIONS[stageKey];
  if (!order || !pos) return;
  let assignee = null;
  if ((stageKey === 'DeliveryStart' || stageKey === 'POD') && order.driverId) {
    assignee = state.users.find(u => u.id === order.driverId);
  }
  if (!assignee) {
    assignee = state.users.find(u => u.role === pos.role) ||
      state.users.find(u => u.department === pos.department) ||
      state.users.find(u => u.role === 'Admin') ||
      state.users[0];
  }
  try {
    const tRes = await apiRequest('createTask', {
      companyId: state.user.companyId,
      title: `[Order ${order.orderNo}] ${pos.label} — ${order.customerName}`,
      description: `[OrderId:${order.id}][OrderStage:${stageKey}] ${order.customerPhone || ''} • ${order.customerAddress || ''} • Total ${formatMoney(order.totalAmount)}`,
      assigneeId: assignee ? assignee.id : '',
      assigneeName: assignee ? assignee.name : pos.role,
      department: pos.department,
      priority: 'High',
      status: 'Pending',
      createdBy: state.user.name
    });
    if (tRes && tRes.ok && tRes.task) state.tasks.unshift(tRes.task);
  } catch (err) {}
}

async function completeOrderStageTasks(orderId, stageKey) {
  const matches = state.tasks.filter(t =>
    t.status !== 'Completed' &&
    String(t.description || '').includes(`[OrderId:${orderId}]`) &&
    (!stageKey || String(t.description || '').includes(`[OrderStage:${stageKey}]`))
  );
  for (const t of matches) {
    await changeTaskStatus(t.id, 'Completed');
  }
}

async function submitNewOrder(e) {
  e.preventDefault();
  if (!canStartSaleOrder()) {
    return showToast('Only Admin, Sales, and Accountant roles can start a sale order.', 'error');
  }
  if (!window._draftOrderItems || window._draftOrderItems.length === 0) {
    return showToast('Please click "+ Add" to add at least one product.', 'error');
  }
  for (const item of window._draftOrderItems) {
    const p = state.products.find(x => x.id === item.productId);
    const avail = p ? (Number(p.stock) || 0) : 0;
    if (Number(item.qty) > avail) {
      return showToast(`"${item.name}" exceeds current stock (${item.qty} ordered, ${avail} available).`, 'error');
    }
  }
  const res = await apiRequest('createSaleOrder', {
    companyId: state.user.companyId,
    customerName: document.getElementById('ord-cust').value,
    customerPhone: document.getElementById('ord-phone').value,
    customerAddress: document.getElementById('ord-addr').value,
    items: window._draftOrderItems,
    createdBy: state.user.name
  });
  if (res.ok) {
    state.saleOrders.unshift(res.order);
    await createSaleOrderStageTask(res.order, 'AccountCheck');
    closeModal();
    updateBadges();
    renderCurrentPage();
    showToast('Sale Order ' + res.order.orderNo + ' started & sent to Work & Tasks (Accountant)!', 'success');
  }
}

async function advanceOrderSimple(orderId, completedStage, nextStage, note) {
  const res = await apiRequest('advanceSaleOrder', {
    orderId, completedStage, nextStage, note, actorName: state.user.name
  });
  if (res.ok) {
    await completeOrderStageTasks(orderId, completedStage);
    const ord = state.saleOrders.find(x => x.id === orderId) || res.order;
    if (ord && nextStage && nextStage !== 'Completed') {
      await createSaleOrderStageTask(ord, nextStage);
    }
    await syncFromBackend(false);
    showToast('Order moved to ' + nextStage, 'success');
  }
}

function openWarehouseCheckModal(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  const items = JSON.parse(o.itemsJson || '[]');
  const rows = items.map(it => {
    const p = state.products.find(x => x.id === it.productId);
    const avail = p ? Number(p.stock) : 0;
    const ok = avail >= Number(it.qty);
    const loc = p && (p.warehouse || p.location) ? `${escapeHtml(p.warehouse || '')}${p.location ? ' • ' + escapeHtml(p.location) : ''}` : '-';
    return `<tr><td>${escapeHtml(it.sku ? `[${it.sku}] ` : '')}${escapeHtml(it.name)}</td><td class="muted">${loc}</td><td>${it.qty}</td><td>${avail}</td><td><span class="badge ${ok ? 'badge-green' : 'badge-red'}">${ok ? 'In Stock' : 'Low'}</span></td></tr>`;
  }).join('');

  openModal('Warehouse Stock Check — ' + o.orderNo, `
    <table><thead><tr><th>Product</th><th>Warehouse / Loc</th><th>Ordered</th><th>Available</th><th>Status</th></tr></thead><tbody>${rows}</tbody></table>
    <p class="muted mt-2">Confirming will deduct ordered quantities from warehouse stock and send information to Stock Controller for final confirmation.</p>
    <button class="btn btn-primary btn-full mt-2" onclick="confirmWarehouseCheck('${o.id}')">Confirm Deduct Stock → Stock Controller</button>
  `);
}

async function confirmWarehouseCheck(orderId) {
  const res = await apiRequest('advanceSaleOrder', {
    orderId, completedStage: 'WarehouseCheck', nextStage: 'StockControllerCheck',
    deductStock: true, note: 'Warehouse deducted stock & sent to Stock Controller', actorName: state.user.name
  });
  if (res.ok) {
    await completeOrderStageTasks(orderId, 'WarehouseCheck');
    const ord = state.saleOrders.find(x => x.id === orderId) || res.order;
    if (ord) await createSaleOrderStageTask(ord, 'StockControllerCheck');
    closeModal();
    await syncFromBackend(false);
    showToast('Stock deducted & sent to Stock Controller for confirmation!', 'success');
  }
}

function getLogisticsVehicleRecords() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw2 = localStorage.getItem('sc_vehicles_v2_' + cid);
    if (raw2) {
      const parsed = JSON.parse(raw2);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (e) {}
  let names = ['Truck 01 (2T)', 'Van 01 (1T)', 'Van 02 (1T)', 'Motorbike 01'];
  try {
    const raw = localStorage.getItem('sc_vehicles_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) names = parsed;
    }
  } catch (e) {}
  const records = names.map((n, idx) => ({
    id: 'veh_' + (idx + 1),
    name: String(n),
    plate: '',
    type: String(n).toLowerCase().includes('bike') ? 'Motorbike' : String(n).toLowerCase().includes('van') ? 'Van' : 'Truck',
    capacity: String(n).includes('2T') ? '2,000 kg' : String(n).includes('1T') ? '1,000 kg' : '150 kg',
    status: 'Available',
    driverId: ''
  }));
  try { localStorage.setItem('sc_vehicles_v2_' + cid, JSON.stringify(records)); } catch (e) {}
  return records;
}

function saveLogisticsVehicleRecords(records) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    localStorage.setItem('sc_vehicles_v2_' + cid, JSON.stringify(records));
    localStorage.setItem('sc_vehicles_' + cid, JSON.stringify(records.map(v => v.plate ? `${v.name} (${v.plate})` : v.name)));
  } catch (e) {}
}

function getDriverRoleUsers() {
  return (state.users || []).filter(u => {
    const r = String(u.role || '').trim().toLowerCase();
    return r === 'delivery' || r === 'driver';
  });
}

function getLogisticsVehicles() {
  return getLogisticsVehicleRecords().map(v => v.plate ? `${v.name} (${v.plate})` : v.name);
}

function addLogisticsVehicle(orderId) {
  const v = (prompt('Add Vehicle (e.g. Truck 02 - 2C-1234):', '') || '').trim();
  if (!v) return;
  const records = getLogisticsVehicleRecords();
  if (!records.some(r => r.name.toLowerCase() === v.toLowerCase())) {
    records.push({
      id: 'veh_' + Date.now(),
      name: v,
      plate: '',
      type: v.toLowerCase().includes('bike') ? 'Motorbike' : v.toLowerCase().includes('van') ? 'Van' : 'Truck',
      capacity: '-',
      status: 'Available',
      driverId: ''
    });
    saveLogisticsVehicleRecords(records);
  }
  if (orderId) {
    openLogisticsModal(orderId);
  } else {
    renderCurrentPage();
    showToast(`Vehicle "${v}" added!`, 'success');
  }
}

function addLogisticsVehicleFromPage() {
  openVehicleControlModal();
}

function openVehicleControlModal(vehId = '') {
  const records = getLogisticsVehicleRecords();
  const existing = vehId ? records.find(v => v.id === vehId) : null;
  const drivers = getDriverRoleUsers();
  openModal(existing ? `Edit Vehicle — ${existing.name}` : 'Add Vehicle', `
    <form onsubmit="saveVehicleControlForm(event, '${escapeHtml(vehId)}')">
      <div class="form-group">
        <label>Vehicle Name</label>
        <input type="text" id="veh-name" value="${existing ? escapeHtml(existing.name) : ''}" placeholder="e.g. Truck 02 (2T)" required />
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Plate Number</label>
          <input type="text" id="veh-plate" value="${existing ? escapeHtml(existing.plate || '') : ''}" placeholder="e.g. 2C-1234" />
        </div>
        <div class="form-group">
          <label>Type</label>
          <select id="veh-type">
            ${['Truck', 'Van', 'Pickup', 'Motorbike'].map(t => `<option ${existing && existing.type === t ? 'selected' : ''}>${t}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="form-row">
        <div class="form-group">
          <label>Max Capacity</label>
          <input type="text" id="veh-cap" value="${existing ? escapeHtml(existing.capacity || '') : ''}" placeholder="e.g. 2,000 kg" />
        </div>
        <div class="form-group">
          <label>Status</label>
          <select id="veh-status">
            ${['Available', 'On Route', 'Maintenance', 'Inactive'].map(s => `<option ${existing && existing.status === s ? 'selected' : ''}>${s}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="form-group">
        <label>Default Assigned Driver</label>
        <select id="veh-driver">
          <option value="">-- Unassigned --</option>
          ${drivers.map(u => `<option value="${u.id}" ${existing && existing.driverId === u.id ? 'selected' : ''}>${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('')}
        </select>
      </div>
      <button type="submit" class="btn btn-primary btn-full">${existing ? 'Save Vehicle' : '+ Add Vehicle'}</button>
    </form>
  `);
}

function saveVehicleControlForm(e, vehId) {
  e.preventDefault();
  const records = getLogisticsVehicleRecords();
  const payload = {
    id: vehId || ('veh_' + Date.now()),
    name: document.getElementById('veh-name').value.trim(),
    plate: document.getElementById('veh-plate').value.trim(),
    type: document.getElementById('veh-type').value,
    capacity: document.getElementById('veh-cap').value.trim() || '-',
    status: document.getElementById('veh-status').value,
    driverId: document.getElementById('veh-driver').value
  };
  if (vehId) {
    const idx = records.findIndex(v => v.id === vehId);
    if (idx >= 0) records[idx] = payload;
  } else {
    records.push(payload);
  }
  saveLogisticsVehicleRecords(records);
  closeModal();
  renderCurrentPage();
  showToast(vehId ? 'Vehicle updated!' : 'Vehicle added!', 'success');
}

function deleteVehicleControl(vehId) {
  if (!confirm('Remove this vehicle from fleet?')) return;
  const records = getLogisticsVehicleRecords().filter(v => v.id !== vehId);
  saveLogisticsVehicleRecords(records);
  renderCurrentPage();
  showToast('Vehicle removed.', 'info');
}

function setLogisticsTab(tab) {
  state.logisticsTab = tab;
  renderCurrentPage();
}

function setLogisticsStaffVehicle(userId, vehName) {
  const records = getLogisticsVehicleRecords();
  records.forEach(v => {
    if (v.driverId === userId) v.driverId = '';
    if ((v.plate ? `${v.name} (${v.plate})` : v.name) === vehName || v.name === vehName) {
      v.driverId = userId;
    }
  });
  saveLogisticsVehicleRecords(records);
  renderCurrentPage();
  showToast('Driver vehicle assignment updated!', 'success');
}

function resolveOrderLatLng(o, idx = 0) {
  const customers = getCustomersList();
  const c = customers.find(x =>
    (o.customerPhone && String(x.phone || '').trim() === String(o.customerPhone || '').trim()) ||
    (o.customerName && String(x.name || '').trim().toLowerCase() === String(o.customerName || '').trim().toLowerCase())
  );
  const parseCoords = (txt) => {
    const m = String(txt || '').match(/(-?\d{1,3}\.\d+)\s*,\s*(-?\d{1,3}\.\d+)/);
    return m ? [parseFloat(m[1]), parseFloat(m[2])] : null;
  };
  if (c) {
    const fromGps = parseCoords(c.gps);
    if (fromGps) return { lat: fromGps[0], lng: fromGps[1], exact: true };
    const fromAddr = parseCoords(c.address);
    if (fromAddr) return { lat: fromAddr[0], lng: fromAddr[1], exact: true };
  }
  const fromOrdAddr = parseCoords(o.customerAddress);
  if (fromOrdAddr) return { lat: fromOrdAddr[0], lng: fromOrdAddr[1], exact: true };
  const cfg = typeof getAttendanceCfg === 'function' ? getAttendanceCfg() : null;
  const baseLat = cfg && cfg.zoneLat ? Number(cfg.zoneLat) : 11.556374;
  const baseLng = cfg && cfg.zoneLng ? Number(cfg.zoneLng) : 104.928209;
  const angle = (idx * 1.35) % (Math.PI * 2);
  const dist = 0.012 + (idx % 4) * 0.006;
  return { lat: +(baseLat + Math.sin(angle) * dist).toFixed(6), lng: +(baseLng + Math.cos(angle) * dist).toFixed(6), exact: false };
}

function toggleLogisticsRouteOrder(orderId) {
  if (!Array.isArray(window._logisticsRouteOrderIds)) window._logisticsRouteOrderIds = [];
  const idx = window._logisticsRouteOrderIds.indexOf(orderId);
  if (idx >= 0) {
    window._logisticsRouteOrderIds.splice(idx, 1);
  } else {
    window._logisticsRouteOrderIds.push(orderId);
  }
  renderCurrentPage();
}

function clearLogisticsRouteSelection() {
  window._logisticsRouteOrderIds = [];
  renderCurrentPage();
}

function switchLogisticsBasemap(key) {
  window._logisticsBasemap = key;
  initLogisticsMap();
}

function getLogisticsWarehouseOrigin() {
  const whs = typeof getWarehouses === 'function' ? getWarehouses() : [];
  for (const w of whs) {
    const m = String(w.gps || '').match(/(-?\d{1,3}\.\d+)\s*,\s*(-?\d{1,3}\.\d+)/);
    if (m) return { lat: parseFloat(m[1]), lng: parseFloat(m[2]), name: w.name || 'Warehouse' };
  }
  const cfg = typeof getAttendanceCfg === 'function' ? getAttendanceCfg() : null;
  return {
    lat: cfg && cfg.zoneLat ? Number(cfg.zoneLat) : 11.556374,
    lng: cfg && cfg.zoneLng ? Number(cfg.zoneLng) : 104.928209,
    name: 'Warehouse'
  };
}

function initLogisticsMap() {
  const el = document.getElementById('logistics-assign-map');
  if (!el) return;
  if (typeof window.L === 'undefined') {
    el.innerHTML = '<div style="display:grid;place-items:center;height:100%;padding:20px;text-align:center;color:#64748b;font-size:13px;">Map requires internet connection (Leaflet CDN).</div>';
    return;
  }
  if (window._logisticsLeafletMap) {
    try { window._logisticsLeafletMap.remove(); } catch (e) {}
    window._logisticsLeafletMap = null;
  }
  const whOrigin = getLogisticsWarehouseOrigin();
  const whLat = whOrigin.lat;
  const whLng = whOrigin.lng;
  const basemapKey = window._logisticsBasemap || 'google_streets';
  const savedView = window._logisticsMapView;
  const initCenter = savedView ? [savedView.lat, savedView.lng] : [whLat, whLng];
  const initZoom = savedView ? savedView.zoom : 12;

  const map = L.map('logistics-assign-map', { zoomControl: true }).setView(initCenter, initZoom);
  window._logisticsLeafletMap = map;
  map.on('moveend zoomend', () => {
    const c = map.getCenter();
    window._logisticsMapView = { lat: c.lat, lng: c.lng, zoom: map.getZoom() };
  });

  const layers = {
    google_streets: L.tileLayer('https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' }),
    google_hybrid: L.tileLayer('https://mt1.google.com/vt/lyrs=y&x={x}&y={y}&z={z}', { maxZoom: 20, attribution: '&copy; Google Maps' })
  };
  (layers[basemapKey] || layers.google_streets).addTo(map);

  const whIcon = L.divIcon({
    className: 'custom-wh-pin',
    html: '<div style="background:#0f172a;color:#fff;padding:4px 8px;border-radius:8px;font-size:11px;font-weight:700;white-space:nowrap;border:2px solid #fff;box-shadow:0 2px 8px rgba(0,0,0,0.3);">🏭 Warehouse</div>',
    iconSize: [90, 26],
    iconAnchor: [45, 13]
  });
  L.marker([whLat, whLng], { icon: whIcon }).addTo(map).bindPopup('<strong>Warehouse / Origin</strong>');

  const pending = (state.saleOrders || []).filter(o => o.stage === 'LogisticsRoute');
  const selectedIds = Array.isArray(window._logisticsRouteOrderIds) ? window._logisticsRouteOrderIds : [];
  const boundsPts = [[whLat, whLng]];
  const routePts = [[whLat, whLng]];
  const coordMap = {};

  pending.forEach((o, i) => {
    const pos = resolveOrderLatLng(o, i);
    coordMap[o.id] = pos;
    boundsPts.push([pos.lat, pos.lng]);
    const stopIdx = selectedIds.indexOf(o.id);
    const isSel = stopIdx >= 0;
    const bg = isSel ? '#2563eb' : '#ef4444';
    const label = isSel ? `${stopIdx + 1}` : '•';
    const icon = L.divIcon({
      className: 'custom-ord-pin',
      html: `<div style="width:28px;height:28px;border-radius:50%;background:${bg};color:#fff;font-weight:800;font-size:12px;display:flex;align-items:center;justify-content:center;border:2px solid #fff;box-shadow:0 2px 8px rgba(0,0,0,0.3);cursor:pointer;">${label}</div>`,
      iconSize: [28, 28],
      iconAnchor: [14, 14]
    });
    const m = L.marker([pos.lat, pos.lng], { icon }).addTo(map);
    m.bindTooltip(`${escapeHtml(o.orderNo)} • ${escapeHtml(o.customerName)} (${formatMoney(o.totalAmount)})`, { direction: 'top' });
    m.on('click', () => toggleLogisticsRouteOrder(o.id));
  });

  selectedIds.forEach(id => {
    if (coordMap[id]) routePts.push([coordMap[id].lat, coordMap[id].lng]);
  });
  if (routePts.length > 1) {
    L.polyline(routePts, { color: '#2563eb', weight: 4, opacity: 0.85, dashArray: '8, 6' }).addTo(map);
  }
  if (!savedView && boundsPts.length > 1) {
    map.fitBounds(L.latLngBounds(boundsPts), { padding: [40, 40], maxZoom: 14 });
  }
}

function getLogisticsDraftRoutes() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    const raw = localStorage.getItem('sc_logistics_drafts_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {}
  return [];
}

function saveLogisticsDraftRoutes(list) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try { localStorage.setItem('sc_logistics_drafts_' + cid, JSON.stringify(list)); } catch (e) {}
}

function saveCurrentLogisticsDraftRoute() {
  const selectedIds = Array.isArray(window._logisticsRouteOrderIds) ? window._logisticsRouteOrderIds.filter(Boolean) : [];
  if (selectedIds.length === 0) {
    return showToast('Click order pins on the map (or checkboxes) to select stops for the draft.', 'error');
  }
  const vehicle = document.getElementById('lmap-vehicle')?.value || '';
  const driverId = document.getElementById('lmap-driver')?.value || '';
  const routeZone = document.getElementById('lmap-route')?.value.trim() || 'Draft Route';
  const driver = state.users.find(u => u.id === driverId);
  const drafts = getLogisticsDraftRoutes();
  const editId = window._editingLogisticsDraftId;
  const draftObj = {
    id: editId || ('drf_' + Date.now()),
    routeZone,
    vehicle,
    driverId,
    driverName: driver ? driver.name : '',
    orderIds: [...selectedIds],
    updatedAt: new Date().toISOString()
  };
  if (editId) {
    const idx = drafts.findIndex(d => d.id === editId);
    if (idx >= 0) drafts[idx] = draftObj;
    else drafts.unshift(draftObj);
  } else {
    drafts.unshift(draftObj);
  }
  saveLogisticsDraftRoutes(drafts);
  window._editingLogisticsDraftId = null;
  window._logisticsRouteOrderIds = [];
  renderCurrentPage();
  showToast(`Saved draft route "${routeZone}" (${selectedIds.length} stops)!`, 'success');
}

function loadLogisticsDraftRoute(draftId) {
  const drafts = getLogisticsDraftRoutes();
  const d = drafts.find(x => x.id === draftId);
  if (!d) return;
  window._editingLogisticsDraftId = d.id;
  window._logisticsRouteOrderIds = Array.isArray(d.orderIds) ? [...d.orderIds] : [];
  window._logisticsDraftForm = { vehicle: d.vehicle || '', driverId: d.driverId || '', routeZone: d.routeZone || 'Route A' };
  renderCurrentPage();
  showToast(`Loaded draft "${d.routeZone}" onto map for editing.`, 'info');
}

function deleteLogisticsDraftRoute(draftId) {
  const drafts = getLogisticsDraftRoutes().filter(d => d.id !== draftId);
  saveLogisticsDraftRoutes(drafts);
  if (window._editingLogisticsDraftId === draftId) window._editingLogisticsDraftId = null;
  renderCurrentPage();
  showToast('Draft route deleted.', 'info');
}

async function submitLogisticsDraftRoute(draftId) {
  const drafts = getLogisticsDraftRoutes();
  const d = drafts.find(x => x.id === draftId);
  if (!d) return;
  window._logisticsRouteOrderIds = Array.isArray(d.orderIds) ? [...d.orderIds] : [];
  window._editingLogisticsDraftId = d.id;
  await assignLogisticsMapRoute({
    orderIds: d.orderIds,
    vehicle: d.vehicle,
    driverId: d.driverId,
    routeZone: d.routeZone,
    draftId: d.id
  });
}

async function returnOrderToLogisticsRoute(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (o.stage === 'Completed') {
    return showToast('Delivered orders are completed and cannot be returned.', 'error');
  }
  const res = await apiRequest('advanceSaleOrder', {
    orderId,
    completedStage: o.stage,
    nextStage: 'LogisticsRoute',
    note: 'Returned to Logistics Map Route for route update',
    actorName: state.user.name
  });
  if (res && res.ok) {
    await completeOrderStageTasks(orderId, o.stage);
    o.stage = 'LogisticsRoute';
    await createSaleOrderStageTask(o, 'LogisticsRoute');
    if (!Array.isArray(window._logisticsRouteOrderIds)) window._logisticsRouteOrderIds = [];
    if (!window._logisticsRouteOrderIds.includes(orderId)) window._logisticsRouteOrderIds.push(orderId);
    await syncFromBackend(false);
    showToast(`Order ${o.orderNo} returned to Map Route for update!`, 'success');
  }
}

async function assignLogisticsMapRoute(override = null) {
  const selectedIds = Array.isArray(override?.orderIds)
    ? override.orderIds.filter(Boolean)
    : (Array.isArray(window._logisticsRouteOrderIds) ? window._logisticsRouteOrderIds.filter(Boolean) : []);
  if (selectedIds.length === 0) {
    return showToast('Click order pins on the map (or checkboxes) to select stops first.', 'error');
  }
  const vehicle = override?.vehicle || document.getElementById('lmap-vehicle')?.value || '';
  const driverId = override?.driverId || document.getElementById('lmap-driver')?.value || '';
  const routeZone = override?.routeZone || document.getElementById('lmap-route')?.value.trim() || 'Assigned Map Route';
  const driver = state.users.find(u => u.id === driverId);
  if (!vehicle || !driver) {
    return showToast('Please select both Vehicle and Driver.', 'error');
  }
  const routeInfo = `${vehicle} • ${routeZone} (${selectedIds.length} stops)`;
  for (let i = 0; i < selectedIds.length; i++) {
    const orderId = selectedIds[i];
    const res = await apiRequest('advanceSaleOrder', {
      orderId,
      completedStage: 'LogisticsRoute',
      nextStage: 'DeliveryStart',
      driverId: driver.id,
      driverName: driver.name,
      routeInfo: `${routeInfo} [Stop #${i + 1}]`,
      note: `Map route assigned: ${routeInfo} [Stop #${i + 1}] → Driver: ${driver.name}`,
      actorName: state.user.name
    });
    if (res && res.ok) {
      await completeOrderStageTasks(orderId, 'LogisticsRoute');
      const ord = state.saleOrders.find(x => x.id === orderId) || res.order;
      if (ord) {
        ord.stage = 'DeliveryStart';
        ord.driverId = driver.id;
        ord.driverName = driver.name;
        ord.routeInfo = `${routeInfo} [Stop #${i + 1}]`;
        await createSaleOrderStageTask(ord, 'DeliveryStart');
      }
    }
  }
  const usedDraftId = override?.draftId || window._editingLogisticsDraftId;
  if (usedDraftId) {
    saveLogisticsDraftRoutes(getLogisticsDraftRoutes().filter(d => d.id !== usedDraftId));
    window._editingLogisticsDraftId = null;
  }
  window._logisticsRouteOrderIds = [];
  window._logisticsDraftForm = null;
  await syncFromBackend(false);
  showToast(`Submitted ${selectedIds.length} order(s) for delivery to ${driver.name}!`, 'success');
}

function renderLogisticsPage() {
  const tab = state.logisticsTab || 'dispatch';
  const vehicles = getLogisticsVehicleRecords();
  const pendingLogistics = (state.saleOrders || []).filter(o => o.stage === 'LogisticsRoute');
  const activeDeliveries = (state.saleOrders || []).filter(o => o.stage === 'DeliveryStart' || o.stage === 'POD');
  const dispatched = (state.saleOrders || []).filter(o => ['DeliveryStart', 'POD', 'Completed'].includes(o.stage));
  const staffList = (state.users || []).filter(u =>
    u.role === 'Delivery' || u.role === 'Logistics' || u.department === 'Delivery' || u.department === 'Logistics'
  );
  const todayStr = getLocalDateStr();

  let tabContent = '';
  if (tab === 'vehicles') {
    tabContent = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">🚚 Vehicle Control (${vehicles.length})</div>
            <div class="muted">Manage fleet vehicles, plates, capacity, status, and assigned drivers</div>
          </div>
          <button type="button" class="btn btn-primary btn-sm" onclick="openVehicleControlModal()">+ Add Vehicle</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th>Vehicle</th><th>Plate</th><th>Type</th><th>Capacity</th><th>Assigned Driver</th><th>Active Loads</th><th>Status</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${vehicles.length === 0 ? '<tr><td colspan="8" class="muted">No vehicles configured.</td></tr>' : vehicles.map(v => {
                const label = v.plate ? `${v.name} (${v.plate})` : v.name;
                const loadCount = activeDeliveries.filter(d => String(d.routeInfo || '').includes(v.name)).length;
                const drv = state.users.find(u => u.id === v.driverId);
                return `
                  <tr>
                    <td><strong>${escapeHtml(v.name)}</strong></td>
                    <td><code>${escapeHtml(v.plate || '-')}</code></td>
                    <td>${escapeHtml(v.type || 'Truck')}</td>
                    <td>${escapeHtml(v.capacity || '-')}</td>
                    <td>${drv ? `${escapeHtml(drv.name)} (${escapeHtml(drv.role)})` : '<span class="muted">Unassigned</span>'}</td>
                    <td><span class="badge ${loadCount > 0 ? 'badge-blue' : 'badge-green'}">${loadCount} active</span></td>
                    <td><span class="badge ${v.status === 'Available' ? 'badge-green' : v.status === 'On Route' ? 'badge-blue' : v.status === 'Maintenance' ? 'badge-yellow' : 'badge-red'}">${escapeHtml(v.status || 'Available')}</span></td>
                    <td>
                      <div class="flex" style="gap:6px;">
                        <button type="button" class="btn btn-secondary btn-sm" onclick="openVehicleControlModal('${v.id}')">✏️ Edit</button>
                        <button type="button" class="btn btn-danger btn-sm" onclick="deleteVehicleControl('${v.id}')">🗑</button>
                      </div>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (tab === 'staff') {
    const allStaff = staffList.length > 0 ? staffList : (state.users || []);
    tabContent = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">👷 Staff Control (${allStaff.length})</div>
            <div class="muted">Monitor Logistics &amp; Driver staff, attendance, assigned vehicles, and active deliveries</div>
          </div>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th>Staff</th><th>Role / Dept</th><th>Today Attendance</th><th>Assigned Vehicle</th><th>Active Deliveries</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${allStaff.length === 0 ? '<tr><td colspan="6" class="muted">No logistics or driver staff found.</td></tr>' : allStaff.map(u => {
                const att = (state.attendance || []).find(a => a.userId === u.id && normalizeAttDate(a.date) === todayStr);
                const activeCount = activeDeliveries.filter(d => d.driverId === u.id || String(d.driverName || '').trim().toLowerCase() === String(u.name || '').trim().toLowerCase()).length;
                const assignedVeh = vehicles.find(v => v.driverId === u.id);
                const assignedLabel = assignedVeh ? (assignedVeh.plate ? `${assignedVeh.name} (${assignedVeh.plate})` : assignedVeh.name) : '';
                return `
                  <tr>
                    <td>
                      <div class="flex" style="gap:8px;align-items:center;">
                        <div class="avatar" style="width:30px;height:30px;font-size:12px;">${escapeHtml((u.name || 'U')[0].toUpperCase())}</div>
                        <div>
                          <strong>${escapeHtml(u.name)}</strong>
                          <div class="muted" style="font-size:11px;">${escapeHtml(u.email || '')}</div>
                        </div>
                      </div>
                    </td>
                    <td>
                      <span class="badge badge-purple">${escapeHtml(u.role)}</span>
                      <div class="muted" style="font-size:11.5px;margin-top:2px;">${escapeHtml(u.department || '-')}</div>
                    </td>
                    <td>
                      ${att
                        ? `<span class="badge ${att.checkOut ? 'badge-blue' : 'badge-green'}">${att.checkOut ? 'Out: ' + formatTimeOnly(att.checkOut) : 'In: ' + formatTimeOnly(att.checkIn)}</span>`
                        : `<span class="badge badge-yellow">Not Checked In</span>`}
                    </td>
                    <td>
                      <select onchange="setLogisticsStaffVehicle('${u.id}', this.value)" style="padding:5px 8px;border-radius:6px;border:1px solid var(--border);font-size:12.5px;">
                        <option value="">-- None --</option>
                        ${vehicles.map(v => {
                          const lbl = v.plate ? `${v.name} (${v.plate})` : v.name;
                          return `<option value="${escapeHtml(lbl)}" ${assignedLabel === lbl ? 'selected' : ''}>${escapeHtml(lbl)}</option>`;
                        }).join('')}
                      </select>
                    </td>
                    <td><span class="badge ${activeCount > 0 ? 'badge-blue' : 'badge-green'}">${activeCount} order${activeCount !== 1 ? 's' : ''}</span></td>
                    <td>
                      <button type="button" class="btn btn-secondary btn-sm" onclick="startDirectChatWithUser('${u.id}')">💬 Chat</button>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else {
    const selectedIds = Array.isArray(window._logisticsRouteOrderIds) ? window._logisticsRouteOrderIds : [];
    const basemapKey = window._logisticsBasemap || 'google_streets';
    const vehOptions = getLogisticsVehicles();
    const driversList = getDriverRoleUsers();
    const cfg = typeof getAttendanceCfg === 'function' ? getAttendanceCfg() : null;
    const whLat = cfg && cfg.zoneLat ? Number(cfg.zoneLat) : 11.556374;
    const whLng = cfg && cfg.zoneLng ? Number(cfg.zoneLng) : 104.928209;
    const drafts = getLogisticsDraftRoutes();
    const df = window._logisticsDraftForm || {};
    const selectedStops = selectedIds.map(id => pendingLogistics.find(o => o.id === id)).filter(Boolean);
    const gmapsUrl = selectedStops.length > 0
      ? `https://www.google.com/maps/dir/${whLat},${whLng}/` + selectedStops.map((o, i) => {
          const p = resolveOrderLatLng(o, i);
          return `${p.lat},${p.lng}`;
        }).join('/')
      : '';

    tabContent = `
      <div class="card">
        <div class="card-header" style="flex-wrap:wrap;gap:8px;">
          <div>
            <div class="card-title">🗺 Map Route Assignment</div>
            <div class="muted">Click red order pins to draft a multi-order route, save as Draft, or Submit for Delivery</div>
          </div>
          <div class="flex" style="gap:6px;flex-wrap:wrap;">
            <button type="button" class="btn btn-sm ${basemapKey === 'google_streets' ? 'btn-primary' : 'btn-secondary'}" onclick="switchLogisticsBasemap('google_streets')">Google Map</button>
            <button type="button" class="btn btn-sm ${basemapKey === 'google_hybrid' ? 'btn-primary' : 'btn-secondary'}" onclick="switchLogisticsBasemap('google_hybrid')">Satellite</button>
          </div>
        </div>
        <div style="display:grid;grid-template-columns:minmax(0,1.6fr) minmax(260px,1fr);gap:14px;align-items:start;">
          <div id="logistics-assign-map" style="height:340px;border-radius:12px;border:1px solid var(--border);overflow:hidden;background:#e2e8f0;z-index:1;"></div>
          <div style="display:flex;flex-direction:column;gap:10px;background:var(--surface-alt);padding:12px;border-radius:12px;border:1px solid var(--border);">
            <div class="flex-between">
              <strong style="font-size:13.5px;">Route Stops (${selectedStops.length})</strong>
              ${selectedStops.length > 0 ? `<button type="button" class="link-btn" onclick="clearLogisticsRouteSelection()" style="color:#dc2626;">Clear</button>` : ''}
            </div>
            <div style="max-height:115px;overflow-y:auto;display:flex;flex-direction:column;gap:4px;">
              ${selectedStops.length === 0
                ? '<div class="muted" style="font-size:12px;">No stops selected. Click pins on the map to add stops in order.</div>'
                : selectedStops.map((o, i) => `
                    <div class="flex-between" style="background:#fff;padding:5px 8px;border-radius:8px;border:1px solid var(--border);font-size:12px;">
                      <span><strong style="color:#2563eb;">#${i + 1}</strong> ${escapeHtml(o.orderNo)} — ${escapeHtml(o.customerName)}</span>
                      <button type="button" onclick="toggleLogisticsRouteOrder('${o.id}')" style="border:none;background:transparent;color:#dc2626;cursor:pointer;font-weight:700;">×</button>
                    </div>
                  `).join('')}
            </div>
            <div class="form-group" style="margin-bottom:0;">
              <label style="font-size:12px;">Vehicle</label>
              <select id="lmap-vehicle">${vehOptions.map(v => `<option value="${escapeHtml(v)}" ${df.vehicle === v ? 'selected' : ''}>${escapeHtml(v)}</option>`).join('')}</select>
            </div>
            <div class="form-group" style="margin-bottom:0;">
              <label style="font-size:12px;">Driver Person</label>
              <select id="lmap-driver">${driversList.length ? driversList.map(u => `<option value="${u.id}" ${df.driverId === u.id ? 'selected' : ''}>${escapeHtml(u.name)} (${escapeHtml(u.role)})</option>`).join('') : '<option value="">No driver role user found</option>'}</select>
            </div>
            <div class="form-group" style="margin-bottom:0;">
              <label style="font-size:12px;">Route Name / Zone</label>
              <input type="text" id="lmap-route" placeholder="e.g. Route A — Phnom Penh" value="${escapeHtml(df.routeZone || 'Route A')}" />
            </div>
            <div class="flex" style="gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary btn-sm" style="flex:1;" onclick="saveCurrentLogisticsDraftRoute()">💾 Save Draft</button>
              <button type="button" class="btn btn-primary btn-sm" style="flex:1;" onclick="assignLogisticsMapRoute()">🚚 Submit Delivery (${selectedStops.length})</button>
              ${gmapsUrl ? `<a href="${escapeHtml(gmapsUrl)}" target="_blank" rel="noopener" class="btn btn-secondary btn-sm">↗ Map</a>` : ''}
            </div>
          </div>
        </div>
      </div>

      ${drafts.length > 0 ? `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">📝 Draft Routes (${drafts.length})</div>
            <div class="muted">Saved draft routes not yet submitted for delivery — load onto map to update or submit when ready</div>
          </div>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th>Route Name</th><th>Stops</th><th>Vehicle</th><th>Driver</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${drafts.map(d => `
                <tr>
                  <td><strong>${escapeHtml(d.routeZone)}</strong></td>
                  <td><span class="badge badge-blue">${(d.orderIds || []).length} order(s)</span></td>
                  <td>${escapeHtml(d.vehicle || '-')}</td>
                  <td>${escapeHtml(d.driverName || '-')}</td>
                  <td>
                    <div class="flex" style="gap:6px;flex-wrap:wrap;">
                      <button type="button" class="btn btn-secondary btn-sm" onclick="loadLogisticsDraftRoute('${d.id}')">🗺 Edit on Map</button>
                      <button type="button" class="btn btn-primary btn-sm" onclick="submitLogisticsDraftRoute('${d.id}')">🚚 Submit Delivery</button>
                      <button type="button" class="btn btn-danger btn-sm" onclick="deleteLogisticsDraftRoute('${d.id}')">🗑</button>
                    </div>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
      ` : ''}

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">Pending Route &amp; Driver Assignment (${pendingLogistics.length})</div>
            <div class="muted">Assign vehicle, route, and driver to orders confirmed by Stock Controller</div>
          </div>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th style="width:36px;">Route</th><th>Order No</th><th>Customer</th><th>Items</th><th>Total</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${pendingLogistics.length === 0 ? '<tr><td colspan="6" class="muted">No orders waiting for logistics assignment.</td></tr>' : pendingLogistics.map(o => {
                let items = [];
                try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
                const stopIdx = selectedIds.indexOf(o.id);
                return `
                  <tr>
                    <td>
                      <input type="checkbox" ${stopIdx >= 0 ? 'checked' : ''} onchange="toggleLogisticsRouteOrder('${o.id}')" title="Add/remove from map route" />
                      ${stopIdx >= 0 ? `<span class="badge badge-blue" style="font-size:10.5px;padding:1px 5px;">#${stopIdx + 1}</span>` : ''}
                    </td>
                    <td><strong style="cursor:pointer;color:var(--primary);" onclick="openSaleOrderDetailModal('${o.id}')">${escapeHtml(o.orderNo)}</strong></td>
                    <td>
                      <strong>${escapeHtml(o.customerName)}</strong>
                      <div class="muted" style="font-size:12px;">📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
                    </td>
                    <td>${items.map(i => `${escapeHtml(i.name)} × ${i.qty}`).join(', ') || '-'}</td>
                    <td><strong>${formatMoney(o.totalAmount)}</strong></td>
                    <td><button type="button" class="btn btn-primary btn-sm" onclick="openLogisticsModal('${o.id}')">🗺 Assign Route &amp; Driver</button></td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <div class="card">
        <div class="card-header"><div class="card-title">Dispatched Orders (${dispatched.length})</div></div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th>Order No</th><th>Customer</th><th>Vehicle &amp; Route</th><th>Driver</th><th>Stage</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${dispatched.length === 0 ? '<tr><td colspan="6" class="muted">No dispatched orders yet.</td></tr>' : dispatched.map(o => `
                <tr>
                  <td><strong style="cursor:pointer;color:var(--primary);" onclick="openSaleOrderDetailModal('${o.id}')">${escapeHtml(o.orderNo)}</strong></td>
                  <td>${escapeHtml(o.customerName)}</td>
                  <td>${escapeHtml(o.routeInfo || '-')}</td>
                  <td>${escapeHtml(o.driverName || '-')}</td>
                  <td><span class="badge ${o.stage === 'Completed' ? 'badge-green' : o.stage === 'POD' ? 'badge-purple' : 'badge-blue'}">${escapeHtml(o.stage)}</span></td>
                  <td>
                    ${o.stage !== 'Completed'
                      ? `<button type="button" class="btn btn-secondary btn-sm" onclick="returnOrderToLogisticsRoute('${o.id}')">↩️ Return to Map Route</button>`
                      : `<span class="muted" style="font-size:12px;">Completed</span>`}
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  }

  return `
    <div class="settings-layout">
      <div class="card settings-menu">
        <button type="button" class="settings-menu-btn ${tab === 'dispatch' ? 'active' : ''}" onclick="setLogisticsTab('dispatch')">
          <span>🗺</span><span>Dispatch &amp; Routes (${pendingLogistics.length})</span>
        </button>
        <button type="button" class="settings-menu-btn ${tab === 'vehicles' ? 'active' : ''}" onclick="setLogisticsTab('vehicles')">
          <span>🚚</span><span>Vehicle Control (${vehicles.length})</span>
        </button>
        <button type="button" class="settings-menu-btn ${tab === 'staff' ? 'active' : ''}" onclick="setLogisticsTab('staff')">
          <span>👷</span><span>Staff Control (${staffList.length})</span>
        </button>
      </div>
      <div>
        ${tabContent}
      </div>
    </div>
  `;
}

function openLogisticsModal(orderId) {
  if (!canUserActOnOrderStage('LogisticsRoute')) {
    return showToast('Only Logistics or Admin can assign route & driver.', 'error');
  }
  const o = state.saleOrders.find(x => x.id === orderId);
  let items = [];
  try { items = o ? JSON.parse(o.itemsJson || '[]') : []; } catch (e) {}
  const vehicles = getLogisticsVehicles();
  const activeDeliveries = (state.saleOrders || []).filter(x => x.stage === 'DeliveryStart' || x.stage === 'POD');
  const drivers = getDriverRoleUsers();

  openModal('Logistics — Check Vehicle, Load & Assign Driver (' + (o ? o.orderNo : '') + ')', `
    <form onsubmit="submitLogisticsRoute(event, '${orderId}')">
      <div style="margin-bottom:12px;border:1px solid var(--border);border-radius:10px;padding:10px;background:var(--surface-alt);">
        <div style="font-size:12px;font-weight:700;color:#0f172a;margin-bottom:6px;">📦 Load Summary (${items.length} item${items.length !== 1 ? 's' : ''})</div>
        ${items.map(it => {
          const p = state.products.find(x => x.id === it.productId);
          return `<div style="font-size:12.5px;color:#0f172a;">• <strong>${escapeHtml(it.name)}</strong> × <strong>${it.qty}</strong> ${p && p.cartonSize ? `<span class="muted">(${escapeHtml(p.cartonSize)})</span>` : ''}</div>`;
        }).join('')}
      </div>
      <div class="form-group">
        <div class="flex-between" style="margin-bottom:4px;">
          <label style="margin:0;">Select Vehicle (Current Load)</label>
          <button type="button" class="link-btn" onclick="addLogisticsVehicle('${orderId}')">+ Add Vehicle</button>
        </div>
        <select id="log-vehicle" required>
          ${vehicles.map(v => {
            const loadCount = activeDeliveries.filter(d => String(d.routeInfo || '').includes(v)).length;
            return `<option value="${escapeHtml(v)}">${escapeHtml(v)} — ${loadCount} active load${loadCount !== 1 ? 's' : ''}</option>`;
          }).join('')}
        </select>
      </div>
      <div class="form-group">
        <label>Route / Delivery Zone</label>
        <input type="text" id="log-route" value="${o && o.customerAddress ? escapeHtml(o.customerAddress) : ''}" placeholder="e.g. Route B — Toul Kork" required />
      </div>
      <div class="form-group">
        <label>Assign Driver Person</label>
        <select id="log-driver" required>
          ${drivers.map(u => {
            const drvCount = activeDeliveries.filter(d => d.driverId === u.id).length;
            return `<option value="${u.id}">${escapeHtml(u.name)} (${escapeHtml(u.role)}) — ${drvCount} active</option>`;
          }).join('')}
        </select>
      </div>
      <button type="submit" class="btn btn-primary btn-full">🚚 Assign Vehicle &amp; Driver → Delivery</button>
    </form>
  `);
}

async function submitLogisticsRoute(e, orderId) {
  e.preventDefault();
  const did = document.getElementById('log-driver').value;
  const driver = state.users.find(u => u.id === did);
  const vehicle = document.getElementById('log-vehicle')?.value || '';
  const routeText = document.getElementById('log-route').value.trim();
  const routeInfo = vehicle ? `${routeText} (${vehicle})` : routeText;
  const res = await apiRequest('advanceSaleOrder', {
    orderId, completedStage: 'LogisticsRoute', nextStage: 'DeliveryStart',
    routeInfo, driverId: did, driverName: driver ? driver.name : 'Driver',
    note: `Assigned ${routeInfo} to ${driver ? driver.name : 'Driver'}`, actorName: state.user.name
  });
  if (res.ok) {
    await completeOrderStageTasks(orderId, 'LogisticsRoute');
    const ord = state.saleOrders.find(x => x.id === orderId) || res.order;
    if (ord) {
      ord.stage = 'DeliveryStart';
      ord.driverId = did;
      ord.driverName = driver ? driver.name : 'Driver';
      ord.routeInfo = routeInfo;
      await createSaleOrderStageTask(ord, 'DeliveryStart');
    }
    closeModal();
    await syncFromBackend(false);
    showToast('Route assigned to ' + (driver ? driver.name : 'Driver'), 'success');
  }
}

function viewOrderHistory(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  const hist = JSON.parse(o.stageHistoryJson || '[]');
  openModal('Stage History — ' + o.orderNo, hist.map(h => `
    <div style="padding:8px 0; border-bottom:1px solid var(--border);">
      <div class="flex-between"><strong>${escapeHtml(h.stage)}</strong><span class="muted">${formatTime(h.at)}</span></div>
      <div class="muted">${escapeHtml(h.actor)} — ${escapeHtml(h.note)}</div>
    </div>
  `).join(''));
}

// ==========================================
// 9. DELIVERY & POD (WITH SIGNATURE PAD)
// ==========================================

function getDriverOrderExtras() {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  try {
    return JSON.parse(localStorage.getItem('sc_driver_extras_' + cid) || '{}') || {};
  } catch (e) { return {}; }
}

function saveDriverOrderExtra(orderId, patch) {
  const cid = state.user ? (state.user.companyId || 'default') : 'default';
  const all = getDriverOrderExtras();
  all[orderId] = Object.assign({}, all[orderId] || {}, patch);
  try { localStorage.setItem('sc_driver_extras_' + cid, JSON.stringify(all)); } catch (e) {}
}

function setDriverDeliveryFilter(f) {
  state.deliveryFilter = f;
  renderCurrentPage();
}

function renderDelivery() {
  const isDriver = state.user?.role === 'Delivery';
  const filter = state.deliveryFilter || 'Active';
  const extras = getDriverOrderExtras();

  const orders = (state.saleOrders || []).filter(o => {
    const isDispatched = ['DeliveryStart', 'POD', 'Completed'].includes(o.stage);
    if (!isDispatched) return false;
    if (isDriver) {
      const myId = String(state.user.id || '');
      const myName = String(state.user.name || '').trim().toLowerCase();
      if (o.driverId && String(o.driverId) !== myId && String(o.driverName || '').trim().toLowerCase() !== myName) return false;
    }
    if (filter === 'Active') return o.stage === 'DeliveryStart' || o.stage === 'POD';
    if (filter === 'Delivered') return o.stage === 'Completed';
    return true;
  });

  if (!isDriver) {
    return `
      <div class="pill-tabs">
        ${['Active', 'Delivered', 'All'].map(f => `<button class="pill-tab ${filter === f ? 'active' : ''}" onclick="setDriverDeliveryFilter('${f}')">${f}</button>`).join('')}
      </div>
      <div class="card">
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Order No</th><th>Customer</th><th>Route &amp; Driver</th><th>Items</th><th>Total / Paid</th><th>Stage</th><th>Action</th>
              </tr>
            </thead>
            <tbody>
              ${orders.length === 0 ? '<tr><td colspan="7" class="muted">No delivery orders in this view.</td></tr>' : orders.map(o => {
                let items = [];
                try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
                const ex = extras[o.id] || {};
                const paidTotal = Number(ex.paidAmount || 0);
                const isPaid = paidTotal >= Number(o.totalAmount || 0) && paidTotal > 0;
                const returnsList = Array.isArray(ex.returns) ? ex.returns : [];
                return `
                  <tr>
                    <td>
                      <strong style="cursor:pointer;color:var(--primary);" onclick="openSaleOrderDetailModal('${o.id}')">${escapeHtml(o.orderNo)}</strong>
                      <div class="muted" style="font-size:11.5px;">${formatTime(o.createdAt)}</div>
                    </td>
                    <td>
                      <strong>${escapeHtml(o.customerName)}</strong>
                      <div class="muted" style="font-size:12px;">📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
                    </td>
                    <td>
                      <strong>${escapeHtml(o.driverName || 'Unassigned')}</strong>
                      <div class="muted" style="font-size:12px;">${escapeHtml(o.routeInfo || '-')}</div>
                    </td>
                    <td style="max-width:220px;">
                      <div style="font-size:12.5px;">${items.map(i => `${escapeHtml(i.name)} × ${i.qty}`).join(', ') || '-'}</div>
                      ${returnsList.length > 0 ? `<span class="badge badge-red" style="margin-top:4px;">↩️ ${returnsList.length} Return</span>` : ''}
                    </td>
                    <td>
                      <strong>${formatMoney(o.totalAmount)}</strong>
                      <div>
                        ${isPaid ? `<span class="badge badge-green">Paid ${formatMoney(paidTotal)}</span>` : paidTotal > 0 ? `<span class="badge badge-yellow">Paid ${formatMoney(paidTotal)}</span>` : `<span class="muted" style="font-size:11.5px;">Unpaid</span>`}
                      </div>
                    </td>
                    <td><span class="badge ${o.stage === 'Completed' ? 'badge-green' : o.stage === 'POD' ? 'badge-purple' : 'badge-blue'}">${escapeHtml(o.stage)}</span></td>
                    <td>
                      <div class="flex" style="gap:6px;flex-wrap:wrap;">
                        <button type="button" class="btn btn-secondary btn-sm" onclick="openDriverInvoiceModal('${o.id}')">📄 Invoice</button>
                        ${o.stage !== 'Completed' ? `<button type="button" class="btn btn-secondary btn-sm" onclick="openDriverReturnModal('${o.id}')">↩️ Return</button>` : ''}
                        ${o.stage === 'DeliveryStart'
                          ? `<button type="button" class="btn btn-primary btn-sm" onclick="openDriverDeliveryChecklistModal('${o.id}')">🚚 Start</button>`
                          : o.stage === 'POD'
                            ? `<button type="button" class="btn btn-success btn-sm" onclick="openPodModal('${o.id}')">✍ POD</button>`
                            : `<span class="badge badge-green">✅ Done</span>`}
                      </div>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  }

  return `
    <div style="max-width:560px;margin:0 auto;display:flex;flex-direction:column;gap:12px;">
      <div class="pill-tabs" style="margin-bottom:0;">
        ${['Active', 'Delivered', 'All'].map(f => `<button class="pill-tab ${filter === f ? 'active' : ''}" onclick="setDriverDeliveryFilter('${f}')">${f}</button>`).join('')}
      </div>

      ${orders.length === 0 ? '<div class="card"><p class="muted" style="text-align:center;margin:12px 0;">No delivery orders in this view.</p></div>' : orders.map(o => {
        let items = [];
        try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
        const ex = extras[o.id] || {};
        const paidTotal = Number(ex.paidAmount || 0);
        const isPaid = paidTotal >= Number(o.totalAmount || 0) && paidTotal > 0;
        const returnsList = Array.isArray(ex.returns) ? ex.returns : [];
        return `
          <div class="card" style="margin-bottom:0;border-radius:14px;padding:14px;">
            <div class="flex-between" style="align-items:flex-start;gap:8px;margin-bottom:8px;">
              <div>
                <div class="flex" style="gap:6px;flex-wrap:wrap;align-items:center;">
                  <strong style="font-size:16px;color:#0f172a;">${escapeHtml(o.orderNo)}</strong>
                  <span class="badge ${o.stage === 'Completed' ? 'badge-green' : o.stage === 'POD' ? 'badge-purple' : 'badge-blue'}">${escapeHtml(o.stage)}</span>
                  ${isPaid ? `<span class="badge badge-green">💵 Paid ${formatMoney(paidTotal)}</span>` : paidTotal > 0 ? `<span class="badge badge-yellow">💵 Partial ${formatMoney(paidTotal)}</span>` : ''}
                  ${returnsList.length > 0 ? `<span class="badge badge-red">↩️ ${returnsList.length} Return</span>` : ''}
                </div>
                <div style="font-size:14px;font-weight:700;color:#0f172a;margin-top:4px;">${escapeHtml(o.customerName)}</div>
              </div>
              <strong style="font-size:18px;color:var(--primary);">${formatMoney(o.totalAmount)}</strong>
            </div>

            <div style="display:flex;flex-direction:column;gap:4px;font-size:12.5px;color:#334155;margin-bottom:10px;background:var(--surface-alt);padding:9px 10px;border-radius:10px;border:1px solid var(--border);">
              <div>📞 <a href="tel:${escapeHtml(o.customerPhone)}" style="color:var(--primary);font-weight:600;text-decoration:none;">${escapeHtml(o.customerPhone)}</a></div>
              <div>📍 <a href="https://maps.google.com/?q=${encodeURIComponent(o.customerAddress || '')}" target="_blank" rel="noopener" style="color:#0f172a;text-decoration:none;">${escapeHtml(o.customerAddress)}</a></div>
              ${o.routeInfo ? `<div>🚚 <strong>${escapeHtml(o.routeInfo)}</strong></div>` : ''}
              <div class="muted">📦 ${items.map(i => `${escapeHtml(i.name)} × ${i.qty}`).join(', ')}</div>
            </div>

            <div style="display:grid;grid-template-columns:repeat(${o.stage === 'Completed' ? 2 : 3},1fr);gap:6px;">
              <button type="button" class="btn btn-secondary btn-sm" style="padding:8px 4px;font-size:12px;" onclick="openDriverInvoiceModal('${o.id}')">📄 Invoice</button>
              ${o.stage !== 'Completed' ? `<button type="button" class="btn btn-secondary btn-sm" style="padding:8px 4px;font-size:12px;" onclick="openDriverReturnModal('${o.id}')">↩️ Return</button>` : ''}
              ${o.stage === 'DeliveryStart'
                ? `<button type="button" class="btn btn-primary btn-sm" style="padding:8px 4px;font-size:12px;" onclick="openDriverDeliveryChecklistModal('${o.id}')">🚚 Start</button>`
                : o.stage === 'POD'
                  ? `<button type="button" class="btn btn-success btn-sm" style="padding:8px 4px;font-size:12px;" onclick="openPodModal('${o.id}')">✍ POD</button>`
                  : `<button type="button" class="btn btn-ghost btn-sm" style="padding:8px 4px;font-size:12px;color:#16a34a;" onclick="openDriverInvoiceModal('${o.id}')">✅ Done</button>`}
            </div>
          </div>
        `;
      }).join('')}
    </div>
  `;
}

function renderDriverPaySummary() {
  const isDriver = state.user?.role === 'Delivery';
  const extras = getDriverOrderExtras();
  const orders = (state.saleOrders || []).filter(o => {
    const isDispatched = ['DeliveryStart', 'POD', 'Completed'].includes(o.stage);
    if (!isDispatched) return false;
    if (isDriver) {
      const myId = String(state.user.id || '');
      const myName = String(state.user.name || '').trim().toLowerCase();
      if (o.driverId && String(o.driverId) !== myId && String(o.driverName || '').trim().toLowerCase() !== myName) return false;
    }
    return true;
  });

  let totalInvoice = 0;
  let totalPaid = 0;
  const byMethod = { Cash: 0, 'KHQR / ABA': 0, 'Bank Transfer': 0 };
  orders.forEach(o => {
    totalInvoice += Number(o.totalAmount || 0);
    const ex = extras[o.id] || {};
    const pAmt = Number(ex.paidAmount || 0);
    totalPaid += pAmt;
    if (pAmt > 0) {
      const m = ex.payMethod || 'Cash';
      byMethod[m] = (byMethod[m] || 0) + pAmt;
    }
  });
  const totalBalance = Math.max(0, totalInvoice - totalPaid);

  if (!isDriver) {
    return `
      <div class="pill-tabs">
        ${['Active', 'Delivered', 'All'].map(f => `<button class="pill-tab ${filter === f ? 'active' : ''}" onclick="setDriverDeliveryFilter('${f}')">${f}</button>`).join('')}
      </div>
      <div class="card">
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Order No</th><th>Customer</th><th>Route &amp; Driver</th><th>Items</th><th>Total / Paid</th><th>Stage</th><th>Action</th>
              </tr>
            </thead>
            <tbody>
              ${orders.length === 0 ? '<tr><td colspan="7" class="muted">No delivery orders in this view.</td></tr>' : orders.map(o => {
                let items = [];
                try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
                const ex = extras[o.id] || {};
                const paidTotal = Number(ex.paidAmount || 0);
                const isPaid = paidTotal >= Number(o.totalAmount || 0) && paidTotal > 0;
                const returnsList = Array.isArray(ex.returns) ? ex.returns : [];
                return `
                  <tr>
                    <td>
                      <strong style="cursor:pointer;color:var(--primary);" onclick="openSaleOrderDetailModal('${o.id}')">${escapeHtml(o.orderNo)}</strong>
                      <div class="muted" style="font-size:11.5px;">${formatTime(o.createdAt)}</div>
                    </td>
                    <td>
                      <strong>${escapeHtml(o.customerName)}</strong>
                      <div class="muted" style="font-size:12px;">📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
                    </td>
                    <td>
                      <strong>${escapeHtml(o.driverName || 'Unassigned')}</strong>
                      <div class="muted" style="font-size:12px;">${escapeHtml(o.routeInfo || '-')}</div>
                    </td>
                    <td style="max-width:220px;">
                      <div style="font-size:12.5px;">${items.map(i => `${escapeHtml(i.name)} × ${i.qty}`).join(', ') || '-'}</div>
                      ${returnsList.length > 0 ? `<span class="badge badge-red" style="margin-top:4px;">↩️ ${returnsList.length} Return</span>` : ''}
                    </td>
                    <td>
                      <strong>${formatMoney(o.totalAmount)}</strong>
                      <div>
                        ${isPaid ? `<span class="badge badge-green">Paid ${formatMoney(paidTotal)}</span>` : paidTotal > 0 ? `<span class="badge badge-yellow">Paid ${formatMoney(paidTotal)}</span>` : `<span class="muted" style="font-size:11.5px;">Unpaid</span>`}
                      </div>
                    </td>
                    <td><span class="badge ${o.stage === 'Completed' ? 'badge-green' : o.stage === 'POD' ? 'badge-purple' : 'badge-blue'}">${escapeHtml(o.stage)}</span></td>
                    <td>
                      <div class="flex" style="gap:6px;flex-wrap:wrap;">
                        <button type="button" class="btn btn-secondary btn-sm" onclick="openDriverInvoiceModal('${o.id}')">📄 Invoice</button>
                        ${o.stage !== 'Completed' ? `<button type="button" class="btn btn-secondary btn-sm" onclick="openDriverReturnModal('${o.id}')">↩️ Return</button>` : ''}
                        ${o.stage === 'DeliveryStart'
                          ? `<button type="button" class="btn btn-primary btn-sm" onclick="openDriverDeliveryChecklistModal('${o.id}')">🚚 Start</button>`
                          : o.stage === 'POD'
                            ? `<button type="button" class="btn btn-success btn-sm" onclick="openPodModal('${o.id}')">✍ POD</button>`
                            : `<span class="badge badge-green">✅ Done</span>`}
                      </div>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  }

  return `
    <div style="max-width:560px;margin:0 auto;display:flex;flex-direction:column;gap:12px;">
      <div class="kpi-grid" style="margin-bottom:0;">
        <div class="kpi-card">
          <div class="kpi-label">Total Invoices (${orders.length})</div>
          <div class="kpi-value" style="font-size:20px;">${formatMoney(totalInvoice)}</div>
          <div class="kpi-sub">All assigned orders</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Total Collected</div>
          <div class="kpi-value" style="font-size:20px;color:#16a34a;">${formatMoney(totalPaid)}</div>
          <div class="kpi-sub">Balance: ${formatMoney(totalBalance)}</div>
        </div>
      </div>

      <div class="card" style="margin-bottom:0;padding:12px;">
        <div style="font-size:12.5px;font-weight:700;color:#0f172a;margin-bottom:6px;">💵 Payment Summary by Method</div>
        <div class="flex" style="gap:8px;flex-wrap:wrap;">
          <span class="badge badge-green">Cash: ${formatMoney(byMethod.Cash || 0)}</span>
          <span class="badge badge-blue">KHQR / ABA: ${formatMoney(byMethod['KHQR / ABA'] || 0)}</span>
          <span class="badge badge-purple">Bank: ${formatMoney(byMethod['Bank Transfer'] || 0)}</span>
        </div>
      </div>

      <div class="card" style="margin-bottom:0;padding:12px;">
        <div class="card-header" style="margin-bottom:8px;">
          <div class="card-title">Invoice List (${orders.length})</div>
        </div>
        ${orders.length === 0 ? '<p class="muted">No invoices yet.</p>' : orders.map(o => {
          const ex = extras[o.id] || {};
          const pAmt = Number(ex.paidAmount || 0);
          const bal = Math.max(0, Number(o.totalAmount || 0) - pAmt);
          return `
            <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:10px 0;border-bottom:1px solid var(--border);">
              <div style="min-width:0;">
                <strong style="font-size:14px;color:#0f172a;">${escapeHtml(o.orderNo)} — ${escapeHtml(o.customerName)}</strong>
                <div class="muted" style="font-size:11.5px;">Invoice: <strong>${formatMoney(o.totalAmount)}</strong> • Paid: <strong style="color:#16a34a;">${formatMoney(pAmt)}</strong> • Bal: <strong style="color:${bal > 0 ? '#dc2626' : '#16a34a'};">${formatMoney(bal)}</strong>${ex.payMethod ? ` • <strong>${escapeHtml(ex.payMethod)}</strong>` : ''}</div>
              </div>
              <div class="flex" style="gap:6px;flex-shrink:0;">
                <button type="button" class="btn btn-secondary btn-sm" onclick="openDriverInvoiceModal('${o.id}')">📄</button>
                <button type="button" class="btn btn-primary btn-sm" onclick="openDriverPayModal('${o.id}')">✏️ Edit</button>
              </div>
            </div>
          `;
        }).join('')}
      </div>
    </div>
  `;
}

function openDriverInvoiceModal(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  const ex = getDriverOrderExtras()[o.id] || {};
  const paidAmt = Number(ex.paidAmount || 0);
  const balance = Math.max(0, Number(o.totalAmount || 0) - paidAmt);

  openModal(`Order Invoice — ${o.orderNo}`, `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div style="padding:12px;border-radius:10px;background:var(--surface-alt);border:1px solid var(--border);">
        <div class="flex-between">
          <strong style="font-size:16px;">${escapeHtml(o.orderNo)}</strong>
          <span class="muted" style="font-size:12px;">${formatTime(o.createdAt)}</span>
        </div>
        <div style="margin-top:6px;font-size:13px;">
          <div><strong>Customer:</strong> ${escapeHtml(o.customerName)} (${escapeHtml(o.customerPhone)})</div>
          <div><strong>Address:</strong> ${escapeHtml(o.customerAddress)}</div>
          ${o.routeInfo ? `<div><strong>Vehicle / Route:</strong> ${escapeHtml(o.routeInfo)}</div>` : ''}
        </div>
      </div>

      <table style="width:100%;">
        <thead><tr><th>Item</th><th>Qty</th><th>Price</th><th style="text-align:right;">Total</th></tr></thead>
        <tbody>
          ${items.map(i => `
            <tr>
              <td><strong>${escapeHtml(i.sku ? `[${i.sku}] ` : '')}${escapeHtml(i.name)}</strong></td>
              <td>${i.qty}</td>
              <td>${formatMoney(i.price)}</td>
              <td style="text-align:right;"><strong>${formatMoney(i.qty * i.price)}</strong></td>
            </tr>
          `).join('')}
        </tbody>
      </table>

      <div style="padding:10px 12px;border-radius:10px;background:#f8fafc;border:1px solid var(--border);font-size:13.5px;">
        <div class="flex-between"><span>Order Total</span><strong>${formatMoney(o.totalAmount)}</strong></div>
        <div class="flex-between" style="margin-top:4px;color:#16a34a;"><span>Paid ${ex.payMethod ? `(${escapeHtml(ex.payMethod)})` : ''}</span><strong>${formatMoney(paidAmt)}</strong></div>
        <div class="flex-between" style="margin-top:4px;font-size:15px;border-top:1px solid var(--border);padding-top:6px;"><strong>Balance Due</strong><strong style="color:${balance > 0 ? '#dc2626' : '#16a34a'};">${formatMoney(balance)}</strong></div>
      </div>

      <div class="flex" style="gap:8px;justify-content:flex-end;">
        <button type="button" class="btn btn-secondary" onclick="window.print()">🖨️ Print</button>
        <button type="button" class="btn btn-primary" onclick="closeModal()">Close</button>
      </div>
    </div>
  `);
}

function openDriverReturnModal(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (o.stage === 'Completed') {
    return showToast('Delivered orders are completed and locked — cannot return.', 'error');
  }
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  openModal(`Return Item — ${o.orderNo}`, `
    <form onsubmit="submitDriverReturn(event, '${o.id}')">
      <div class="form-group">
        <label>Select Returned Product</label>
        <select id="drv-ret-prod" required>
          ${items.map(i => `<option value="${escapeHtml(i.productId)}">${escapeHtml(i.name)} (Ordered: ${i.qty})</option>`).join('')}
        </select>
      </div>
      <div class="form-group">
        <label>Return Quantity</label>
        <input type="number" id="drv-ret-qty" min="1" value="1" required />
      </div>
      <div class="form-group">
        <label>Return Reason</label>
        <input type="text" id="drv-ret-reason" placeholder="e.g. Damaged, Wrong item, Customer rejected" required />
      </div>
      <button type="submit" class="btn btn-primary btn-full">↩️ Confirm Return to Stock</button>
    </form>
  `);
}

async function submitDriverReturn(e, orderId) {
  e.preventDefault();
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (o.stage === 'Completed') {
    return showToast('Delivered orders are completed and locked — cannot return.', 'error');
  }
  const pid = document.getElementById('drv-ret-prod').value;
  const qty = Number(document.getElementById('drv-ret-qty').value || 1);
  const reason = document.getElementById('drv-ret-reason').value.trim();
  const res = await apiRequest('recordStockMovement', {
    companyId: state.user.companyId,
    productId: pid,
    type: 'IN',
    qty,
    reason: `Driver Return (${o.orderNo}): ${reason}`,
    actorName: state.user.name
  });
  if (res && res.ok) {
    const idx = state.products.findIndex(p => p.id === res.product.id);
    if (idx >= 0) state.products[idx] = res.product;
    state.stockMovements.push(res.movement);
  }
  const all = getDriverOrderExtras();
  const cur = all[orderId] || {};
  const list = Array.isArray(cur.returns) ? cur.returns : [];
  list.push({ productId: pid, qty, reason, at: new Date().toISOString(), by: state.user.name });
  saveDriverOrderExtra(orderId, { returns: list });
  closeModal();
  renderCurrentPage();
  showToast('Return recorded & stock updated!', 'success');
}

function openDriverDeliveryChecklistModal(orderId, mode = 'start') {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  window._driverLoadChecks = window._driverLoadChecks || {};
  if (!window._driverLoadChecks[orderId]) window._driverLoadChecks[orderId] = {};
  const chk = window._driverLoadChecks[orderId];

  const rowsHtml = items.length === 0
    ? '<tr><td colspan="3" class="muted">No items in this order.</td></tr>'
    : items.map((it, idx) => {
        const isChecked = Boolean(chk[String(idx)]);
        return `
          <tr>
            <td>
              <strong>${escapeHtml(it.sku ? `[${it.sku}] ` : '')}${escapeHtml(it.name)}</strong>
              <div class="muted" style="font-size:11.5px;">${formatMoney(it.price)}</div>
            </td>
            <td><strong>× ${it.qty}</strong></td>
            <td style="text-align:right;">
              <button type="button" class="btn btn-sm ${isChecked ? 'btn-success' : 'btn-secondary'}" onclick="toggleDriverDeliveryItemCheck('${o.id}', ${idx}, '${mode}')">
                ${isChecked ? '✅ Checked' : '☐ Check'}
              </button>
            </td>
          </tr>
        `;
      }).join('');

  const checkedCount = items.filter((_, idx) => Boolean(chk[String(idx)])).length;

  openModal(`Delivery Item Check — ${o.orderNo}`, `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div style="padding:10px 12px;border-radius:10px;background:var(--surface-alt);border:1px solid var(--border);font-size:12.5px;">
        <div class="flex-between">
          <strong style="font-size:14px;color:#0f172a;">${escapeHtml(o.customerName)}</strong>
          <strong style="color:var(--primary);">${formatMoney(o.totalAmount)}</strong>
        </div>
        <div class="muted" style="margin-top:3px;">📞 ${escapeHtml(o.customerPhone)} • 📍 ${escapeHtml(o.customerAddress)}</div>
        ${o.routeInfo ? `<div style="margin-top:3px;">🚚 <strong>${escapeHtml(o.routeInfo)}</strong></div>` : ''}
      </div>

      <div class="flex-between">
        <strong style="font-size:13px;">Items to Deliver (${checkedCount} / ${items.length} checked)</strong>
        <button type="button" class="link-btn" onclick="checkAllDriverDeliveryItems('${o.id}', ${items.length}, '${mode}')">✓ Check All</button>
      </div>

      <div style="border:1px solid var(--border);border-radius:10px;overflow:hidden;">
        <table style="width:100%;">
          <thead>
            <tr><th>Item</th><th>Qty</th><th style="text-align:right;">Checked</th></tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>

      <button type="button" class="btn btn-primary btn-full" onclick="confirmDriverDeliveryStart('${o.id}', ${items.length}, '${mode}')">
        ${mode === 'pod' ? '✓ All Items Checked → Open POD' : '🚚 Confirm Start Delivery → POD'}
      </button>
    </div>
  `);
}

function toggleDriverDeliveryItemCheck(orderId, idx, mode = 'start') {
  window._driverLoadChecks = window._driverLoadChecks || {};
  if (!window._driverLoadChecks[orderId]) window._driverLoadChecks[orderId] = {};
  const k = String(idx);
  window._driverLoadChecks[orderId][k] = !window._driverLoadChecks[orderId][k];
  openDriverDeliveryChecklistModal(orderId, mode);
}

function checkAllDriverDeliveryItems(orderId, count, mode = 'start') {
  window._driverLoadChecks = window._driverLoadChecks || {};
  window._driverLoadChecks[orderId] = {};
  for (let i = 0; i < count; i++) {
    window._driverLoadChecks[orderId][String(i)] = true;
  }
  openDriverDeliveryChecklistModal(orderId, mode);
}

async function confirmDriverDeliveryStart(orderId, count, mode = 'start') {
  const chk = (window._driverLoadChecks && window._driverLoadChecks[orderId]) || {};
  for (let i = 0; i < count; i++) {
    if (!chk[String(i)]) {
      return showToast('Please check all items before continuing.', 'error');
    }
  }
  if (mode === 'pod') {
    openPodModal(orderId, true);
    return;
  }
  closeModal();
  await advanceOrderSimple(orderId, 'DeliveryStart', 'POD', 'Driver checked all items & started delivery');
}

function openDriverPayModal(orderId) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  const ex = getDriverOrderExtras()[o.id] || {};
  const currentPaid = Number(ex.paidAmount || 0);
  const remaining = Math.max(0, Number(o.totalAmount || 0) - currentPaid);
  openModal(`Edit Payment Method — ${o.orderNo}`, `
    <form onsubmit="submitDriverPay(event, '${o.id}')">
      <div class="form-group">
        <label>Order Total: <strong>${formatMoney(o.totalAmount)}</strong> • Balance: <strong>${formatMoney(remaining)}</strong></label>
        <input type="number" step="0.01" min="0" id="drv-pay-amt" value="${(currentPaid > 0 ? currentPaid : remaining).toFixed(2)}" required />
      </div>
      <div class="form-group">
        <label>Payment Method</label>
        <select id="drv-pay-method" required>
          <option value="Cash" ${ex.payMethod === 'Cash' ? 'selected' : ''}>Cash</option>
          <option value="KHQR / ABA" ${ex.payMethod === 'KHQR / ABA' ? 'selected' : ''}>KHQR / ABA</option>
          <option value="Bank Transfer" ${ex.payMethod === 'Bank Transfer' ? 'selected' : ''}>Bank Transfer</option>
          <option value="Credit / Terms" ${ex.payMethod === 'Credit / Terms' ? 'selected' : ''}>Credit / Terms</option>
        </select>
      </div>
      <div class="form-group">
        <label>Reference / Note (optional)</label>
        <input type="text" id="drv-pay-note" value="${escapeHtml(ex.payNote || '')}" placeholder="Receipt # or note..." />
      </div>
      <button type="submit" class="btn btn-primary btn-full">💾 Save Payment</button>
    </form>
  `);
}

function submitDriverPay(e, orderId) {
  e.preventDefault();
  const amt = Number(document.getElementById('drv-pay-amt').value || 0);
  const method = document.getElementById('drv-pay-method').value;
  const note = document.getElementById('drv-pay-note').value.trim();
  saveDriverOrderExtra(orderId, { paidAmount: amt, payMethod: method, payNote: note, paidAt: new Date().toISOString() });
  closeModal();
  renderCurrentPage();
  showToast(`Payment updated: ${formatMoney(amt)} (${method})!`, 'success');
}

function handlePodPhotoSelect(e) {
  const files = Array.from(e.target.files || []);
  if (!files.length) return;
  if (!window._podPendingPhotos) window._podPendingPhotos = [];
  files.forEach(file => {
    const reader = new FileReader();
    reader.onload = async () => {
      let dataUrl = reader.result;
      if (String(file.type || '').startsWith('image/')) {
        try { dataUrl = await compressImageDataUrl(dataUrl); } catch (err) {}
      }
      window._podPendingPhotos.push({
        name: file.name || ('pod_' + Date.now() + '.jpg'),
        mimeType: file.type || 'image/jpeg',
        dataUrl
      });
      renderPodPhotoPreview();
    };
    reader.readAsDataURL(file);
  });
  e.target.value = '';
}

function removePodPhoto(idx) {
  if (!window._podPendingPhotos) return;
  window._podPendingPhotos.splice(idx, 1);
  renderPodPhotoPreview();
}

function renderPodPhotoPreview() {
  const box = document.getElementById('pod-photo-preview');
  if (!box) return;
  const list = window._podPendingPhotos || [];
  if (!list.length) { box.innerHTML = ''; return; }
  box.innerHTML = list.map((f, idx) => `
    <div style="position:relative;width:68px;height:68px;border-radius:8px;overflow:hidden;border:1px solid var(--border);background:#f8fafc;">
      <img src="${escapeHtml(f.dataUrl)}" onclick="openMediaFullModal('image','${escapeHtml(f.dataUrl)}')" style="width:100%;height:100%;object-fit:cover;cursor:pointer;" title="${escapeHtml(f.name)}" />
      <button type="button" onclick="removePodPhoto(${idx})" style="position:absolute;top:2px;right:2px;width:18px;height:18px;border-radius:50%;border:none;background:rgba(15,23,42,0.75);color:#fff;font-size:11px;line-height:18px;text-align:center;cursor:pointer;padding:0;">×</button>
    </div>
  `).join('');
}

function openPodModal(orderId, skipChecklist = false) {
  const o = state.saleOrders.find(x => x.id === orderId);
  if (!o) return;
  if (!skipChecklist) {
    let items = [];
    try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
    const chk = (window._driverLoadChecks && window._driverLoadChecks[orderId]) || {};
    const allChecked = items.length === 0 || items.every((_, idx) => Boolean(chk[String(idx)]));
    if (!allChecked) {
      openDriverDeliveryChecklistModal(orderId, 'pod');
      return;
    }
  }
  window._podPendingPhotos = [];
  const ex = getDriverOrderExtras()[o.id] || {};
  const remaining = Math.max(0, Number(o.totalAmount || 0) - Number(ex.paidAmount || 0));
  openModal('Proof of Delivery (POD) — ' + o.orderNo, `
    <form onsubmit="submitPod(event, '${orderId}')">
      <div class="form-group"><label>Recipient Name</label><input type="text" id="pod-recipient" value="${escapeHtml(o.customerName || '')}" placeholder="Name of person receiving goods" required /></div>

      <div style="padding:10px 12px;border-radius:10px;background:var(--surface-alt);border:1px solid var(--border);margin-bottom:12px;">
        <div class="flex-between" style="margin-bottom:8px;">
          <strong style="font-size:13px;color:#0f172a;">💵 Payment Collection</strong>
          <span style="font-size:12.5px;font-weight:700;color:var(--primary);">Total: ${formatMoney(o.totalAmount)} • Due: ${formatMoney(remaining)}</span>
        </div>
        <div class="form-row">
          <div class="form-group" style="margin-bottom:8px;">
            <label>Pay Amount</label>
            <input type="number" step="0.01" min="0" id="pod-pay-amt" value="${remaining.toFixed(2)}" required />
          </div>
          <div class="form-group" style="margin-bottom:8px;">
            <label>Payment Method <span style="color:#dc2626;">*</span></label>
            <select id="pod-pay-method" required>
              <option value="">-- Select Method --</option>
              <option value="Cash" ${ex.payMethod === 'Cash' ? 'selected' : ''}>Cash</option>
              <option value="KHQR / ABA" ${ex.payMethod === 'KHQR / ABA' ? 'selected' : ''}>KHQR / ABA</option>
              <option value="Bank Transfer" ${ex.payMethod === 'Bank Transfer' ? 'selected' : ''}>Bank Transfer</option>
              <option value="Credit / Terms" ${ex.payMethod === 'Credit / Terms' ? 'selected' : ''}>Credit / Terms</option>
            </select>
          </div>
        </div>
        <div class="form-group" style="margin-bottom:0;">
          <label>Payment Note / Ref (Optional)</label>
          <input type="text" id="pod-pay-note" value="${escapeHtml(ex.payNote || '')}" placeholder="Receipt # or payment note..." />
        </div>
      </div>

      <div class="form-group">
        <label>POD Photo (Camera / Upload Image)</label>
        <input type="file" id="pod-camera-input" accept="image/*" capture="environment" style="display:none;" onchange="handlePodPhotoSelect(event)" />
        <input type="file" id="pod-upload-input" accept="image/*" multiple style="display:none;" onchange="handlePodPhotoSelect(event)" />
        <div class="flex" style="gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('pod-camera-input').click()">📷 Camera</button>
          <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('pod-upload-input').click()">🖼️ Upload Image</button>
        </div>
        <div id="pod-photo-preview" style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px;"></div>
      </div>

      <div class="form-group"><label>Delivery Notes / Condition</label><textarea id="pod-notes" rows="2" placeholder="All items received in good condition"></textarea></div>
      <div class="form-group">
        <div class="flex-between mb-1"><label style="margin:0;">Customer Signature</label><button type="button" class="link-btn" onclick="clearSigPad()">Clear</button></div>
        <canvas id="sig-canvas" class="sig-pad" width="460" height="130"></canvas>
      </div>
      <button type="submit" id="pod-submit-btn" class="btn btn-success btn-full">Confirm Delivery &amp; Save POD</button>
    </form>
  `);
  initSigPad();
}

function initSigPad() {
  const canvas = document.getElementById('sig-canvas');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  ctx.lineWidth = 2; ctx.lineCap = 'round'; ctx.strokeStyle = '#0f172a';
  let drawing = false;
  const pos = (e) => {
    const r = canvas.getBoundingClientRect();
    const clientX = e.touches ? e.touches[0].clientX : e.clientX;
    const clientY = e.touches ? e.touches[0].clientY : e.clientY;
    return { x: (clientX - r.left) * (canvas.width / r.width), y: (clientY - r.top) * (canvas.height / r.height) };
  };
  const start = (e) => { drawing = true; const p = pos(e); ctx.beginPath(); ctx.moveTo(p.x, p.y); };
  const move = (e) => { if (!drawing) return; e.preventDefault(); const p = pos(e); ctx.lineTo(p.x, p.y); ctx.stroke(); };
  const end = () => { drawing = false; };
  canvas.addEventListener('mousedown', start); canvas.addEventListener('mousemove', move); window.addEventListener('mouseup', end);
  canvas.addEventListener('touchstart', start); canvas.addEventListener('touchmove', move); canvas.addEventListener('touchend', end);
}

function clearSigPad() {
  const canvas = document.getElementById('sig-canvas');
  if (canvas) canvas.getContext('2d').clearRect(0, 0, canvas.width, canvas.height);
}

async function submitPod(e, orderId) {
  e.preventDefault();
  const payMethod = document.getElementById('pod-pay-method')?.value || '';
  if (!payMethod) {
    return showToast('Please select a Payment Method.', 'error');
  }
  const subBtn = document.getElementById('pod-submit-btn');
  if (subBtn) { subBtn.disabled = true; subBtn.textContent = 'Saving POD...'; }

  const payAmt = Number(document.getElementById('pod-pay-amt')?.value || 0);
  const payNote = (document.getElementById('pod-pay-note')?.value || '').trim();
  const ex = getDriverOrderExtras()[orderId] || {};
  const newPaid = Number(ex.paidAmount || 0) + payAmt;

  const pendingPhotos = window._podPendingPhotos || [];
  const uploadedPhotos = [];
  const isAppsScriptHost = typeof google !== 'undefined' && google.script && google.script.run;
  for (const f of pendingPhotos) {
    if (state.sheetUrl || isAppsScriptHost) {
      try {
        const up = await apiRequest('uploadChatMedia', {
          base64Data: String(f.dataUrl || '').replace(/^data:.*?;base64,/, ''),
          mimeType: f.mimeType,
          fileName: f.name,
          folderId: state.driveFolderId || ''
        });
        if (up && up.ok) {
          uploadedPhotos.push(up.imageUrl || up.downloadUrl);
          continue;
        }
      } catch (err) {}
    }
    uploadedPhotos.push(f.dataUrl);
  }

  saveDriverOrderExtra(orderId, {
    paidAmount: newPaid,
    payMethod,
    payNote,
    paidAt: new Date().toISOString(),
    podPhotos: uploadedPhotos
  });

  const canvas = document.getElementById('sig-canvas');
  const pod = {
    recipient: document.getElementById('pod-recipient').value,
    notes: document.getElementById('pod-notes').value,
    payAmount: payAmt,
    payMethod,
    payNote,
    photos: uploadedPhotos,
    signature: canvas ? canvas.toDataURL('image/png') : ''
  };
  const res = await apiRequest('advanceSaleOrder', {
    orderId, completedStage: 'POD', nextStage: 'Completed',
    pod, note: `POD signed by ${pod.recipient} • Paid ${formatMoney(payAmt)} (${payMethod})`, actorName: state.user.name
  });
  if (subBtn) { subBtn.disabled = false; subBtn.textContent = 'Confirm Delivery & Save POD'; }
  if (res.ok) {
    window._podPendingPhotos = [];
    await completeOrderStageTasks(orderId, 'POD');
    closeModal();
    await syncFromBackend(false);
    showToast('POD & Payment saved — Order Delivered!', 'success');
  }
}

// ==========================================
// 2. COMPANY & INVITES
// ==========================================

function renderCompany() {
  if (state.user.role !== 'Admin') {
    return '<div class="card"><p class="muted">Only Admin can access Company &amp; Invites.</p></div>';
  }
  const comp = state.company;
  const pendingInvites = state.invites.filter(i => i.status === 'Pending').length;
  return `
    <div class="card">
      <div class="card-header">
        <div class="flex">
          <div class="brand-logo sm">🏢</div>
          <div>
            <div class="card-title">${escapeHtml(comp ? comp.name : 'No Company Connected')}</div>
            <div class="muted">Company Information</div>
          </div>
        </div>
        <span class="badge ${comp ? 'badge-green' : 'badge-yellow'}">${comp ? 'Active Workspace' : 'Not Linked'}</span>
      </div>
      <div class="kpi-grid" style="margin-bottom:0;">
        <div class="kpi-card" style="background:var(--surface-alt);">
          <div class="kpi-label">Company Name</div>
          <div style="font-weight:700;font-size:15px;margin-top:4px;">${escapeHtml(comp ? comp.name : '-')}</div>
          <div class="kpi-sub">ID: <code>${escapeHtml(comp ? comp.id : (state.user.companyId || '-'))}</code></div>
        </div>
        <div class="kpi-card" style="background:var(--surface-alt);">
          <div class="kpi-label">Owner Gmail</div>
          <div style="font-weight:700;font-size:14px;margin-top:4px;">${escapeHtml(comp ? comp.ownerEmail : '-')}</div>
          <div class="kpi-sub">Created: ${escapeHtml(comp ? formatTime(comp.createdAt) : '-')}</div>
        </div>
        <div class="kpi-card" style="background:var(--surface-alt);">
          <div class="kpi-label">Team &amp; Invites</div>
          <div style="font-weight:700;font-size:15px;margin-top:4px;">${state.users.length} Members</div>
          <div class="kpi-sub">${pendingInvites} pending invite(s)</div>
        </div>
        <div class="kpi-card" style="background:var(--surface-alt);">
          <div class="kpi-label">Your Access</div>
          <div style="font-weight:700;font-size:15px;margin-top:4px;">${escapeHtml(state.user.role)}</div>
          <div class="kpi-sub">Dept: ${escapeHtml(state.user.department)}</div>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-header">
        <div class="card-title">Team Members (${state.users.length})</div>
        <div class="flex">
          ${state.user.role === 'Admin' ? `<button class="btn btn-secondary btn-sm" onclick="openGenerateCodeModal()">🔑 Generate Code Invite</button>` : ''}
          <button class="btn btn-primary btn-sm" onclick="openInviteModal()">+ Invite via Gmail</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Name</th><th>Gmail</th><th>Role</th><th>Department</th></tr></thead>
          <tbody>
            ${state.users.map(u => `
              <tr>
                <td><strong>${escapeHtml(u.name)}</strong></td>
                <td>${escapeHtml(u.email)}</td>
                <td><span class="badge badge-blue">${escapeHtml(u.role)}</span></td>
                <td>${escapeHtml(u.department)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function openGenerateCodeModal() {
  if (state.user.role !== 'Admin') {
    return showToast('Only Admin can generate invite codes.', 'error');
  }
  openModal('Generate One-Time Invite Code', `
    <form id="gen-code-form" onsubmit="submitGenerateCode(event)">
      <p class="muted mb-2">Each generated code can only be used <strong>once</strong> (1 user = 1 code) and expires after the selected time limit.</p>
      <div class="form-row">
        <div class="form-group">
          <label>Department</label>
          <select id="gen-code-dept">${getDepartmentsList().map(d => `<option>${d}</option>`).join('')}</select>
        </div>
        <div class="form-group">
          <label>Time Limit to Join</label>
          <select id="gen-code-limit">
            <option value="15">15 Minutes</option>
            <option value="30">30 Minutes</option>
            <option value="60" selected>1 Hour</option>
            <option value="1440">24 Hours</option>
            <option value="10080">7 Days</option>
          </select>
        </div>
      </div>
      <button type="submit" class="btn btn-primary btn-full">🔑 Generate Invite Code</button>
    </form>
    <div id="gen-code-result" class="hidden mt-2" style="background:var(--primary-soft);border:1px solid var(--primary);padding:14px;border-radius:10px;text-align:center;">
      <div class="muted">One-Time Invite Code</div>
      <div id="gen-code-value" style="font-size:22px;font-weight:800;letter-spacing:2px;margin:6px 0;color:var(--primary);"></div>
      <div id="gen-code-expiry" class="muted mb-2"></div>
      <button type="button" class="btn btn-primary btn-sm" onclick="copyGeneratedCode()">📋 Copy Code</button>
    </div>
  `);
}

async function submitGenerateCode(e) {
  e.preventDefault();
  const res = await apiRequest('createInvite', {
    codeOnly: true,
    companyId: state.user.companyId,
    companyName: state.company ? state.company.name : 'Company',
    department: document.getElementById('gen-code-dept').value,
    expiresMinutes: Number(document.getElementById('gen-code-limit').value),
    invitedBy: state.user.name
  });
  if (!res.ok) {
    if (res.error && res.error.includes('@gmail.com')) {
      return showToast('Please update & re-deploy Code.gs in Apps Script (Settings → Google Sheet Sync → Copy Code.gs) to enable code-only invites.', 'error');
    }
    return showToast(res.error, 'error');
  }
  state.invites.push(res.invite);
  document.getElementById('gen-code-value').textContent = res.invite.token;
  document.getElementById('gen-code-expiry').textContent = 'Expires: ' + formatTime(res.invite.expiresAt) + ' • Single-use only';
  document.getElementById('gen-code-result').classList.remove('hidden');
  showToast('One-time invite code generated!', 'success');
}

async function copyGeneratedCode() {
  const code = document.getElementById('gen-code-value').textContent;
  try {
    await navigator.clipboard.writeText(code);
    showToast('Invite code copied: ' + code, 'success');
  } catch (e) {
    showToast('Code: ' + code, 'info');
  }
}

function openCreateRoleAccountsModal() {
  openModal('Create 4 Role Accounts (Same Password)', `
    <form onsubmit="submitCreateRoleAccounts(event)">
      <div class="form-group">
        <label>Shared Password (for all 4 accounts)</label>
        <input type="text" id="bulk-role-pass" value="123456" minlength="6" required />
      </div>
      <div class="form-row">
        <div class="form-group"><label>1. Accountant Gmail</label><input type="email" id="role-acc-email" value="accountant@gmail.com" required /></div>
        <div class="form-group"><label>2. Warehouse Gmail</label><input type="email" id="role-wh-email" value="warehouse@gmail.com" required /></div>
      </div>
      <div class="form-row">
        <div class="form-group"><label>3. Logistics Gmail</label><input type="email" id="role-log-email" value="logistics@gmail.com" required /></div>
        <div class="form-group"><label>4. Driver Gmail</label><input type="email" id="role-drv-email" value="driver@gmail.com" required /></div>
      </div>
      <button type="submit" id="bulk-role-btn" class="btn btn-primary btn-full">⚡ Create Accountant, Warehouse, Logistics &amp; Driver</button>
    </form>
  `);
}

async function submitCreateRoleAccounts(e) {
  e.preventDefault();
  const btn = document.getElementById('bulk-role-btn');
  if (btn) { btn.disabled = true; btn.textContent = 'Creating accounts...'; }
  const password = document.getElementById('bulk-role-pass').value;
  const defs = [
    { name: 'Accountant', email: document.getElementById('role-acc-email').value.trim(), role: 'Accountant', department: 'Finance' },
    { name: 'Warehouse', email: document.getElementById('role-wh-email').value.trim(), role: 'Warehouse', department: 'Warehouse' },
    { name: 'Logistics', email: document.getElementById('role-log-email').value.trim(), role: 'Logistics', department: 'Logistics' },
    { name: 'Driver', email: document.getElementById('role-drv-email').value.trim(), role: 'Delivery', department: 'Delivery' }
  ];
  let created = 0;
  for (const d of defs) {
    const res = await apiRequest('createStaffAccount', {
      companyId: state.user.companyId,
      actorRole: state.user.role,
      name: d.name,
      email: d.email,
      password,
      role: d.role,
      department: d.department
    });
    if (res && res.ok && res.user) {
      if (!state.users.some(u => u.id === res.user.id || (u.email || '').toLowerCase() === (res.user.email || '').toLowerCase())) {
        state.users.push(res.user);
      }
      if (!res.alreadyExists) created++;
    }
  }
  if (btn) { btn.disabled = false; btn.textContent = '⚡ Create Accountant, Warehouse, Logistics & Driver'; }
  saveLocalCache();
  closeModal();
  renderCurrentPage();
  showToast(`Done! ${created} new account(s) created (password: ${password}).`, 'success');
}

function openInviteModal() {
  openModal('Invite Teammate to Company', `
    <form onsubmit="submitInvite(event)">
      <div class="form-group"><label>Teammate Gmail (@gmail.com)</label><input type="email" id="inv-email" placeholder="colleague@gmail.com" required /></div>
      <div class="form-row">
        <div class="form-group"><label>Role</label><select id="inv-role">${getRolesList().map(r => `<option>${r}</option>`).join('')}</select></div>
        <div class="form-group"><label>Department</label><select id="inv-dept">${getDepartmentsList().map(d => `<option>${d}</option>`).join('')}</select></div>
      </div>
      <button type="submit" class="btn btn-primary btn-full">Generate Invite &amp; Send Gmail</button>
    </form>
  `);
}

async function submitInvite(e) {
  e.preventDefault();
  const res = await apiRequest('createInvite', {
    companyId: state.user.companyId,
    companyName: state.company ? state.company.name : 'Company',
    email: document.getElementById('inv-email').value,
    role: document.getElementById('inv-role').value,
    department: document.getElementById('inv-dept').value,
    invitedBy: state.user.name
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.invites.push(res.invite);
  closeModal();
  renderCurrentPage();
  showToast('Invite created! Code: ' + res.invite.token, 'success');
}

function openJoinCompanyModal() {
  openModal('Join Another Company', `
    <form onsubmit="submitJoinCompany(event)">
      <div class="form-group"><label>Invite Code</label><input type="text" id="join-token" placeholder="INV-XXXXXX" required /></div>
      <button type="submit" class="btn btn-primary btn-full">Join Company</button>
    </form>
  `);
}

async function submitJoinCompany(e) {
  e.preventDefault();
  const res = await apiRequest('acceptInvite', {
    userId: state.user.id,
    token: document.getElementById('join-token').value
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.user = res.user;
  localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
  closeModal();
  await enterApp();
  showToast('Joined company!', 'success');
}

// ==========================================
// SETTINGS & VIEW USERS
// ==========================================

function setSettingsTab(tab) {
  state.settingsTab = tab;
  renderCurrentPage();
  if (tab === 'permissions') refreshSettingsPermissions();
}

function renderSettings() {
  const isAdmin = state.user.role === 'Admin';
  let activeTab = state.settingsTab || (isAdmin ? 'users' : 'profile');
  if (!isAdmin && activeTab !== 'profile' && activeTab !== 'permissions' && activeTab !== 'about') activeTab = 'profile';
  const q = (state.userSearch || '').toLowerCase();
  const filteredUsers = state.users.filter(u =>
    !q ||
    (u.name || '').toLowerCase().includes(q) ||
    (u.email || '').toLowerCase().includes(q) ||
    (u.role || '').toLowerCase().includes(q) ||
    (u.department || '').toLowerCase().includes(q)
  );

  let contentHtml = '';
  if (activeTab === 'users' && isAdmin) {
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">View Users (${filteredUsers.length} / ${state.users.length})</div>
            <div class="muted">View company users, roles, departments, and account status</div>
          </div>
          <div class="flex">
            <input type="text" id="user-search-input" value="${escapeHtml(state.userSearch || '')}"
              oninput="filterUsersList(this.value)" placeholder="Search name, Gmail, role..."
              style="padding:7px 11px; border:1px solid var(--border); border-radius:8px; font-size:13px; width:230px;" />
            <button class="btn btn-secondary btn-sm" onclick="openCreateRoleAccountsModal()">⚡ Create Role Accounts</button>
            <button class="btn btn-primary btn-sm" onclick="openInviteModal()">+ Invite User</button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>User</th>
                <th>Gmail</th>
                <th>Role</th>
                <th>Department</th>
                <th>Status</th>
                <th>Joined</th>
                <th>Action</th>
              </tr>
            </thead>
            <tbody>
              ${filteredUsers.length === 0 ? '<tr><td colspan="7" class="muted">No matching users found.</td></tr>' : filteredUsers.map(u => `
                <tr>
                  <td>
                    <div class="flex">
                      <div class="avatar" style="width:30px;height:30px;font-size:12px;">${escapeHtml((u.name || 'U')[0].toUpperCase())}</div>
                      <div>
                        <strong>${escapeHtml(u.name)}</strong>
                        ${u.id === state.user.id ? '<span class="badge badge-blue" style="margin-left:4px;">You</span>' : ''}
                        <div class="muted"><code>${escapeHtml(getStaffId(u))}</code></div>
                      </div>
                    </div>
                  </td>
                  <td>${escapeHtml(u.email)}</td>
                  <td><span class="badge badge-purple">${escapeHtml(u.role)}</span></td>
                  <td>${escapeHtml(u.department)}</td>
                  <td><span class="badge ${u.status === 'Inactive' ? 'badge-red' : 'badge-green'}">${escapeHtml(u.status || 'Active')}</span></td>
                  <td class="muted">${formatTime(u.createdAt)}</td>
                  <td>
                    <div class="flex">
                      <button class="btn btn-secondary btn-sm" onclick="openViewUserModal('${u.id}')">View</button>
                      ${state.user.role === 'Admin' ? `<button class="btn btn-ghost btn-sm" onclick="openEditUserModal('${u.id}')">Edit</button>` : ''}
                    </div>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (activeTab === 'profile') {
    contentHtml = `
      <div class="card">
        <div class="card-header"><div class="card-title">My Profile &amp; Menu Layout</div></div>
        <div style="display:flex;align-items:center;gap:12px;margin-bottom:14px;flex-wrap:wrap;">
          <span ${state.user.avatarUrl ? `style="cursor:pointer;" onclick="openMediaFullModal('image','${state.user.avatarUrl}')" title="Click to view full photo"` : ''}>${renderAvatar(state.user, 56, 20)}</span>
          <div style="flex:1;">
            <strong style="font-size:16px;">${escapeHtml(state.user.name)}</strong>
            <div class="muted">${escapeHtml(state.user.email)}</div>
          </div>
          <div>
            <button type="button" class="btn btn-secondary btn-sm" onclick="openAvatarCropModal()">
              <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>
              <span>Upload Photo</span>
            </button>
          </div>
        </div>
        <div class="muted">Staff ID: <code style="color:var(--primary);font-weight:700;">${escapeHtml(getStaffId(state.user))}</code></div>
        <div class="muted mt-1">Company: <strong style="color:var(--text);">${escapeHtml(state.company ? state.company.name : '-')}</strong></div>
        <div class="muted mt-1">Role: <strong style="color:var(--text);">${escapeHtml(state.user.role)}</strong> • Department: <strong style="color:var(--text);">${escapeHtml(state.user.department)}</strong></div>
        <div class="muted mt-1">Date Joined: <strong style="color:var(--text);">${escapeHtml(formatTime(state.user.joinedAt || state.user.createdAt))}</strong></div>
        <div class="muted mt-1">Device Using: <strong style="color:var(--text);">${escapeHtml(state.user.activeDevice || getDeviceInfo())}</strong> <span class="badge badge-green" style="margin-left:4px;">1-Device Active</span></div>
        <div style="margin-top:16px;padding-top:14px;border-top:1px solid var(--border);">
          <div class="muted mb-1" style="font-weight:600;">Menu Dock Position</div>
          <div class="flex">
            <button type="button" class="btn ${(localStorage.getItem('sc_sidebar_side') || 'left') === 'left' ? 'btn-primary' : 'btn-secondary'} btn-sm" onclick="setSidebarSide('left')">◧ Dock Left</button>
            <button type="button" class="btn ${localStorage.getItem('sc_sidebar_side') === 'right' ? 'btn-primary' : 'btn-secondary'} btn-sm" onclick="setSidebarSide('right')">◨ Dock Right</button>
          </div>
        </div>
      </div>
    `;
  } else if (activeTab === 'permissions') {
    const saved = getSavedPermissions();
    const ps = state.permStatus || {};
    const micState = ps.mic || (saved.mic ? 'granted' : 'prompt');
    const geoState = ps.geo || (saved.geo ? 'granted' : 'prompt');
    const micOk = micState === 'granted';
    const geoOk = geoState === 'granted';
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">App Permissions</div>
            <div class="muted">View or enable Microphone &amp; Location GPS permissions</div>
          </div>
          <button type="button" class="btn btn-secondary btn-sm" onclick="refreshSettingsPermissions()">↻ Refresh Status</button>
        </div>

        <div class="card" style="background:var(--surface-alt);margin-bottom:10px;padding:12px;">
          <div class="flex-between">
            <div>
              <strong>🎤 Microphone (Voice Chat)</strong>
              <div class="muted">${micOk ? 'Ready to record voice' : micState === 'denied' ? 'Blocked in browser settings' : 'Permission needed'}</div>
            </div>
            ${micOk
              ? '<span class="badge badge-green">✓ Enabled</span>'
              : `<button type="button" class="btn btn-primary btn-sm" onclick="requestMicPermission(true)">Enable</button>`}
          </div>
        </div>

        <div class="card" style="background:var(--surface-alt);margin-bottom:14px;padding:12px;">
          <div class="flex-between">
            <div>
              <strong>📍 Location (GPS Attendance)</strong>
              <div class="muted">${geoOk ? 'Ready for Check-In/Out' : geoState === 'denied' ? 'Blocked in browser settings' : 'Permission needed'}</div>
            </div>
            ${geoOk
              ? '<span class="badge badge-green">✓ Enabled</span>'
              : `<button type="button" class="btn btn-primary btn-sm" onclick="requestGpsPermission(true)">Enable</button>`}
          </div>
        </div>

        ${(!micOk || !geoOk)
          ? `<button type="button" class="btn btn-success btn-sm" onclick="requestAllPermissions(true)">Enable All Automatically</button>`
          : `<span class="badge badge-green">✓ All permissions enabled — popup will not ask again</span>`}
      </div>
    `;
  } else if (activeTab === 'roles_depts' && isAdmin) {
    const rolesList = getRolesList();
    const deptsList = getDepartmentsList();
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">Roles (${rolesList.length})</div>
            <div class="muted">Add or edit user roles available when inviting or editing users</div>
          </div>
        </div>
        <form onsubmit="addRoleSetting(event)" class="flex" style="gap:8px;margin-bottom:14px;">
          <input type="text" id="new-role-name" placeholder="New role name (e.g. Manager, Supervisor, Cashier)..." required style="flex:1;padding:8px 12px;border:1px solid var(--border);border-radius:8px;font-size:13.5px;" />
          <button type="submit" class="btn btn-primary btn-sm">+ Add Role</button>
        </form>
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          ${rolesList.map(r => `
            <span class="badge badge-purple" style="display:inline-flex;align-items:center;gap:8px;padding:6px 12px;font-size:13px;">
              <span>🛡️ ${escapeHtml(r)}</span>
              ${r !== 'Admin' && r !== 'Staff' ? `
                <button type="button" onclick="editRoleSetting('${escapeHtml(r)}')" style="border:none;background:transparent;color:#4f46e5;font-weight:700;cursor:pointer;font-size:12px;line-height:1;" title="Edit Role">✏️</button>
                <button type="button" onclick="deleteRoleSetting('${escapeHtml(r)}')" style="border:none;background:transparent;color:#dc2626;font-weight:800;cursor:pointer;font-size:14px;line-height:1;" title="Delete Role">×</button>
              ` : ''}
            </span>
          `).join('')}
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">Departments (${deptsList.length})</div>
            <div class="muted">Add or edit departments available across users, tasks, and channels</div>
          </div>
        </div>
        <form onsubmit="addDepartmentSetting(event)" class="flex" style="gap:8px;margin-bottom:14px;">
          <input type="text" id="new-dept-name" placeholder="New department name (e.g. HR, Marketing, IT)..." required style="flex:1;padding:8px 12px;border:1px solid var(--border);border-radius:8px;font-size:13.5px;" />
          <button type="submit" class="btn btn-primary btn-sm">+ Add Department</button>
        </form>
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          ${deptsList.map(d => `
            <span class="badge badge-blue" style="display:inline-flex;align-items:center;gap:8px;padding:6px 12px;font-size:13px;">
              <span>🏢 ${escapeHtml(d)}</span>
              ${d !== 'General' ? `
                <button type="button" onclick="editDepartmentSetting('${escapeHtml(d)}')" style="border:none;background:transparent;color:#2563eb;font-weight:700;cursor:pointer;font-size:12px;line-height:1;" title="Edit Department">✏️</button>
                <button type="button" onclick="deleteDepartmentSetting('${escapeHtml(d)}')" style="border:none;background:transparent;color:#dc2626;font-weight:800;cursor:pointer;font-size:14px;line-height:1;" title="Delete Department">×</button>
              ` : ''}
            </span>
          `).join('')}
        </div>
      </div>
    `;
  } else if (activeTab === 'categories' && isAdmin) {
    const cats = getProductCategories();
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">Product Categories (${cats.length})</div>
            <div class="muted">Manage product categories available when adding or editing products</div>
          </div>
        </div>
        <form onsubmit="addProductCategorySetting(event)" class="flex" style="gap:8px;margin-bottom:14px;">
          <input type="text" id="new-cat-name" placeholder="New category name (e.g. Beverages, Spare Parts)..." required style="flex:1;padding:8px 12px;border:1px solid var(--border);border-radius:8px;font-size:13.5px;" />
          <button type="submit" class="btn btn-primary btn-sm">+ Add Category</button>
        </form>
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          ${cats.map(c => `
            <span class="badge badge-blue" style="display:inline-flex;align-items:center;gap:8px;padding:6px 12px;font-size:13px;">
              <span>🏷️ ${escapeHtml(c)}</span>
              ${c !== 'General' ? `<button type="button" onclick="deleteProductCategorySetting('${escapeHtml(c)}')" style="border:none;background:transparent;color:#dc2626;font-weight:800;cursor:pointer;font-size:14px;line-height:1;" title="Delete Category">×</button>` : ''}
            </span>
          `).join('')}
        </div>
      </div>
    `;
  } else if (activeTab === 'attendance' && isAdmin) {
    const cfg = getAttendanceCfg();
    const allDays = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div class="card-title">Attendance Settings (Location, Time, Work Days &amp; Holidays)</div>
          <button type="button" class="btn btn-secondary btn-sm" onclick="fillAttendanceCurrentLocation()">📍 Use Current Location</button>
        </div>
        <form onsubmit="saveAttendanceSettingsForm(event)">
          <div class="form-row">
            <div class="form-group"><label>Zone Latitude</label><input type="text" id="att-zone-lat" value="${cfg.zoneLat !== null ? cfg.zoneLat : ''}" placeholder="e.g. 11.556374" oninput="updateAttendanceSettingsMapPreview()" /></div>
            <div class="form-group"><label>Zone Longitude</label><input type="text" id="att-zone-lng" value="${cfg.zoneLng !== null ? cfg.zoneLng : ''}" placeholder="e.g. 104.928209" oninput="updateAttendanceSettingsMapPreview()" /></div>
          </div>
          <div id="att-settings-map-wrap" style="margin-bottom:12px;">
            ${cfg.zoneLat !== null && cfg.zoneLng !== null ? renderMiniGoogleMap(cfg.zoneLat, cfg.zoneLng, `Office Zone (${cfg.zoneLat}, ${cfg.zoneLng})`, 200) : ''}
          </div>
          <div class="form-row">
            <div class="form-group"><label>Allowed Radius (meters)</label><input type="number" id="att-zone-radius" value="${cfg.zoneRadius}" min="10" /></div>
            <div class="form-group"><label>Late Grace (minutes)</label><input type="number" id="att-grace" value="${cfg.graceMinutes}" min="0" /></div>
          </div>
          <div class="form-row">
            <div class="form-group"><label>Work Start Time</label><input type="time" id="att-work-start" value="${escapeHtml(cfg.workStart)}" /></div>
            <div class="form-group"><label>Work End Time</label><input type="time" id="att-work-end" value="${escapeHtml(cfg.workEnd)}" /></div>
          </div>
          <div class="form-group">
            <label>Working Days</label>
            <div class="flex" style="flex-wrap:wrap;gap:10px;">
              ${allDays.map(d => `
                <label style="display:inline-flex;align-items:center;gap:4px;font-weight:500;cursor:pointer;">
                  <input type="checkbox" class="att-workday-cb" value="${d}" ${cfg.workDays.includes(d) ? 'checked' : ''} style="width:auto;" /> ${d}
                </label>
              `).join('')}
            </div>
          </div>
          <button type="submit" class="btn btn-primary btn-sm">Save Attendance Settings</button>
        </form>
      </div>

      <div class="card">
        <div class="card-header"><div class="card-title">Company Holidays (${cfg.holidays.length})</div></div>
        <form class="flex mb-2" style="flex-wrap:wrap;" onsubmit="addAttendanceHoliday(event)">
          <input type="date" id="att-hol-date" required style="padding:7px 10px;border:1px solid var(--border);border-radius:8px;" />
          <input type="text" id="att-hol-name" placeholder="Holiday name (e.g. Khmer New Year)" required style="flex:1;min-width:160px;padding:7px 10px;border:1px solid var(--border);border-radius:8px;" />
          <button type="submit" class="btn btn-secondary btn-sm">+ Add Holiday</button>
        </form>
        ${cfg.holidays.length === 0 ? '<p class="muted">No holidays added.</p>' : cfg.holidays.map((h, i) => `
          <div class="flex-between" style="padding:7px 0;border-bottom:1px solid var(--border);">
            <span><strong>${escapeHtml(h.date)}</strong> — ${escapeHtml(h.name)}</span>
            <button type="button" class="btn btn-ghost btn-sm danger" onclick="removeAttendanceHoliday(${i})">Remove</button>
          </div>
        `).join('')}
      </div>
    `;
  } else if (activeTab === 'drive' && isAdmin) {
    const isSheetConnected = Boolean(state.sheetUrl);
    const hasCustomFolder = Boolean(state.driveFolderId);
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div class="card-title">Google Drive Connection (Chat Media)</div>
          <span class="badge ${isSheetConnected ? 'badge-green' : 'badge-yellow'}">
            ${isSheetConnected ? '✓ Auto-Connected' : 'Waiting for Sheet Sync'}
          </span>
        </div>
        ${isSheetConnected ? `
          <p class="muted mb-2">
            Google Drive is <strong>automatically connected</strong> through your Google Apps Script. Chat images, videos, and voice notes are saved to <strong>${hasCustomFolder ? 'Custom Folder (' + escapeHtml(state.driveFolderId) + ')' : 'Small Company Chat Media'}</strong>.
          </p>
        ` : `
          <p class="muted mb-2">Connect <strong>Google Sheet Sync</strong> first — Google Drive will auto-connect automatically.</p>
        `}
        <form onsubmit="saveDriveFolderInline(event)">
          <div class="form-group">
            <label>Custom Google Drive Folder URL or ID <span class="muted">(optional)</span></label>
            <input type="text" id="inline-drive-folder" value="${escapeHtml(state.driveFolderId)}" placeholder="Leave blank for automatic folder: Small Company Chat Media" />
          </div>
          <div class="flex">
            <button type="submit" class="btn ${isSheetConnected ? 'btn-success' : 'btn-primary'} btn-sm">
              ${isSheetConnected ? '✓ Auto-Connected (Save Folder)' : 'Save Folder'}
            </button>
            ${hasCustomFolder ? `<button type="button" class="btn btn-secondary btn-sm" onclick="disconnectDriveFolder()">Reset to Default Folder</button>` : ''}
          </div>
        </form>
      </div>
    `;
  } else if (activeTab === 'about') {
    contentHtml = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">About Small Company Workspace</div>
            <div class="muted">App information, version tracking &amp; updates</div>
          </div>
          <span class="badge badge-blue" style="font-size:13px;padding:4px 10px;font-weight:700;">${APP_VERSION}</span>
        </div>

        <div class="card" style="background:var(--surface-alt);padding:14px;margin-bottom:12px;">
          <div class="flex-between" style="padding:6px 0;border-bottom:1px solid var(--border);">
            <span class="muted">Application</span>
            <strong>Small Company — Operations &amp; Chat</strong>
          </div>
          <div class="flex-between" style="padding:6px 0;border-bottom:1px solid var(--border);">
            <span class="muted">Current Version</span>
            <strong style="color:var(--primary);">${APP_VERSION}</strong>
          </div>
          <div class="flex-between" style="padding:6px 0;border-bottom:1px solid var(--border);">
            <span class="muted">Last Updated</span>
            <strong>${APP_UPDATED_AT}</strong>
          </div>
          <div class="flex-between" style="padding:6px 0;border-bottom:1px solid var(--border);">
            <span class="muted">Backend Status</span>
            <span class="badge ${state.sheetUrl ? 'badge-green' : 'badge-yellow'}">${state.sheetUrl ? '✓ Connected (Google Sheets & Drive)' : 'Local Demo Mode'}</span>
          </div>
          <div class="flex-between" style="padding:6px 0;">
            <span class="muted">Your Role / Device</span>
            <strong>${escapeHtml(state.user.role)} • ${escapeHtml(getDeviceLabel())}</strong>
          </div>
        </div>

        <div class="card" style="background:var(--surface-alt);padding:14px;margin-bottom:14px;">
          <strong style="display:block;margin-bottom:6px;">What's New in ${APP_VERSION}</strong>
          <ul style="padding-left:18px;margin:0;font-size:13px;color:var(--text);display:flex;flex-direction:column;gap:4px;">
            <li>Added <strong>About &amp; Version</strong> tab in Settings for easy update tracking</li>
            <li>Preserved mobile keyboard &amp; draft text during 10s background chat sync</li>
            <li>Fixed deleted message flicker &amp; upgraded Confirm Delete popup</li>
            <li>Added Chat Forward, Multi-Select, 24h Delete permission, Seen status, Unread count &amp; Online blue dot</li>
            <li>Added Mini Google Map preview in Attendance &amp; Attendance Settings</li>
          </ul>
        </div>

        <div class="flex" style="gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn btn-primary btn-sm" onclick="window.location.href = window.location.pathname + '?v=' + Date.now()">
            ↻ Reload Latest Version
          </button>
          <button type="button" class="btn btn-success btn-sm" onclick="promptInstallPwaApp()">
            📲 Install App
          </button>
        </div>
      </div>
    `;
  } else if (activeTab === 'sheet' && isAdmin) {
    const isConnected = Boolean(state.sheetUrl);
    const cd = state.disconnectCountdown || 0;
    contentHtml = `
      <div class="card">
        <div class="card-header"><div class="card-title">Google Sheet Connection</div></div>
        <form onsubmit="saveSettingsInline(event)">
          <div class="form-group">
            <label>Google Apps Script Web App URL</label>
            <input type="url" id="inline-sheet-url" value="${escapeHtml(state.sheetUrl)}" placeholder="https://script.google.com/macros/s/.../exec" />
          </div>
          <div class="flex">
            <button type="submit" class="btn ${isConnected ? 'btn-success' : 'btn-primary'} btn-sm">
              ${isConnected ? '✓ Connected' : 'Save & Connect'}
            </button>
            ${isConnected ? (cd > 0
              ? `<button type="button" class="btn btn-danger btn-sm" disabled>Disconnecting (${cd}s)</button>
                 <button type="button" class="btn btn-secondary btn-sm" onclick="cancelDisconnectCountdown()">Cancel</button>`
              : `<button type="button" class="btn btn-danger btn-sm" onclick="openDisconnectAlertModal()">Disconnect</button>`
            ) : ''}
          </div>
        </form>
      </div>

      <div class="card">
        <div class="card-header">
          <div class="card-title">How to Setup Google Apps Script</div>
          <a href="https://sheets.new" target="_blank" rel="noopener" class="btn btn-secondary btn-sm">Open New Google Sheet ↗</a>
        </div>
        <ol style="padding-left:18px; display:flex; flex-direction:column; gap:8px; font-size:13px;">
          <li>Create a new <strong>Google Sheet</strong> (click <em>Open New Google Sheet</em> above).</li>
          <li>In the Google Sheet menu, click <strong>Extensions → Apps Script</strong>.</li>
          <li>Delete the default code in <code>Code.gs</code> and paste the full contents of
            <button type="button" class="link-btn" onclick="openCodeGsModal()">Code.gs</button>
            <button type="button" class="btn btn-secondary btn-sm" style="margin-left:6px;padding:2px 8px;" onclick="copyCodeGs()">📋 Copy Code.gs</button>
          </li>
          <li>Click <strong>Save</strong> (Ctrl+S), select <code>setupDatabase</code> from the function dropdown, and click <strong>Run</strong> to create all 12 database tabs.</li>
          <li>Approve the Google permissions popup (<em>Review permissions → Advanced → Go to project → Allow</em>).</li>
          <li>Click <strong>Deploy → New deployment</strong>, choose type <strong>Web app</strong>:
            <div class="muted mt-1">• Execute as: <strong>Me</strong> &nbsp;|&nbsp; Who has access: <strong>Anyone</strong></div>
          </li>
          <li>Click <strong>Deploy</strong>, copy the generated <strong>Web app URL</strong> (<code>https://script.google.com/macros/s/.../exec</code>), paste it above, and click <strong>Save &amp; Connect</strong>.</li>
        </ol>
      </div>
    `;
  }

  return `
    <div class="settings-layout">
      <div class="card settings-menu">
        ${isAdmin ? `
        <button type="button" class="settings-menu-btn ${activeTab === 'users' ? 'active' : ''}" onclick="setSettingsTab('users')">
          <span>👥</span><span>View Users</span>
        </button>
        ` : ''}
        <button type="button" class="settings-menu-btn ${activeTab === 'profile' ? 'active' : ''}" onclick="setSettingsTab('profile')">
          <span>👤</span><span>My Profile &amp; Layout</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'permissions' ? 'active' : ''}" onclick="setSettingsTab('permissions')">
          <span>🔐</span><span>App Permissions</span>
        </button>
        ${isAdmin ? `
        <button type="button" class="settings-menu-btn ${activeTab === 'roles_depts' ? 'active' : ''}" onclick="setSettingsTab('roles_depts')">
          <span>🛡️</span><span>Roles &amp; Departments</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'categories' ? 'active' : ''}" onclick="setSettingsTab('categories')">
          <span>🏷️</span><span>Categories</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'attendance' ? 'active' : ''}" onclick="setSettingsTab('attendance')">
          <span>🕒</span><span>Attendance</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'sheet' ? 'active' : ''}" onclick="setSettingsTab('sheet')">
          <span>🔗</span><span>Google Sheet Sync</span>
        </button>
        <button type="button" class="settings-menu-btn ${activeTab === 'drive' ? 'active' : ''}" onclick="setSettingsTab('drive')">
          <span>📁</span><span>Google Drive</span>
        </button>
        ` : ''}
        <button type="button" class="settings-menu-btn ${activeTab === 'about' ? 'active' : ''}" onclick="setSettingsTab('about')">
          <span>ℹ️</span><span>About (${APP_VERSION})</span>
        </button>
      </div>
      <div>
        ${contentHtml}
      </div>
    </div>
  `;
}

function addRoleSetting(e) {
  e.preventDefault();
  if (!state.user || state.user.role !== 'Admin') return;
  const inp = document.getElementById('new-role-name');
  const name = (inp ? inp.value : '').trim();
  if (!name) return;
  const list = getRolesList();
  if (list.some(r => r.toLowerCase() === name.toLowerCase())) {
    return showToast('Role already exists.', 'error');
  }
  list.push(name);
  saveRolesList(list);
  if (inp) inp.value = '';
  renderCurrentPage();
  showToast(`Role "${name}" added!`, 'success');
}

function editRoleSetting(oldName) {
  if (!state.user || state.user.role !== 'Admin') return;
  if (oldName === 'Admin' || oldName === 'Staff') return;
  openModal('Edit Role', `
    <form onsubmit="saveEditedRoleSetting(event, '${escapeHtml(oldName)}')">
      <div class="form-group">
        <label>Role Name</label>
        <input type="text" id="edit-role-name" value="${escapeHtml(oldName)}" required />
      </div>
      <button type="submit" class="btn btn-primary btn-full">Save Role</button>
    </form>
  `);
}

function saveEditedRoleSetting(e, oldName) {
  e.preventDefault();
  const newName = (document.getElementById('edit-role-name')?.value || '').trim();
  if (!newName) return;
  const list = getRolesList();
  if (newName.toLowerCase() !== oldName.toLowerCase() && list.some(r => r.toLowerCase() === newName.toLowerCase())) {
    return showToast('Role already exists.', 'error');
  }
  saveRolesList(list.map(r => (r === oldName ? newName : r)));
  (state.users || []).forEach(u => { if (u.role === oldName) u.role = newName; });
  closeModal();
  renderCurrentPage();
  showToast(`Role updated to "${newName}"!`, 'success');
}

function deleteRoleSetting(roleName) {
  if (!state.user || state.user.role !== 'Admin') return;
  if (roleName === 'Admin' || roleName === 'Staff') return;
  saveRolesList(getRolesList().filter(r => r !== roleName));
  renderCurrentPage();
  showToast(`Role "${roleName}" removed.`, 'info');
}

function addDepartmentSetting(e) {
  e.preventDefault();
  if (!state.user || state.user.role !== 'Admin') return;
  const inp = document.getElementById('new-dept-name');
  const name = (inp ? inp.value : '').trim();
  if (!name) return;
  const list = getDepartmentsList();
  if (list.some(d => d.toLowerCase() === name.toLowerCase())) {
    return showToast('Department already exists.', 'error');
  }
  list.push(name);
  saveDepartmentsList(list);
  if (inp) inp.value = '';
  renderCurrentPage();
  showToast(`Department "${name}" added!`, 'success');
}

function editDepartmentSetting(oldName) {
  if (!state.user || state.user.role !== 'Admin') return;
  if (oldName === 'General') return;
  openModal('Edit Department', `
    <form onsubmit="saveEditedDepartmentSetting(event, '${escapeHtml(oldName)}')">
      <div class="form-group">
        <label>Department Name</label>
        <input type="text" id="edit-dept-name" value="${escapeHtml(oldName)}" required />
      </div>
      <button type="submit" class="btn btn-primary btn-full">Save Department</button>
    </form>
  `);
}

function saveEditedDepartmentSetting(e, oldName) {
  e.preventDefault();
  const newName = (document.getElementById('edit-dept-name')?.value || '').trim();
  if (!newName) return;
  const list = getDepartmentsList();
  if (newName.toLowerCase() !== oldName.toLowerCase() && list.some(d => d.toLowerCase() === newName.toLowerCase())) {
    return showToast('Department already exists.', 'error');
  }
  saveDepartmentsList(list.map(d => (d === oldName ? newName : d)));
  (state.users || []).forEach(u => { if (u.department === oldName) u.department = newName; });
  closeModal();
  renderCurrentPage();
  showToast(`Department updated to "${newName}"!`, 'success');
}

function deleteDepartmentSetting(deptName) {
  if (!state.user || state.user.role !== 'Admin') return;
  if (deptName === 'General') return;
  saveDepartmentsList(getDepartmentsList().filter(d => d !== deptName));
  renderCurrentPage();
  showToast(`Department "${deptName}" removed.`, 'info');
}

function addProductCategorySetting(e) {
  e.preventDefault();
  if (!state.user || state.user.role !== 'Admin') return;
  const inp = document.getElementById('new-cat-name');
  const name = (inp ? inp.value : '').trim();
  if (!name) return;
  const list = getProductCategories();
  if (list.some(c => c.toLowerCase() === name.toLowerCase())) {
    return showToast('Category already exists.', 'error');
  }
  list.push(name);
  saveProductCategories(list);
  if (inp) inp.value = '';
  renderCurrentPage();
  showToast(`Category "${name}" added!`, 'success');
}

function deleteProductCategorySetting(catName) {
  if (!state.user || state.user.role !== 'Admin') return;
  if (catName === 'General') return;
  const list = getProductCategories().filter(c => c !== catName);
  saveProductCategories(list);
  renderCurrentPage();
  showToast(`Category "${catName}" removed.`, 'info');
}

function filterUsersList(val) {
  state.userSearch = val;
  renderCurrentPage();
  const inp = document.getElementById('user-search-input');
  if (inp) { inp.focus(); inp.setSelectionRange(val.length, val.length); }
}

async function chatWithUserFromPopup(userId) {
  closeModal();
  if (state.currentPage !== 'chat') navigate('chat');
  await startDirectChatWithUser(userId);
}

function openChatRoomMembersModal(roomId) {
  const room = state.chatRooms.find(r => r.id === roomId);
  if (!room) return;
  let members = state.users;
  try {
    const ids = JSON.parse(room.membersJson || '[]');
    if (Array.isArray(ids) && ids.length > 0 && room.name !== '#general' && room.department !== 'General') {
      members = state.users.filter(u => ids.includes(u.id));
    }
  } catch (e) {}

  openModal(`${room.name} — Members (${members.length})`, `
    <div style="display:flex;flex-direction:column;gap:8px;max-height:60vh;overflow-y:auto;">
      ${members.length === 0 ? '<div class="muted">No members found.</div>' : members.map(u => `
        <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 12px;border:1px solid var(--border);border-radius:10px;background:#fff;">
          <div class="flex" style="gap:10px;align-items:center;min-width:0;cursor:pointer;" onclick="openViewUserModal('${u.id}')">
            ${renderAvatar(u, 36, 14)}
            <div style="min-width:0;">
              <div class="flex" style="gap:6px;align-items:center;">
                <strong>${escapeHtml(u.name)}</strong>
                ${renderOnlineDot(u)}
                ${u.id === state.user.id ? '<span class="badge badge-blue" style="font-size:10px;">You</span>' : ''}
              </div>
              <div class="muted" style="font-size:12px;">${escapeHtml(u.role)} • ${escapeHtml(u.department)}</div>
            </div>
          </div>
          <div class="flex" style="gap:6px;flex-shrink:0;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="openViewUserModal('${u.id}')">View</button>
            ${u.id !== state.user.id ? `<button type="button" class="btn btn-primary btn-sm" onclick="chatWithUserFromPopup('${u.id}')">💬 Chat</button>` : ''}
          </div>
        </div>
      `).join('')}
    </div>
  `);
}

function openViewUserModal(userId) {
  const u = state.users.find(x => x.id === userId);
  if (!u) return;
  const userTasks = state.tasks.filter(t => t.assigneeId === u.id);
  const pendingTasks = userTasks.filter(t => t.status !== 'Completed').length;
  const userApprovals = state.approvals.filter(a => a.requesterId === u.id).length;

  openModal('User Details — ' + u.name, `
    <div style="display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:16px;">
      <div style="display:flex;align-items:center;gap:14px;">
        <span ${u.avatarUrl ? `style="cursor:pointer;" onclick="openMediaFullModal('image','${u.avatarUrl}')" title="Click to view full photo"` : ''}>${renderAvatar(u, 52, 20)}</span>
        <div>
          <strong style="font-size:17px;">${escapeHtml(u.name)}</strong>
          <div class="muted">${escapeHtml(u.email)}</div>
        </div>
      </div>
      ${u.id !== state.user.id ? `<button type="button" class="btn btn-primary btn-sm" onclick="chatWithUserFromPopup('${u.id}')">💬 Chat to ${escapeHtml(u.name)}</button>` : ''}
    </div>
    <div class="card" style="background:var(--surface-alt);margin-bottom:12px;">
      <div><strong>Staff ID:</strong> <code>${escapeHtml(getStaffId(u))}</code></div>
      <div class="mt-1"><strong>Role:</strong> ${escapeHtml(u.role)}</div>
      <div class="mt-1"><strong>Department:</strong> ${escapeHtml(u.department)}</div>
      <div class="mt-1"><strong>Status:</strong> ${escapeHtml(u.status || 'Active')}</div>
      <div class="mt-1"><strong>Date Joined:</strong> ${formatTime(u.joinedAt || u.createdAt)}</div>
    </div>
    <div class="kpi-grid" style="margin-bottom:0;">
      <div class="kpi-card">
        <div class="kpi-label">Assigned Tasks</div>
        <div class="kpi-value">${userTasks.length}</div>
        <div class="kpi-sub">${pendingTasks} pending</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Approvals Submitted</div>
        <div class="kpi-value">${userApprovals}</div>
        <div class="kpi-sub">Company requests</div>
      </div>
    </div>
  `);
}

function openEditUserModal(userId) {
  const u = state.users.find(x => x.id === userId);
  if (!u) return;
  openModal('Edit User — ' + u.name, `
    <form onsubmit="submitEditUser(event, '${u.id}')">
      <div class="form-group"><label>Full Name</label><input type="text" id="edit-usr-name" value="${escapeHtml(u.name)}" required /></div>
      <div class="form-row">
        <div class="form-group">
          <label>Role</label>
          <select id="edit-usr-role">
            ${getRolesList().map(r => `<option ${u.role === r ? 'selected' : ''}>${r}</option>`).join('')}
          </select>
        </div>
        <div class="form-group">
          <label>Department</label>
          <select id="edit-usr-dept">
            ${getDepartmentsList().map(d => `<option ${u.department === d ? 'selected' : ''}>${d}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="form-group">
        <label>Status</label>
        <select id="edit-usr-status">
          <option ${(u.status || 'Active') === 'Active' ? 'selected' : ''}>Active</option>
          <option ${u.status === 'Inactive' ? 'selected' : ''}>Inactive</option>
        </select>
      </div>
      <button type="submit" class="btn btn-primary btn-full">Save User Changes</button>
    </form>
  `);
}

async function submitCreateCompany(e) {
  e.preventDefault();
  const res = await apiRequest('createCompany', {
    userId: state.user.id,
    companyName: document.getElementById('onboard-company-name').value
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.user = res.user;
  localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
  showToast('Company created! Your role is now Admin.', 'success');
  await enterApp();
}

async function submitJoinFromDashboard(e) {
  e.preventDefault();
  const res = await apiRequest('acceptInvite', {
    userId: state.user.id,
    token: document.getElementById('onboard-invite-token').value
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.user = res.user;
  localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
  showToast('Joined company as Staff!', 'success');
  await enterApp();
}

let _avatarCrop = { img: null, zoom: 1, x: 0, y: 0, rotate: 0, dragging: false, sx: 0, sy: 0 };

function openAvatarCropModal() {
  _avatarCrop = { img: null, zoom: 1, x: 0, y: 0, rotate: 0, dragging: false, sx: 0, sy: 0 };
  openModal('Edit & Upload Profile Photo', `
    <div style="text-align:center;">
      <input type="file" id="profile-avatar-input" accept="image/*" class="hidden" onchange="handleProfileAvatarSelect(event)" />
      <div style="margin-bottom:12px;">
        <button type="button" class="btn btn-secondary btn-sm" onclick="document.getElementById('profile-avatar-input').click()">
          <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="3"/><circle cx="8.5" cy="9.5" r="1.5"/><path d="M21 15l-5-5L5 20"/></svg>
          <span>Choose Image</span>
        </button>
      </div>
      <div style="display:flex;justify-content:center;margin-bottom:12px;">
        <div style="position:relative;width:220px;height:220px;border-radius:50%;overflow:hidden;border:2px solid var(--primary);background:var(--surface-alt);cursor:grab;box-shadow:var(--shadow);">
          <canvas id="avatar-crop-canvas" width="220" height="220" style="display:block;width:220px;height:220px;"></canvas>
        </div>
      </div>
      <div id="avatar-crop-controls" class="hidden">
        <div class="flex-between mb-2" style="gap:10px;max-width:340px;margin:0 auto 12px;">
          <span class="muted" style="font-weight:600;">Zoom</span>
          <input type="range" id="avatar-zoom-slider" min="1" max="3" step="0.05" value="1" oninput="updateAvatarCropZoom(this.value)" style="flex:1;" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="rotateAvatarCrop()">↻ 90°</button>
        </div>
        <div class="muted mb-2">Drag image to adjust crop position</div>
        <button type="button" id="avatar-save-btn" class="btn btn-primary btn-full" onclick="saveCroppedProfileAvatar()">Save &amp; Upload Photo</button>
      </div>
      <div id="avatar-crop-empty" class="muted">Click <strong>Choose Image</strong> to select a photo and crop it.</div>
    </div>
  `);
  initAvatarCropCanvas();
}

function handleProfileAvatarSelect(e) {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  e.target.value = '';
  const reader = new FileReader();
  reader.onload = () => {
    const img = new Image();
    img.onload = () => {
      _avatarCrop = { img, zoom: 1, x: 0, y: 0, rotate: 0, dragging: false, sx: 0, sy: 0 };
      const slider = document.getElementById('avatar-zoom-slider');
      if (slider) slider.value = '1';
      document.getElementById('avatar-crop-controls')?.classList.remove('hidden');
      document.getElementById('avatar-crop-empty')?.classList.add('hidden');
      drawAvatarCropPreview();
    };
    img.src = reader.result;
  };
  reader.readAsDataURL(file);
}

function updateAvatarCropZoom(val) {
  _avatarCrop.zoom = Number(val || 1);
  drawAvatarCropPreview();
}

function rotateAvatarCrop() {
  _avatarCrop.rotate = (_avatarCrop.rotate + 90) % 360;
  drawAvatarCropPreview();
}

function drawAvatarCropPreview(targetCanvas = null, size = 220) {
  const canvas = targetCanvas || document.getElementById('avatar-crop-canvas');
  if (!canvas || !_avatarCrop.img) return;
  const ctx = canvas.getContext('2d');
  const img = _avatarCrop.img;
  const ratio = size / 220;
  ctx.clearRect(0, 0, size, size);
  ctx.save();
  ctx.translate(size / 2 + _avatarCrop.x * ratio, size / 2 + _avatarCrop.y * ratio);
  ctx.rotate((_avatarCrop.rotate * Math.PI) / 180);
  const baseScale = Math.max(size / img.width, size / img.height);
  const s = baseScale * _avatarCrop.zoom;
  ctx.drawImage(img, (-img.width * s) / 2, (-img.height * s) / 2, img.width * s, img.height * s);
  ctx.restore();
}

function initAvatarCropCanvas() {
  const canvas = document.getElementById('avatar-crop-canvas');
  if (!canvas) return;
  const startDrag = (cx, cy) => {
    if (!_avatarCrop.img) return;
    _avatarCrop.dragging = true;
    _avatarCrop.sx = cx - _avatarCrop.x;
    _avatarCrop.sy = cy - _avatarCrop.y;
  };
  const moveDrag = (cx, cy) => {
    if (!_avatarCrop.dragging) return;
    _avatarCrop.x = cx - _avatarCrop.sx;
    _avatarCrop.y = cy - _avatarCrop.sy;
    drawAvatarCropPreview();
  };
  const endDrag = () => { _avatarCrop.dragging = false; };
  canvas.addEventListener('mousedown', (e) => startDrag(e.clientX, e.clientY));
  window.addEventListener('mousemove', (e) => moveDrag(e.clientX, e.clientY));
  window.addEventListener('mouseup', endDrag);
  canvas.addEventListener('touchstart', (e) => startDrag(e.touches[0].clientX, e.touches[0].clientY));
  canvas.addEventListener('touchmove', (e) => { e.preventDefault(); moveDrag(e.touches[0].clientX, e.touches[0].clientY); }, { passive: false });
  canvas.addEventListener('touchend', endDrag);
}

async function saveCroppedProfileAvatar() {
  if (!_avatarCrop.img) return;
  const outCanvas = document.createElement('canvas');
  outCanvas.width = 256;
  outCanvas.height = 256;
  drawAvatarCropPreview(outCanvas, 256);
  const localDataUrl = outCanvas.toDataURL('image/jpeg', 0.85);

  openModal('Uploading Profile Photo', `
    <div style="text-align:center;padding:16px 8px;">
      <div class="sync-icon" style="font-size:28px;animation:spin 0.8s linear infinite;margin-bottom:10px;">↻</div>
      <div style="font-weight:600;">Uploading your profile image...</div>
      <div class="muted mt-1">Please wait until upload is complete.</div>
    </div>
  `);

  try {
    let avatarUrl = localDataUrl;
    if (state.sheetUrl) {
      const cleanBase64 = localDataUrl.replace(/^data:.*?;base64,/, '');
      const up = await apiRequest('uploadChatMedia', {
        base64Data: cleanBase64,
        mimeType: 'image/jpeg',
        fileName: `avatar_${state.user.id}_${Date.now()}.jpg`,
        folderId: state.driveFolderId || ''
      });
      if (!up || !up.ok) {
        showToast((up && up.error) || 'Google Drive upload failed.', 'error');
        return;
      }
      avatarUrl = up.imageUrl;
      window._localMediaCache = window._localMediaCache || {};
      window._localMediaCache[avatarUrl] = localDataUrl;
    }

    let res = await apiRequest('updateProfileAvatar', {
      userId: state.user.id,
      avatarUrl
    });
    if (!res.ok && String(res.error || '').includes('Unknown action')) {
      res = await apiRequest('updateUser', {
        actorId: state.user.id,
        userId: state.user.id,
        avatarUrl
      });
    }
    let savedToSheet = true;
    if (!res.ok) {
      if (String(res.error || '').includes('Only Admin')) {
        savedToSheet = false;
      } else {
        showToast(res.error || 'Failed to save profile photo to Google Sheet.', 'error');
        return;
      }
    }
    state.user.avatarUrl = avatarUrl;
    localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(state.user));
    const idx = state.users.findIndex(u => u.id === state.user.id);
    if (idx >= 0) state.users[idx].avatarUrl = avatarUrl;
    saveLocalCache();
    updateSidebarUserAvatar();
    renderCurrentPage();
    showToast(
      savedToSheet
        ? 'Profile photo updated!'
        : 'Saved locally! Re-deploy Code.gs in Apps Script so all users see it.',
      savedToSheet ? 'success' : 'info'
    );
  } catch (err) {
    showToast(err.message || 'Upload failed', 'error');
  } finally {
    closeModal();
  }
}

async function submitEditUser(e, userId) {
  e.preventDefault();
  const res = await apiRequest('updateUser', {
    actorId: state.user.id,
    userId,
    name: document.getElementById('edit-usr-name').value,
    role: document.getElementById('edit-usr-role').value,
    department: document.getElementById('edit-usr-dept').value,
    status: document.getElementById('edit-usr-status').value
  });
  if (!res.ok) return showToast(res.error, 'error');
  const idx = state.users.findIndex(x => x.id === userId);
  if (idx >= 0) state.users[idx] = res.user;
  if (state.user.id === userId) {
    state.user = res.user;
    localStorage.setItem(STORAGE_KEYS.SESSION, JSON.stringify(res.user));
    document.getElementById('user-name').textContent = res.user.name;
    document.getElementById('user-role').textContent = `${res.user.role} • ${res.user.department}`;
  }
  closeModal();
  renderCurrentPage();
  showToast('User updated!', 'success');
}

function openCodeGsModal() {
  const code = window.APPS_SCRIPT_CODE || '// Code.gs template not loaded.';
  openModal('Code.gs — Google Apps Script Backend', `
    <p class="muted mb-1">Copy all of this code and paste it into <code>Code.gs</code> in your Google Sheet's Apps Script editor.</p>
    <textarea id="codegs-textarea" readonly rows="14" style="width:100%;font-family:monospace;font-size:12px;padding:10px;border:1px solid var(--border);border-radius:8px;background:var(--surface-alt);color:var(--text);">${escapeHtml(code)}</textarea>
    <div class="flex mt-2">
      <button type="button" class="btn btn-primary btn-full" onclick="copyCodeGs()">📋 Copy All Code</button>
    </div>
  `);
}

async function copyCodeGs() {
  const code = window.APPS_SCRIPT_CODE || '';
  if (!code) return showToast('Code.gs template not found.', 'error');
  try {
    await navigator.clipboard.writeText(code);
    showToast('Code.gs copied to clipboard!', 'success');
  } catch (e) {
    const ta = document.getElementById('codegs-textarea');
    if (ta) {
      ta.select();
      document.execCommand('copy');
      showToast('Code.gs copied to clipboard!', 'success');
    } else {
      openCodeGsModal();
    }
  }
}

function openDisconnectAlertModal() {
  openModal('⚠ Disconnect Google Sheet?', `
    <div style="background:var(--warning-soft);border:1px solid var(--warning);padding:12px;border-radius:8px;margin-bottom:14px;">
      <strong>Notice:</strong> Disconnecting will unlink your Google Apps Script Web App URL after a <strong>60-second countdown</strong>.
      <div class="muted mt-1" style="color:var(--text);">
        • New changes will no longer sync to your Google Sheet.<br/>
        • The workspace will switch to Local Demo Mode until you reconnect.<br/>
        • You can cancel anytime during the 60-second countdown.
      </div>
    </div>
    <div class="flex">
      <button type="button" class="btn btn-danger" style="flex:1;" onclick="closeModal(); startDisconnectCountdown();">Yes, Start 60s Disconnect</button>
      <button type="button" class="btn btn-secondary" onclick="closeModal()">Cancel</button>
    </div>
  `);
}

function startDisconnectCountdown() {
  if (state.disconnectTimer) clearInterval(state.disconnectTimer);
  state.disconnectCountdown = 60;
  renderCurrentPage();
  state.disconnectTimer = setInterval(() => {
    state.disconnectCountdown -= 1;
    if (state.disconnectCountdown <= 0) {
      clearInterval(state.disconnectTimer);
      state.disconnectTimer = null;
      state.disconnectCountdown = 0;
      state.sheetUrl = '';
      localStorage.removeItem(STORAGE_KEYS.SHEET_URL);
      updateSyncIndicators();
      renderCurrentPage();
      showToast('Disconnected from Google Sheets', 'info');
      if (state.user) syncFromBackend(false);
    } else {
      renderCurrentPage();
    }
  }, 1000);
}

function cancelDisconnectCountdown() {
  if (state.disconnectTimer) clearInterval(state.disconnectTimer);
  state.disconnectTimer = null;
  state.disconnectCountdown = 0;
  renderCurrentPage();
  showToast('Disconnect cancelled', 'info');
}

function renderMiniGoogleMap(lat, lng, label, heightPx = 190) {
  const la = parseFloat(lat);
  const ln = parseFloat(lng);
  if (isNaN(la) || isNaN(ln)) return '';
  const embedUrl = `https://maps.google.com/maps?q=${la},${ln}&z=16&output=embed`;
  const openUrl = `https://www.google.com/maps?q=${la},${ln}`;
  return `
    <div style="margin-top:10px;border:1px solid var(--border);border-radius:10px;overflow:hidden;background:#e2e8f0;">
      <div class="flex-between" style="padding:6px 10px;background:var(--surface);border-bottom:1px solid var(--border);font-size:12px;">
        <span class="muted" style="font-weight:600;">🗺️ ${escapeHtml(label || `${la}, ${ln}`)}</span>
        <a href="${openUrl}" target="_blank" rel="noopener" style="color:var(--primary);font-weight:600;text-decoration:none;">Open Google Maps ↗</a>
      </div>
      <iframe src="${embedUrl}" style="width:100%;height:${heightPx}px;border:0;display:block;" loading="lazy" referrerpolicy="no-referrer-when-downgrade"></iframe>
    </div>
  `;
}

function updateAttendanceSettingsMapPreview() {
  const wrap = document.getElementById('att-settings-map-wrap');
  const latEl = document.getElementById('att-zone-lat');
  const lngEl = document.getElementById('att-zone-lng');
  if (!wrap || !latEl || !lngEl) return;
  const la = parseFloat(latEl.value.trim());
  const ln = parseFloat(lngEl.value.trim());
  wrap.innerHTML = (!isNaN(la) && !isNaN(ln))
    ? renderMiniGoogleMap(la, ln, `Office Zone (${la}, ${ln})`, 200)
    : '';
}

async function fillAttendanceCurrentLocation() {
  try {
    const gps = await getCurrentGpsPosition();
    document.getElementById('att-zone-lat').value = gps.lat;
    document.getElementById('att-zone-lng').value = gps.lng;
    updateAttendanceSettingsMapPreview();
    showToast('Location filled from GPS!', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  }
}

async function saveAttendanceSettingsForm(e) {
  e.preventDefault();
  const cfg = getAttendanceCfg();
  const workDays = [...document.querySelectorAll('.att-workday-cb:checked')].map(cb => cb.value);
  const res = await apiRequest('saveAttendanceSettings', {
    companyId: state.user.companyId,
    zoneLat: document.getElementById('att-zone-lat').value.trim(),
    zoneLng: document.getElementById('att-zone-lng').value.trim(),
    zoneRadius: document.getElementById('att-zone-radius').value,
    graceMinutes: document.getElementById('att-grace').value,
    workStart: document.getElementById('att-work-start').value,
    workEnd: document.getElementById('att-work-end').value,
    workDays,
    holidays: cfg.holidays
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.attendanceSettings = res.settings;
  saveLocalCache();
  renderCurrentPage();
  showToast('Attendance settings saved!', 'success');
}

async function addAttendanceHoliday(e) {
  e.preventDefault();
  const cfg = getAttendanceCfg();
  const date = document.getElementById('att-hol-date').value;
  const name = document.getElementById('att-hol-name').value.trim();
  const holidays = [...cfg.holidays, { date, name }];
  const res = await apiRequest('saveAttendanceSettings', {
    companyId: state.user.companyId,
    zoneLat: cfg.zoneLat !== null ? cfg.zoneLat : '',
    zoneLng: cfg.zoneLng !== null ? cfg.zoneLng : '',
    zoneRadius: cfg.zoneRadius,
    graceMinutes: cfg.graceMinutes,
    workStart: cfg.workStart,
    workEnd: cfg.workEnd,
    workDays: cfg.workDays,
    holidays
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.attendanceSettings = res.settings;
  saveLocalCache();
  renderCurrentPage();
  showToast('Holiday added!', 'success');
}

async function removeAttendanceHoliday(idx) {
  const cfg = getAttendanceCfg();
  const holidays = cfg.holidays.filter((_, i) => i !== idx);
  const res = await apiRequest('saveAttendanceSettings', {
    companyId: state.user.companyId,
    zoneLat: cfg.zoneLat !== null ? cfg.zoneLat : '',
    zoneLng: cfg.zoneLng !== null ? cfg.zoneLng : '',
    zoneRadius: cfg.zoneRadius,
    graceMinutes: cfg.graceMinutes,
    workStart: cfg.workStart,
    workEnd: cfg.workEnd,
    workDays: cfg.workDays,
    holidays
  });
  if (!res.ok) return showToast(res.error, 'error');
  state.attendanceSettings = res.settings;
  saveLocalCache();
  renderCurrentPage();
  showToast('Holiday removed', 'info');
}

function saveDriveFolderInline(e) {
  e.preventDefault();
  let val = (document.getElementById('inline-drive-folder').value || '').trim();
  const match = val.match(/folders\/([a-zA-Z0-9_-]+)/);
  if (match) val = match[1];
  state.driveFolderId = val;
  if (val) localStorage.setItem(STORAGE_KEYS.DRIVE_FOLDER, val);
  else localStorage.removeItem(STORAGE_KEYS.DRIVE_FOLDER);
  renderCurrentPage();
  showToast(val ? 'Google Drive Folder connected!' : 'Using default "Small Company Chat Media" folder', 'success');
}

function disconnectDriveFolder() {
  state.driveFolderId = '';
  localStorage.removeItem(STORAGE_KEYS.DRIVE_FOLDER);
  renderCurrentPage();
  showToast('Google Drive Folder disconnected', 'info');
}

function saveSettingsInline(e) {
  e.preventDefault();
  cancelDisconnectCountdownSilent();
  state.sheetUrl = document.getElementById('inline-sheet-url').value.trim();
  if (state.sheetUrl) localStorage.setItem(STORAGE_KEYS.SHEET_URL, state.sheetUrl);
  else localStorage.removeItem(STORAGE_KEYS.SHEET_URL);
  updateSyncIndicators();
  renderCurrentPage();
  showToast(state.sheetUrl ? 'Connected to Google Sheets URL!' : 'Switched to Local Demo Mode', 'success');
  if (state.user) syncFromBackend(true);
}

function cancelDisconnectCountdownSilent() {
  if (state.disconnectTimer) clearInterval(state.disconnectTimer);
  state.disconnectTimer = null;
  state.disconnectCountdown = 0;
}

// ==========================================
// SETTINGS & MODAL INFRASTRUCTURE
// ==========================================

function openSettingsModal() {
  if (!state.user || state.user.role !== 'Admin') {
    return showToast('Only Admin can configure Google Sheet Connection', 'error');
  }
  openModal('Google Sheet Sync Settings', `
    <form onsubmit="saveSettings(event)">
      <p class="muted mb-2">
        Paste your deployed Google Apps Script Web App URL below to store all data in Google Sheets and send real Gmail notifications. Leave blank to use Local Demo Mode.
      </p>
      <div class="form-group">
        <label>Google Apps Script Web App URL</label>
        <input type="url" id="settings-sheet-url" value="${escapeHtml(state.sheetUrl)}" placeholder="https://script.google.com/macros/s/.../exec" />
      </div>
      <div class="flex">
        <button type="submit" class="btn btn-primary" style="flex:1;">Save &amp; Connect</button>
        <button type="button" class="btn btn-secondary" onclick="resetDemoData()">Reset Demo Data</button>
      </div>
    </form>
  `);
}

function saveSettings(e) {
  e.preventDefault();
  state.sheetUrl = document.getElementById('settings-sheet-url').value.trim();
  if (state.sheetUrl) localStorage.setItem(STORAGE_KEYS.SHEET_URL, state.sheetUrl);
  else localStorage.removeItem(STORAGE_KEYS.SHEET_URL);
  updateSyncIndicators();
  closeModal();
  showToast(state.sheetUrl ? 'Connected to Google Sheets URL!' : 'Switched to Local Demo Mode', 'success');
  if (state.user) syncFromBackend(true);
}

function resetDemoData() {
  localStorage.removeItem(STORAGE_KEYS.DEMO_DB);
  seedDemoDatabaseIfEmpty();
  closeModal();
  showToast('Demo data reset', 'success');
  if (state.user) syncFromBackend(false);
}

function openModal(title, bodyHtml, isFull = false, lockBackdrop = false) {
  window._modalLockBackdrop = Boolean(lockBackdrop);
  document.getElementById('modal-title').textContent = title;
  document.getElementById('modal-body').innerHTML = bodyHtml;
  const modalEl = document.querySelector('#modal-backdrop .modal');
  if (modalEl) {
    modalEl.classList.toggle('modal-full', isFull === true);
    modalEl.classList.toggle('modal-fullscreen', isFull === 'screen');
  }
  document.getElementById('modal-backdrop').classList.remove('hidden');
}

function closeModal(e) {
  if (e && window._modalLockBackdrop) return;
  if (e && e.target !== document.getElementById('modal-backdrop')) return;
  window._modalLockBackdrop = false;
  const modalEl = document.querySelector('#modal-backdrop .modal');
  if (modalEl) modalEl.classList.remove('modal-full', 'modal-fullscreen');
  const bodyEl = document.getElementById('modal-body');
  if (bodyEl) {
    bodyEl.querySelectorAll('video, audio').forEach(el => { try { el.pause(); } catch (err) {} });
    bodyEl.innerHTML = '';
  }
  document.getElementById('modal-backdrop').classList.add('hidden');
}

window.addEventListener('DOMContentLoaded', initApp);
