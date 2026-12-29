/**
 * Small Company ERP & Operations Web App — Google Apps Script Backend
 * Data Store: Google Sheets (auto-initialized)
 * Email Service: Gmail / MailApp (OTP, Forgot Password, Company Invites)
 *
 * SETUP:
 * 1. Create a new Google Sheet.
 * 2. Go to Extensions > Apps Script.
 * 3. Paste this entire file into Code.gs.
 * 4. Run `setupDatabase()` once to create all sheet tabs and headers.
 * 5. Click Deploy > New deployment > Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Copy the Web App URL and paste it into the app's "Google Sheet Sync" settings
 *    (or host index.html directly in Apps Script as an HTML file).
 */

const SHEETS = {
  USERS: 'Users',
  COMPANIES: 'Companies',
  INVITES: 'Invites',
  CHAT_ROOMS: 'ChatRooms',
  MESSAGES: 'Messages',
  TASKS: 'Tasks',
  APPROVALS: 'Approvals',
  PRODUCTS: 'Products',
  STOCK_MOVEMENTS: 'StockMovements',
  SALE_ORDERS: 'SaleOrders',
  DELIVERIES: 'Deliveries',
  PASSWORD_RESETS: 'PasswordResets',
  EMAIL_VERIFICATIONS: 'EmailVerifications',
  ATTENDANCE: 'Attendance',
  ATTENDANCE_SETTINGS: 'AttendanceSettings'
};

const HEADERS = {
  Users: ['id', 'email', 'passwordHash', 'name', 'companyId', 'role', 'department', 'status', 'avatarUrl', 'activeSessionToken', 'activeDevice', 'createdAt', 'lastActiveAt'],
  Companies: ['id', 'name', 'ownerEmail', 'createdAt'],
  Invites: ['id', 'companyId', 'companyName', 'email', 'role', 'department', 'token', 'invitedBy', 'status', 'expiresAt', 'createdAt'],
  ChatRooms: ['id', 'companyId', 'name', 'type', 'department', 'membersJson', 'createdBy', 'createdAt'],
  Messages: ['id', 'companyId', 'roomId', 'senderId', 'senderName', 'senderRole', 'text', 'seenByJson', 'createdAt'],
  Tasks: ['id', 'companyId', 'title', 'description', 'assigneeId', 'assigneeName', 'department', 'priority', 'status', 'dueDate', 'createdBy', 'createdAt'],
  Approvals: ['id', 'companyId', 'type', 'title', 'amount', 'description', 'requesterId', 'requesterName', 'approverId', 'approverName', 'status', 'comment', 'createdAt', 'updatedAt'],
  Products: ['id', 'companyId', 'sku', 'name', 'category', 'unit', 'price', 'cost', 'stock', 'reorderLevel', 'status', 'updatedAt', 'cartonSize', 'imageUrl', 'stockInDate', 'expiryDate', 'warehouse', 'location'],
  StockMovements: ['id', 'companyId', 'productId', 'productName', 'type', 'qty', 'previousStock', 'newStock', 'reason', 'referenceId', 'actorName', 'createdAt'],
  SaleOrders: ['id', 'companyId', 'orderNo', 'customerName', 'customerPhone', 'customerAddress', 'itemsJson', 'totalAmount', 'stage', 'stageHistoryJson', 'routeInfo', 'driverId', 'driverName', 'podJson', 'createdBy', 'createdAt', 'updatedAt'],
  Deliveries: ['id', 'companyId', 'orderId', 'orderNo', 'customerName', 'customerPhone', 'customerAddress', 'routeInfo', 'driverId', 'driverName', 'status', 'startedAt', 'completedAt', 'podRecipient', 'podNotes', 'podSignature', 'updatedAt'],
  PasswordResets: ['email', 'code', 'expiresAt', 'used'],
  EmailVerifications: ['email', 'code', 'expiresAt', 'used'],
  Attendance: ['id', 'companyId', 'userId', 'userName', 'staffId', 'date', 'checkInTime', 'checkInLat', 'checkInLng', 'checkOutTime', 'checkOutLat', 'checkOutLng', 'status', 'note', 'createdAt'],
  AttendanceSettings: ['companyId', 'zoneLat', 'zoneLng', 'zoneRadius', 'workStart', 'workEnd', 'graceMinutes', 'workDaysJson', 'holidaysJson', 'updatedAt']
};

function authorizeDrive() {
  const f = DriveApp.getRootFolder().createFile('__auth_test.txt', 'ok');
  f.setTrashed(true);
  return 'Drive write authorized';
}

/**
 * Run this once from Apps Script editor to initialize all tabs.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADERS).forEach(function(sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS[sheetName]);
      sheet.getRange(1, 1, 1, HEADERS[sheetName].length).setFontWeight('bold').setBackground('#f1f5f9');
      sheet.setFrozenRows(1);
    }
  });
  return { ok: true, message: 'Database initialized with ' + Object.keys(HEADERS).length + ' sheets.' };
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    // If index.html is added to Apps Script project, serve it; otherwise return API health JSON
    try {
      return HtmlService.createHtmlOutputFromFile('index')
        .setTitle('Small Company Workspace')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (err) {
      return jsonResponse({ ok: true, service: 'Small Company Google Sheets API', time: new Date().toISOString() });
    }
  }
  return handleRequest(action, e.parameter || {});
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = body.action || (e.parameter && e.parameter.action);
    return handleRequest(action, body);
  } catch (err) {
    return jsonResponse({ ok: false, error: 'Invalid JSON payload: ' + err.message });
  }
}

/**
 * Bridge for google.script.run when hosted inside Apps Script
 */
function apiCall(action, payload) {
  return JSON.parse(handleRequest(action, payload || {}).getContent());
}

function handleRequest(action, data) {
  try {
    setupDatabaseIfNeeded();
    switch (action) {
      // Auth
      case 'sendRegisterCode': return jsonResponse(authSendRegisterCode(data));
      case 'register': return jsonResponse(authRegister(data));
    case 'createStaffAccount': return jsonResponse(createStaffAccount(data));
      case 'login': return jsonResponse(authLogin(data));
      case 'forgotPassword': return jsonResponse(authForgotPassword(data));
      case 'resetPassword': return jsonResponse(authResetPassword(data));

      // Company & Invites
      case 'getCompanyState': return jsonResponse(getCompanyState(data.companyId, data.userId, data.sessionToken));
      case 'getSectionState': return jsonResponse(getSectionState(data.companyId, data.userId, data.sessionToken, data.section));
      case 'checkSession': return jsonResponse(checkUserSession(data.userId, data.sessionToken));
      case 'setUserOffline': return jsonResponse(setUserOffline(data));
      case 'ensureCompanyInSheet': return jsonResponse(ensureCompanyInSheet(data));
      case 'createCompany': return jsonResponse(createCompany(data));
      case 'createInvite': return jsonResponse(createInvite(data));
      case 'acceptInvite': return jsonResponse(acceptInvite(data));
      case 'updateUser': return jsonResponse(updateUser(data));
      case 'updateProfileAvatar': return jsonResponse(updateProfileAvatar(data));

      // Chat
      case 'createChatRoom': return jsonResponse(createChatRoom(data));
      case 'sendMessage': return jsonResponse(sendMessage(data));
      case 'markMessagesSeen': return jsonResponse(markMessagesSeen(data));
      case 'deleteMessages': return jsonResponse(deleteMessages(data));
      case 'forwardMessages': return jsonResponse(forwardMessages(data));
      case 'uploadChatMedia': return jsonResponse(uploadChatMedia(data));
      case 'getDriveFile': return jsonResponse(getDriveFile(data));

      // Work / Tasks
      case 'createTask': return jsonResponse(createTask(data));
      case 'updateTaskStatus': return jsonResponse(updateTaskStatus(data));

      // Approvals
      case 'createApproval': return jsonResponse(createApproval(data));
      case 'decideApproval': return jsonResponse(decideApproval(data));

      // Attendance
      case 'checkInOut': return jsonResponse(checkInOut(data));
      case 'saveAttendanceSettings': return jsonResponse(saveAttendanceSettings(data));

      // Products & Stock
      case 'saveProduct': return jsonResponse(saveProduct(data));
      case 'recordStockMovement': return jsonResponse(recordStockMovement(data));

      // Sale Orders & Delivery
      case 'createSaleOrder': return jsonResponse(createSaleOrder(data));
      case 'advanceSaleOrder': return jsonResponse(advanceSaleOrder(data));
      case 'updateDelivery': return jsonResponse(updateDelivery(data));

      default:
        return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function setupDatabaseIfNeeded() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEETS.USERS)) {
    setupDatabase();
  }
}

// ==========================================
// UTILITY HELPERS
// ==========================================

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function genId(prefix) {
  return (prefix || 'id') + '_' + Utilities.getUuid().slice(0, 8);
}

function hashPassword(pw) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw || ''));
  return raw.map(function(b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function getSheetRows(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  return values.slice(1).map(function(row, idx) {
    const obj = { _row: idx + 2 };
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function appendRowObj(sheetName, obj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const headers = HEADERS[sheetName];
  const row = headers.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; });
  sheet.appendRow(row);
}

function updateRowObj(sheetName, rowIndex, obj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const headers = HEADERS[sheetName];
  const row = headers.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; });
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
}

function sendEmailSafe(to, subject, body) {
  try {
    MailApp.sendEmail(to, subject, body);
    return true;
  } catch (e) {
    return false;
  }
}

// ==========================================
// 1. AUTH (LOGIN, REGISTER GMAIL, FORGOT PW)
// ==========================================

function authSendRegisterCode(data) {
  const email = String(data.email || '').trim().toLowerCase();
  if (!email || !email.endsWith('@gmail.com')) {
    return { ok: false, error: 'Please enter a valid @gmail.com address.' };
  }
  const users = getSheetRows(SHEETS.USERS);
  if (users.some(function(u) { return String(u.email).toLowerCase() === email; })) {
    return { ok: false, error: 'This Gmail is already registered.' };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEETS.EMAIL_VERIFICATIONS)) {
    setupDatabase();
  }
  const code = String(Math.floor(100000 + Math.random() * 900000));
  const expiresAt = new Date(Date.now() + 15 * 60 * 1000).toISOString();
  appendRowObj(SHEETS.EMAIL_VERIFICATIONS, {
    email: email,
    code: code,
    expiresAt: expiresAt,
    used: 'false'
  });
  sendEmailSafe(
    email,
    'Gmail Verification Code: ' + code,
    'Hi,\n\nYour 6-digit registration confirmation code is: ' + code + '\nIt expires in 15 minutes.'
  );
  return { ok: true, message: '6-digit confirmation code sent to ' + email };
}

function createStaffAccount(data) {
  if (data.actorRole && data.actorRole !== 'Admin') {
    return { ok: false, error: 'Only Admin can create staff accounts.' };
  }
  const email = String(data.email || '').trim().toLowerCase();
  const name = String(data.name || '').trim();
  const password = String(data.password || '');
  if (!email || !name || password.length < 6) {
    return { ok: false, error: 'Name, email, and password (6+ chars) are required.' };
  }
  const users = getSheetRows(SHEETS.USERS);
  const existing = users.find(function(u) { return String(u.email || '').toLowerCase() === email; });
  if (existing) {
    if (String(existing.passwordHash || '') === password) {
      existing.passwordHash = hashPassword(password);
      updateRowObj(SHEETS.USERS, existing._row, existing);
    }
    const safeEx = Object.assign({}, existing);
    delete safeEx.passwordHash;
    delete safeEx._row;
    return { ok: true, user: safeEx, alreadyExists: true };
  }
  const now = new Date().toISOString();
  const userObj = {
    id: genId('usr'),
    email: email,
    passwordHash: hashPassword(password),
    name: name,
    companyId: data.companyId,
    role: data.role || 'Staff',
    department: data.department || 'General',
    status: 'Active',
    createdAt: now,
    joinedAt: now,
    activeDevice: '',
    activeSessionId: '',
    avatarUrl: ''
  };
  appendRowObj(SHEETS.USERS, userObj);
  const safeUser = Object.assign({}, userObj);
  delete safeUser.passwordHash;
  return { ok: true, user: safeUser };
}

function authRegister(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const name = String(data.name || '').trim();
  const password = String(data.password || '');
  const companyName = String(data.companyName || '').trim();
  const inviteToken = String(data.inviteToken || '').trim();

  if (!email || !email.endsWith('@gmail.com')) {
    return { ok: false, error: 'Please register with a valid @gmail.com address.' };
  }
  if (!name || password.length < 6) {
    return { ok: false, error: 'Name and a password of at least 6 characters are required.' };
  }

  const users = getSheetRows(SHEETS.USERS);
  if (users.some(function(u) { return String(u.email).toLowerCase() === email; })) {
    return { ok: false, error: 'This Gmail is already registered.' };
  }

  const now = new Date().toISOString();
  const verifyCode = String(data.verifyCode || '').trim();
  if (!verifyCode) {
    return { ok: false, error: 'Please enter the 6-digit Gmail confirmation code.' };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(SHEETS.EMAIL_VERIFICATIONS)) {
    const verifs = getSheetRows(SHEETS.EMAIL_VERIFICATIONS);
    const match = verifs.reverse().find(function(v) {
      return String(v.email).toLowerCase() === email && String(v.code) === verifyCode && String(v.used) !== 'true' && v.expiresAt > now;
    });
    if (!match) {
      return { ok: false, error: 'Invalid or expired Gmail confirmation code.' };
    }
    match.used = 'true';
    updateRowObj(SHEETS.EMAIL_VERIFICATIONS, match._row, match);
  }
  let companyId = '';
  let role = 'Staff';
  let department = 'General';

  if (inviteToken) {
    const invites = getSheetRows(SHEETS.INVITES);
    const inv = invites.find(function(i) {
      const emailOk = !i.email || String(i.email).toLowerCase() === email;
      return i.token === inviteToken && i.status === 'Pending' && emailOk;
    });
    if (!inv) {
      return { ok: false, error: 'Invalid or already used invite code.' };
    }
    if (inv.expiresAt && now > inv.expiresAt) {
      inv.status = 'Expired';
      updateRowObj(SHEETS.INVITES, inv._row, inv);
      return { ok: false, error: 'Invite code has expired.' };
    }
    companyId = inv.companyId;
    role = 'Staff';
    department = inv.department || 'Operations';
    inv.status = 'Accepted';
    updateRowObj(SHEETS.INVITES, inv._row, inv);
  } else if (companyName) {
    companyId = genId('comp');
    role = 'Admin';
    department = 'Operations';
    appendRowObj(SHEETS.COMPANIES, {
      id: companyId,
      name: companyName,
      ownerEmail: email,
      createdAt: now
    });
    seedDefaultRoomsForCompany(companyId, name);
  }

  const sessionToken = data.sessionToken || genId('ses');
  const activeDevice = data.deviceInfo || 'Web Browser';
  const user = {
    id: genId('usr'),
    email: email,
    passwordHash: hashPassword(password),
    name: name,
    companyId: companyId,
    role: role,
    department: department,
    status: 'Active',
    activeSessionToken: sessionToken,
    activeDevice: activeDevice,
    createdAt: now
  };
  appendRowObj(SHEETS.USERS, user);

  sendEmailSafe(
    email,
    'Welcome to Small Company Workspace',
    'Hi ' + name + ',\n\nYour Gmail account has been registered.\nRole: ' + role + '\nDepartment: ' + department + '\n\nBest regards,\nSmall Company Workspace'
  );

  delete user.passwordHash;
  user.sessionToken = sessionToken;
  return { ok: true, user: user };
}

function seedDefaultRoomsForCompany(companyId, creatorName) {
  const now = new Date().toISOString();
  const depts = ['General', 'Sales', 'Finance', 'Warehouse', 'Logistics', 'Delivery'];
  depts.forEach(function(dept) {
    appendRowObj(SHEETS.CHAT_ROOMS, {
      id: genId('room'),
      companyId: companyId,
      name: '#' + dept.toLowerCase(),
      type: 'department',
      department: dept,
      membersJson: '[]',
      createdBy: creatorName,
      createdAt: now
    });
  });
}

function authLogin(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const password = String(data.password || '');
  const users = getSheetRows(SHEETS.USERS);
  const hash = hashPassword(password);
  const user = users.find(function(u) {
    return String(u.email).toLowerCase() === email && (u.passwordHash === hash || String(u.passwordHash) === password);
  });
  if (!user) {
    return { ok: false, error: 'Invalid Gmail or password.' };
  }
  if (user.passwordHash !== hash) {
    user.passwordHash = hash;
  }
  const sessionToken = data.sessionToken || genId('ses');
  user.activeSessionToken = sessionToken;
  user.activeDevice = data.deviceInfo || 'Web Browser';
  updateRowObj(SHEETS.USERS, user._row, user);

  if (user.companyId) {
    const rooms = getSheetRows(SHEETS.CHAT_ROOMS).filter(function(r) { return r.companyId === user.companyId; });
    const generalRoom = rooms.find(function(r) { return r.department === 'General' || r.name === '#general'; }) || rooms[0];
    if (generalRoom) {
      const staffId = 'STF-' + String(user.id || '').replace(/^usr_/, '').toUpperCase();
      appendRowObj(SHEETS.MESSAGES, {
        id: genId('msg'),
        companyId: user.companyId,
        roomId: generalRoom.id,
        senderId: 'system',
        senderName: 'System Security',
        senderRole: 'Login Alert',
        text: '🔐 ' + user.name + ' (' + staffId + ' • ' + user.role + ' / ' + user.department + ') logged in from ' + user.activeDevice,
        createdAt: new Date().toISOString()
      });
    }
  }

  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  safeUser.sessionToken = sessionToken;
  return { ok: true, user: safeUser };
}

function updateUser(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet && userSheet.getLastColumn() < HEADERS.Users.length) {
    userSheet.getRange(1, 1, 1, HEADERS.Users.length).setValues([HEADERS.Users]).setFontWeight('bold').setBackground('#f1f5f9');
  }
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === data.userId; });
  if (!user) return { ok: false, error: 'User not found.' };
  const isSelfAvatarOnly = data.actorId === data.userId && data.avatarUrl !== undefined && !data.role && !data.status;
  if (!isSelfAvatarOnly) {
    const actor = users.find(function(u) { return u.id === data.actorId; });
    if (!actor || actor.role !== 'Admin') {
      return { ok: false, error: 'Only Admin can update user roles or details.' };
    }
  }
  if (data.name) user.name = data.name;
  if (data.role) user.role = data.role;
  if (data.department) user.department = data.department;
  if (data.status) user.status = data.status;
  if (data.avatarUrl !== undefined) user.avatarUrl = data.avatarUrl;
  updateRowObj(SHEETS.USERS, user._row, user);
  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  return { ok: true, user: safeUser };
}

function updateProfileAvatar(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet && userSheet.getLastColumn() < HEADERS.Users.length) {
    userSheet.getRange(1, 1, 1, HEADERS.Users.length).setValues([HEADERS.Users]).setFontWeight('bold').setBackground('#f1f5f9');
  }
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === data.userId; });
  if (!user) return { ok: false, error: 'User not found.' };
  user.avatarUrl = data.avatarUrl || '';
  updateRowObj(SHEETS.USERS, user._row, user);
  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  return { ok: true, user: safeUser };
}

function authForgotPassword(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return String(u.email).toLowerCase() === email; });
  if (!user) {
    return { ok: false, error: 'No account found with that Gmail.' };
  }
  const code = String(Math.floor(100000 + Math.random() * 900000));
  const expiresAt = new Date(Date.now() + 15 * 60 * 1000).toISOString();
  appendRowObj(SHEETS.PASSWORD_RESETS, {
    email: email,
    code: code,
    expiresAt: expiresAt,
    used: 'false'
  });
  sendEmailSafe(
    email,
    'Password Reset Code: ' + code,
    'Hi ' + user.name + ',\n\nYour 6-digit password reset code is: ' + code + '\nIt expires in 15 minutes.'
  );
  return { ok: true, message: 'Reset code sent to ' + email };
}

function authResetPassword(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const code = String(data.code || '').trim();
  const newPassword = String(data.newPassword || '');
  if (newPassword.length < 6) {
    return { ok: false, error: 'New password must be at least 6 characters.' };
  }

  const resets = getSheetRows(SHEETS.PASSWORD_RESETS);
  const now = new Date().toISOString();
  const match = resets.reverse().find(function(r) {
    return String(r.email).toLowerCase() === email && String(r.code) === code && String(r.used) !== 'true' && r.expiresAt > now;
  });
  if (!match) {
    return { ok: false, error: 'Invalid or expired reset code.' };
  }

  match.used = 'true';
  updateRowObj(SHEETS.PASSWORD_RESETS, match._row, match);

  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return String(u.email).toLowerCase() === email; });
  if (!user) return { ok: false, error: 'User not found.' };
  user.passwordHash = hashPassword(newPassword);
  updateRowObj(SHEETS.USERS, user._row, user);

  return { ok: true, message: 'Password updated successfully.' };
}

// ==========================================
// 2. COMPANY STATE & INVITES
// ==========================================

function ensureUserLastActiveHeader() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEETS.USERS);
  if (sh && sh.getLastColumn() < HEADERS.Users.length) {
    sh.getRange(1, 1, 1, HEADERS.Users.length).setValues([HEADERS.Users]).setFontWeight('bold').setBackground('#f1f5f9');
  }
}

function checkUserSession(userId, sessionToken) {
  if (!userId || !sessionToken) return { ok: true };
  ensureUserLastActiveHeader();
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === userId; });
  if (user && user.activeSessionToken && user.activeSessionToken !== sessionToken) {
    return {
      ok: false,
      sessionExpired: true,
      error: 'Logged out: your account signed in on another device (' + (user.activeDevice || 'another device') + ').'
    };
  }
  if (user && user._row) {
    const lastMs = new Date(user.lastActiveAt || 0).getTime();
    if (isNaN(lastMs) || (Date.now() - lastMs) > 15000) {
      user.lastActiveAt = new Date().toISOString();
      updateRowObj(SHEETS.USERS, user._row, user);
    }
  }
  return { ok: true };
}

function setUserOffline(data) {
  if (!data || !data.userId) return { ok: true };
  ensureUserLastActiveHeader();
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === data.userId; });
  if (user && user._row && (!data.sessionToken || !user.activeSessionToken || user.activeSessionToken === data.sessionToken)) {
    user.lastActiveAt = '';
    updateRowObj(SHEETS.USERS, user._row, user);
  }
  return { ok: true };
}

function getCompanyState(companyId, userId, sessionToken) {
  const sessionCheck = checkUserSession(userId, sessionToken);
  if (!sessionCheck.ok) return sessionCheck;
  const byComp = function(rows) {
    return rows.filter(function(r) { return r.companyId === companyId; }).map(function(r) {
      const copy = Object.assign({}, r);
      delete copy._row;
      delete copy.passwordHash;
      return copy;
    });
  };
  const companies = getSheetRows(SHEETS.COMPANIES).filter(function(c) { return c.id === companyId; });
  return {
    ok: true,
    company: companies[0] || null,
    users: byComp(getSheetRows(SHEETS.USERS)),
    invites: byComp(getSheetRows(SHEETS.INVITES)),
    chatRooms: byComp(getSheetRows(SHEETS.CHAT_ROOMS)),
    messages: byComp(getSheetRows(SHEETS.MESSAGES)),
    tasks: byComp(getSheetRows(SHEETS.TASKS)),
    approvals: byComp(getSheetRows(SHEETS.APPROVALS)),
    products: byComp(getSheetRows(SHEETS.PRODUCTS)),
    stockMovements: byComp(getSheetRows(SHEETS.STOCK_MOVEMENTS)),
    saleOrders: byComp(getSheetRows(SHEETS.SALE_ORDERS)),
    deliveries: byComp(getSheetRows(SHEETS.DELIVERIES)),
    attendance: byComp(getSheetRows(SHEETS.ATTENDANCE)),
    attendanceSettings: byComp(getSheetRows(SHEETS.ATTENDANCE_SETTINGS))[0] || null
  };
}

function getSectionState(companyId, userId, sessionToken, section) {
  const sessionCheck = checkUserSession(userId, sessionToken);
  if (!sessionCheck.ok) return sessionCheck;
  const byComp = function(rows) {
    return rows.filter(function(r) { return r.companyId === companyId; }).map(function(r) {
      const copy = Object.assign({}, r);
      delete copy._row;
      delete copy.passwordHash;
      return copy;
    });
  };
  const out = { ok: true, section: section };
  if (section === 'chat') {
    out.chatRooms = byComp(getSheetRows(SHEETS.CHAT_ROOMS));
    out.messages = byComp(getSheetRows(SHEETS.MESSAGES));
    out.users = byComp(getSheetRows(SHEETS.USERS));
  } else if (section === 'work') {
    out.tasks = byComp(getSheetRows(SHEETS.TASKS));
  } else if (section === 'approvals') {
    out.approvals = byComp(getSheetRows(SHEETS.APPROVALS));
  } else if (section === 'attendance') {
    out.attendance = byComp(getSheetRows(SHEETS.ATTENDANCE));
    out.attendanceSettings = byComp(getSheetRows(SHEETS.ATTENDANCE_SETTINGS))[0] || null;
    out.approvals = byComp(getSheetRows(SHEETS.APPROVALS));
    out.users = byComp(getSheetRows(SHEETS.USERS));
  } else if (section === 'sale-orders') {
    out.saleOrders = byComp(getSheetRows(SHEETS.SALE_ORDERS));
    out.products = byComp(getSheetRows(SHEETS.PRODUCTS));
    out.users = byComp(getSheetRows(SHEETS.USERS));
  } else if (section === 'products') {
    out.products = byComp(getSheetRows(SHEETS.PRODUCTS));
  } else if (section === 'stock') {
    out.products = byComp(getSheetRows(SHEETS.PRODUCTS));
    out.stockMovements = byComp(getSheetRows(SHEETS.STOCK_MOVEMENTS));
  } else if (section === 'delivery') {
    out.deliveries = byComp(getSheetRows(SHEETS.DELIVERIES));
    out.saleOrders = byComp(getSheetRows(SHEETS.SALE_ORDERS));
  } else if (section === 'company' || section === 'settings') {
    const companies = getSheetRows(SHEETS.COMPANIES).filter(function(c) { return c.id === companyId; });
    out.company = companies[0] || null;
    out.users = byComp(getSheetRows(SHEETS.USERS));
    out.invites = byComp(getSheetRows(SHEETS.INVITES));
    out.attendanceSettings = byComp(getSheetRows(SHEETS.ATTENDANCE_SETTINGS))[0] || null;
  } else {
    return getCompanyState(companyId, userId, sessionToken);
  }
  return out;
}

function createInvite(data) {
  const codeOnly = Boolean(data.codeOnly);
  const email = String(data.email || '').trim().toLowerCase();
  if (!codeOnly && (!email || !email.endsWith('@gmail.com'))) {
    return { ok: false, error: 'Invite email must be a @gmail.com address.' };
  }
  const mins = Number(data.expiresMinutes || 0);
  const expiresAt = mins > 0 ? new Date(Date.now() + mins * 60 * 1000).toISOString() : '';
  const token = 'INV-' + Utilities.getUuid().slice(0, 6).toUpperCase();
  const inv = {
    id: genId('inv'),
    companyId: data.companyId,
    companyName: data.companyName || 'Company',
    email: codeOnly ? '' : email,
    role: 'Staff',
    department: data.department || 'Operations',
    token: token,
    invitedBy: data.invitedBy || 'Admin',
    status: 'Pending',
    expiresAt: expiresAt,
    createdAt: new Date().toISOString()
  };
  appendRowObj(SHEETS.INVITES, inv);
  if (!codeOnly && email) {
    sendEmailSafe(
      email,
      'Invitation to join ' + inv.companyName,
      'Hi,\n\n' + inv.invitedBy + ' invited you to join ' + inv.companyName + ' (' + inv.department + ').\n\nUse Invite Code: ' + token
    );
  }
  return { ok: true, invite: inv };
}

function ensureCompanyInSheet(data) {
  const comp = data.company;
  const usr = data.user;
  if (!comp || !comp.id) return { ok: false, error: 'Missing company data.' };

  const companies = getSheetRows(SHEETS.COMPANIES);
  if (!companies.some(function(c) { return c.id === comp.id; })) {
    appendRowObj(SHEETS.COMPANIES, {
      id: comp.id,
      name: comp.name,
      ownerEmail: comp.ownerEmail || (usr ? usr.email : ''),
      createdAt: comp.createdAt || new Date().toISOString()
    });
    seedDefaultRoomsForCompany(comp.id, usr ? usr.name : 'Admin');
  }

  if (usr && usr.id) {
    const users = getSheetRows(SHEETS.USERS);
    if (!users.some(function(u) { return u.id === usr.id || String(u.email).toLowerCase() === String(usr.email).toLowerCase(); })) {
      appendRowObj(SHEETS.USERS, {
        id: usr.id,
        email: usr.email,
        passwordHash: hashPassword(usr.passwordHash || '123456'),
        name: usr.name,
        companyId: comp.id,
        role: usr.role || 'Admin',
        department: usr.department || 'Operations',
        status: usr.status || 'Active',
        createdAt: usr.createdAt || new Date().toISOString()
      });
    }
  }
  return { ok: true };
}

function createCompany(data) {
  const name = String(data.companyName || '').trim();
  if (!name) return { ok: false, error: 'Company name is required.' };
  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === data.userId; });
  if (!user) return { ok: false, error: 'User not found.' };

  const now = new Date().toISOString();
  const companyId = genId('comp');
  const company = {
    id: companyId,
    name: name,
    ownerEmail: user.email,
    createdAt: now
  };
  appendRowObj(SHEETS.COMPANIES, company);
  seedDefaultRoomsForCompany(companyId, user.name);

  user.companyId = companyId;
  user.role = 'Admin';
  user.department = 'Operations';
  updateRowObj(SHEETS.USERS, user._row, user);

  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  return { ok: true, company: company, user: safeUser };
}

function acceptInvite(data) {
  const token = String(data.token || '').trim().toUpperCase();
  const invites = getSheetRows(SHEETS.INVITES);
  const inv = invites.find(function(i) { return i.token === token && i.status === 'Pending'; });
  if (!inv) return { ok: false, error: 'Invite code not found or already used.' };
  if (inv.expiresAt && new Date().toISOString() > inv.expiresAt) {
    inv.status = 'Expired';
    updateRowObj(SHEETS.INVITES, inv._row, inv);
    return { ok: false, error: 'Invite code has expired.' };
  }

  const users = getSheetRows(SHEETS.USERS);
  const user = users.find(function(u) { return u.id === data.userId; });
  if (!user) return { ok: false, error: 'User not found.' };

  user.companyId = inv.companyId;
  user.role = 'Staff';
  user.department = inv.department || 'Operations';
  updateRowObj(SHEETS.USERS, user._row, user);

  inv.status = 'Accepted';
  updateRowObj(SHEETS.INVITES, inv._row, inv);

  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  return { ok: true, user: safeUser };
}

function updateUser(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet && userSheet.getLastColumn() < HEADERS.Users.length) {
    userSheet.getRange(1, 1, 1, HEADERS.Users.length).setValues([HEADERS.Users]).setFontWeight('bold').setBackground('#f1f5f9');
  }
  const users = getSheetRows(SHEETS.USERS);
  const actor = users.find(function(u) { return u.id === data.actorId; });
  if (!actor || actor.role !== 'Admin') {
    return { ok: false, error: 'Only Admin can update user roles or details.' };
  }
  const user = users.find(function(u) { return u.id === data.userId; });
  if (!user) return { ok: false, error: 'User not found.' };
  if (data.name) user.name = data.name;
  if (data.role) user.role = data.role;
  if (data.department) user.department = data.department;
  if (data.status) user.status = data.status;
  updateRowObj(SHEETS.USERS, user._row, user);
  const safeUser = Object.assign({}, user);
  delete safeUser.passwordHash;
  delete safeUser._row;
  return { ok: true, user: safeUser };
}

// ==========================================
// 3. CHAT (PERSONAL, GROUP, DEPARTMENT)
// ==========================================

function uploadChatMedia(data) {
  try {
    const base64 = String(data.base64Data || '').replace(/^data:.*?;base64,/, '');
    if (!base64) return { ok: false, error: 'Empty media data.' };
    const mimeType = data.mimeType || 'application/octet-stream';
    const fileName = data.fileName || ('chat_' + Date.now());
    const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, fileName);

    let folder = null;
    if (data.folderId) {
      try { folder = DriveApp.getFolderById(data.folderId); } catch (e) {}
    }
    if (!folder) {
      const existing = DriveApp.getFoldersByName('Small Company Chat Media');
      folder = existing.hasNext() ? existing.next() : DriveApp.createFolder('Small Company Chat Media');
    }

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileId = file.getId();
    return {
      ok: true,
      fileId: fileId,
      imageUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000',
      downloadUrl: 'https://drive.google.com/uc?export=download&confirm=t&id=' + fileId,
      previewUrl: 'https://drive.google.com/file/d/' + fileId + '/preview'
    };
  } catch (err) {
    return { ok: false, error: 'Drive upload failed: ' + err.message };
  }
}

function getDriveFile(data) {
  try {
    const fileId = String(data.fileId || '').trim();
    if (!fileId) return { ok: false, error: 'Missing fileId' };
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const b64 = Utilities.base64Encode(blob.getBytes());
    const mime = blob.getContentType() || 'audio/webm';
    return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64 };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function createChatRoom(data) {
  const room = {
    id: genId('room'),
    companyId: data.companyId,
    name: data.name,
    type: data.type || 'group', // personal | group | department
    department: data.department || '',
    membersJson: JSON.stringify(data.members || []),
    createdBy: data.createdBy || '',
    createdAt: new Date().toISOString()
  };
  appendRowObj(SHEETS.CHAT_ROOMS, room);
  return { ok: true, room: room };
}

function ensureMessageSeenHeader() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEETS.MESSAGES);
  if (sh && sh.getLastColumn() < HEADERS.Messages.length) {
    sh.getRange(1, 1, 1, HEADERS.Messages.length).setValues([HEADERS.Messages]).setFontWeight('bold').setBackground('#f1f5f9');
  }
}

function sendMessage(data) {
  ensureMessageSeenHeader();
  const msg = {
    id: genId('msg'),
    companyId: data.companyId,
    roomId: data.roomId,
    senderId: data.senderId,
    senderName: data.senderName,
    senderRole: data.senderRole || '',
    text: data.text,
    seenByJson: '[]',
    createdAt: new Date().toISOString()
  };
  appendRowObj(SHEETS.MESSAGES, msg);
  return { ok: true, message: msg };
}

function markMessagesSeen(data) {
  ensureMessageSeenHeader();
  const rows = getSheetRows(SHEETS.MESSAGES);
  const now = new Date().toISOString();
  const updatedIds = [];
  rows.forEach(function(m) {
    if (m.companyId === data.companyId && m.roomId === data.roomId && m.senderId !== data.userId && m.senderId !== 'system') {
      let seen = [];
      try { seen = JSON.parse(m.seenByJson || '[]'); } catch (e) { seen = []; }
      if (!seen.some(function(s) { return s.userId === data.userId; })) {
        seen.push({ userId: data.userId, name: data.userName || 'User', at: now });
        m.seenByJson = JSON.stringify(seen);
        updateRowObj(SHEETS.MESSAGES, m._row, m);
        updatedIds.push(m.id);
      }
    }
  });
  return { ok: true, updatedIds: updatedIds, seenAt: now };
}

function deleteMessages(data) {
  ensureMessageSeenHeader();
  const ids = data.messageIds || (data.messageId ? [data.messageId] : []);
  if (!ids.length) return { ok: false, error: 'No messages specified.' };
  const rows = getSheetRows(SHEETS.MESSAGES);
  const nowMs = Date.now();
  const maxAgeMs = 24 * 60 * 60 * 1000;
  const deletedIds = [];
  let expiredCount = 0;

  rows.forEach(function(m) {
    if (m.companyId === data.companyId && ids.indexOf(m.id) !== -1 && m.senderId === data.userId && m.senderId !== 'system' && String(m.text || '') !== '__DELETED__') {
      const createdMs = new Date(m.createdAt).getTime();
      if (!isNaN(createdMs) && (nowMs - createdMs) <= maxAgeMs) {
        m.text = '__DELETED__';
        updateRowObj(SHEETS.MESSAGES, m._row, m);
        deletedIds.push(m.id);
      } else {
        expiredCount++;
      }
    }
  });

  if (deletedIds.length === 0 && expiredCount > 0) {
    return { ok: false, error: 'Messages older than 24 hours cannot be deleted.' };
  }
  return { ok: true, deletedIds: deletedIds };
}

function forwardMessages(data) {
  ensureMessageSeenHeader();
  const ids = data.messageIds || [];
  if (!ids.length || !data.targetRoomId) return { ok: false, error: 'Missing target room or messages.' };
  const rows = getSheetRows(SHEETS.MESSAGES);
  const created = [];
  ids.forEach(function(id) {
    const src = rows.find(function(m) { return m.companyId === data.companyId && m.id === id; });
    if (src && src.senderId !== 'system' && String(src.text || '') !== '__DELETED__') {
      const msg = {
        id: genId('msg'),
        companyId: data.companyId,
        roomId: data.targetRoomId,
        senderId: data.senderId,
        senderName: data.senderName,
        senderRole: data.senderRole || '',
        text: src.text,
        seenByJson: '[]',
        createdAt: new Date().toISOString()
      };
      appendRowObj(SHEETS.MESSAGES, msg);
      created.push(msg);
    }
  });
  return { ok: true, messages: created };
}

// ==========================================
// 4. WORK (PENDING & TASK WORK)
// ==========================================

function createTask(data) {
  const task = {
    id: genId('tsk'),
    companyId: data.companyId,
    title: data.title,
    description: data.description || '',
    assigneeId: data.assigneeId || '',
    assigneeName: data.assigneeName || 'Unassigned',
    department: data.department || 'Operations',
    priority: data.priority || 'Medium',
    status: data.status || 'Pending',
    dueDate: data.dueDate || '',
    createdBy: data.createdBy || '',
    createdAt: new Date().toISOString()
  };
  appendRowObj(SHEETS.TASKS, task);
  return { ok: true, task: task };
}

function updateTaskStatus(data) {
  const tasks = getSheetRows(SHEETS.TASKS);
  const task = tasks.find(function(t) { return t.id === data.taskId; });
  if (!task) return { ok: false, error: 'Task not found.' };
  task.status = data.status;
  updateRowObj(SHEETS.TASKS, task._row, task);
  return { ok: true, task: task };
}

// ==========================================
// 5. APPROVALS
// ==========================================

function createApproval(data) {
  const now = new Date().toISOString();
  const app = {
    id: genId('apr'),
    companyId: data.companyId,
    type: data.type || 'Expense',
    title: data.title,
    amount: Number(data.amount || 0),
    description: data.description || '',
    requesterId: data.requesterId,
    requesterName: data.requesterName,
    approverId: data.approverId || '',
    approverName: data.approverName || 'Manager',
    status: 'Pending',
    comment: '',
    createdAt: now,
    updatedAt: now
  };
  appendRowObj(SHEETS.APPROVALS, app);
  return { ok: true, approval: app };
}

function ensureAttendanceSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [SHEETS.ATTENDANCE, SHEETS.ATTENDANCE_SETTINGS].forEach(function(name) {
    if (!ss.getSheetByName(name)) {
      const sh = ss.insertSheet(name);
      sh.appendRow(HEADERS[name]);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold').setBackground('#f1f5f9');
      sh.setFrozenRows(1);
    }
  });
}

function checkInOut(data) {
  ensureAttendanceSheets();
  const rows = getSheetRows(SHEETS.ATTENDANCE);
  const tz = Session.getScriptTimeZone() || 'UTC';
  const today = data.date || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const nowTime = data.time || new Date().toISOString();
  const isSameDay = function(val) {
    if (!val) return false;
    var s = String(val).trim();
    if (s === today) return true;
    try { return Utilities.formatDate(new Date(val), tz, 'yyyy-MM-dd') === today; } catch (e) { return false; }
  };
  let openTodayRec = null;
  let anyOpenRec = null;
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (String(r.companyId) === String(data.companyId) && String(r.userId) === String(data.userId) && r.checkInTime && !r.checkOutTime) {
      if (!anyOpenRec) anyOpenRec = r;
      if (isSameDay(r.date) || isSameDay(r.checkInTime)) {
        openTodayRec = r;
        break;
      }
    }
  }
  let rec = data.mode === 'OUT' ? (openTodayRec || anyOpenRec) : openTodayRec;

  if (data.mode === 'IN') {
    if (rec && rec.checkInTime && !rec.checkOutTime) {
      return { ok: false, error: 'Already checked in. Please check out first.' };
    }
    rec = {
      id: genId('att'),
      companyId: data.companyId,
      userId: data.userId,
      userName: data.userName || '',
      staffId: data.staffId || '',
      date: today,
      checkInTime: nowTime,
      checkInLat: data.lat || '',
      checkInLng: data.lng || '',
      checkOutTime: '',
      checkOutLat: '',
      checkOutLng: '',
      status: data.status || 'On Time',
      note: data.note || '',
      createdAt: new Date().toISOString()
    };
    appendRowObj(SHEETS.ATTENDANCE, rec);
    return { ok: true, record: rec };
  } else {
    if (!rec) return { ok: false, error: 'Please check in first today.' };
    if (rec.checkOutTime) return { ok: false, error: 'Already checked out today.' };
    rec.checkOutTime = nowTime;
    rec.checkOutLat = data.lat || '';
    rec.checkOutLng = data.lng || '';
    if (data.note) rec.note = (rec.note ? rec.note + ' | ' : '') + data.note;
    updateRowObj(SHEETS.ATTENDANCE, rec._row, rec);
    const safe = Object.assign({}, rec);
    delete safe._row;
    return { ok: true, record: safe };
  }
}

function saveAttendanceSettings(data) {
  ensureAttendanceSheets();
  const rows = getSheetRows(SHEETS.ATTENDANCE_SETTINGS);
  const existing = rows.find(function(r) { return r.companyId === data.companyId; });
  const obj = {
    companyId: data.companyId,
    zoneLat: data.zoneLat || '',
    zoneLng: data.zoneLng || '',
    zoneRadius: Number(data.zoneRadius || 100),
    workStart: data.workStart || '08:00',
    workEnd: data.workEnd || '17:00',
    graceMinutes: Number(data.graceMinutes || 15),
    workDaysJson: JSON.stringify(data.workDays || ['Mon','Tue','Wed','Thu','Fri']),
    holidaysJson: JSON.stringify(data.holidays || []),
    updatedAt: new Date().toISOString()
  };
  if (existing) {
    updateRowObj(SHEETS.ATTENDANCE_SETTINGS, existing._row, obj);
  } else {
    appendRowObj(SHEETS.ATTENDANCE_SETTINGS, obj);
  }
  return { ok: true, settings: obj };
}

function decideApproval(data) {
  const rows = getSheetRows(SHEETS.APPROVALS);
  const app = rows.find(function(a) { return a.id === data.approvalId; });
  if (!app) return { ok: false, error: 'Approval not found.' };
  app.status = data.decision; // Approved | Rejected
  app.comment = data.comment || '';
  app.updatedAt = new Date().toISOString();
  updateRowObj(SHEETS.APPROVALS, app._row, app);
  return { ok: true, approval: app };
}

// ==========================================
// 6 & 8. PRODUCT & STOCK CONTROLLER
// ==========================================

function saveProduct(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.PRODUCTS);
  if (sheet) {
    const hdrs = HEADERS.Products;
    if (sheet.getLastColumn() < hdrs.length) {
      sheet.getRange(1, 1, 1, hdrs.length).setValues([hdrs]);
    }
  }
  const products = getSheetRows(SHEETS.PRODUCTS);
  const existing = data.id ? products.find(function(p) { return p.id === data.id; }) : null;
  const now = new Date().toISOString();
  if (existing) {
    existing.sku = data.sku;
    existing.name = data.name;
    existing.category = data.category;
    existing.unit = data.unit;
    existing.price = Number(data.price || 0);
    existing.cost = Number(data.cost || 0);
    existing.reorderLevel = Number(data.reorderLevel || 5);
    existing.status = data.status || 'Active';
    existing.cartonSize = data.cartonSize !== undefined ? data.cartonSize : (existing.cartonSize || '');
    existing.imageUrl = data.imageUrl !== undefined ? data.imageUrl : (existing.imageUrl || '');
    existing.stockInDate = data.stockInDate !== undefined ? data.stockInDate : (existing.stockInDate || '');
    existing.expiryDate = data.expiryDate !== undefined ? data.expiryDate : (existing.expiryDate || '');
    existing.warehouse = data.warehouse !== undefined ? data.warehouse : (existing.warehouse || '');
    existing.location = data.location !== undefined ? data.location : (existing.location || '');
    existing.updatedAt = now;
    updateRowObj(SHEETS.PRODUCTS, existing._row, existing);
    return { ok: true, product: existing };
  }
  const prod = {
    id: genId('prd'),
    companyId: data.companyId,
    sku: data.sku,
    name: data.name,
    category: data.category || 'General',
    unit: data.unit || 'pcs',
    price: Number(data.price || 0),
    cost: Number(data.cost || 0),
    stock: Number(data.stock || 0),
    reorderLevel: Number(data.reorderLevel || 5),
    status: data.status || 'Active',
    updatedAt: now,
    cartonSize: data.cartonSize || '',
    imageUrl: data.imageUrl || '',
    stockInDate: data.stockInDate || now.slice(0, 10),
    expiryDate: data.expiryDate || '',
    warehouse: data.warehouse || '',
    location: data.location || ''
  };
  appendRowObj(SHEETS.PRODUCTS, prod);
  if (Number(prod.stock) > 0) {
    appendRowObj(SHEETS.STOCK_MOVEMENTS, {
      id: genId('stk'),
      companyId: data.companyId,
      productId: prod.id,
      productName: prod.name,
      type: 'IN',
      qty: Number(prod.stock),
      previousStock: 0,
      newStock: Number(prod.stock),
      reason: 'Opening Stock (' + prod.stockInDate + ')',
      referenceId: '',
      actorName: data.actorName || 'System',
      createdAt: now
    });
  }
  return { ok: true, product: prod };
}

function recordStockMovement(data) {
  const products = getSheetRows(SHEETS.PRODUCTS);
  const prod = products.find(function(p) { return p.id === data.productId; });
  if (!prod) return { ok: false, error: 'Product not found.' };

  const qty = Number(data.qty || 0);
  const prev = Number(prod.stock || 0);
  let next = prev;
  if (data.type === 'IN') next = prev + qty;
  else if (data.type === 'OUT') next = Math.max(0, prev - qty);
  else if (data.type === 'ADJUST') next = qty;

  prod.stock = next;
  prod.updatedAt = new Date().toISOString();
  updateRowObj(SHEETS.PRODUCTS, prod._row, prod);

  const mv = {
    id: genId('stk'),
    companyId: data.companyId,
    productId: prod.id,
    productName: prod.name,
    type: data.type,
    qty: qty,
    previousStock: prev,
    newStock: next,
    reason: data.reason || '',
    referenceId: data.referenceId || '',
    actorName: data.actorName || '',
    createdAt: new Date().toISOString()
  };
  appendRowObj(SHEETS.STOCK_MOVEMENTS, mv);
  return { ok: true, product: prod, movement: mv };
}

// ==========================================
// 7 & 9. SALE ORDER PIPELINE & DELIVERY POD
// ==========================================

function createSaleOrder(data) {
  const now = new Date().toISOString();
  const orderNo = 'SO-' + String(Math.floor(10000 + Math.random() * 90000));
  const items = data.items || [];
  const total = items.reduce(function(sum, it) { return sum + (Number(it.qty) * Number(it.price)); }, 0);

  const order = {
    id: genId('ord'),
    companyId: data.companyId,
    orderNo: orderNo,
    customerName: data.customerName,
    customerPhone: data.customerPhone || '',
    customerAddress: data.customerAddress || '',
    itemsJson: JSON.stringify(items),
    totalAmount: total,
    stage: 'AccountCheck', // SaleStart -> AccountCheck -> WarehouseCheck -> LogisticsRoute -> DeliveryStart -> POD
    stageHistoryJson: JSON.stringify([{
      stage: 'SaleStart',
      actor: data.createdBy || 'Sales',
      note: 'Order created',
      at: now
    }]),
    routeInfo: '',
    driverId: '',
    driverName: '',
    podJson: '{}',
    createdBy: data.createdBy || 'Sales',
    createdAt: now,
    updatedAt: now
  };
  appendRowObj(SHEETS.SALE_ORDERS, order);
  return { ok: true, order: order };
}

function advanceSaleOrder(data) {
  const orders = getSheetRows(SHEETS.SALE_ORDERS);
  const order = orders.find(function(o) { return o.id === data.orderId; });
  if (!order) return { ok: false, error: 'Sale order not found.' };

  const now = new Date().toISOString();
  const history = JSON.parse(order.stageHistoryJson || '[]');
  history.push({
    stage: data.completedStage || order.stage,
    actor: data.actorName || '',
    note: data.note || '',
    at: now
  });

  order.stage = data.nextStage;
  order.stageHistoryJson = JSON.stringify(history);
  if (data.routeInfo) order.routeInfo = data.routeInfo;
  if (data.driverId) order.driverId = data.driverId;
  if (data.driverName) order.driverName = data.driverName;
  if (data.pod) order.podJson = JSON.stringify(data.pod);
  order.updatedAt = now;

  // Deduct stock when Warehouse confirms stock check
  if (data.completedStage === 'WarehouseCheck' && data.deductStock) {
    const items = JSON.parse(order.itemsJson || '[]');
    items.forEach(function(it) {
      recordStockMovement({
        companyId: order.companyId,
        productId: it.productId,
        type: 'OUT',
        qty: it.qty,
        reason: 'Sale Order ' + order.orderNo,
        referenceId: order.id,
        actorName: data.actorName || 'Warehouse'
      });
    });
  }

  // Create or update Delivery record when Logistics assigns route or Delivery starts
  if (data.nextStage === 'DeliveryStart' || data.nextStage === 'POD' || data.nextStage === 'Completed') {
    upsertDeliveryFromOrder(order, data);
  }

  updateRowObj(SHEETS.SALE_ORDERS, order._row, order);
  return { ok: true, order: order };
}

function upsertDeliveryFromOrder(order, data) {
  const deliveries = getSheetRows(SHEETS.DELIVERIES);
  const existing = deliveries.find(function(d) { return d.orderId === order.id; });
  const now = new Date().toISOString();
  const statusMap = {
    DeliveryStart: 'Assigned',
    POD: 'In Transit',
    Completed: 'Delivered'
  };
  if (existing) {
    existing.routeInfo = order.routeInfo;
    existing.driverId = order.driverId;
    existing.driverName = order.driverName;
    existing.status = statusMap[order.stage] || existing.status;
    if (order.stage === 'POD' && !existing.startedAt) existing.startedAt = now;
    if (order.stage === 'Completed') {
      existing.completedAt = now;
      if (data.pod) {
        existing.podRecipient = data.pod.recipient || '';
        existing.podNotes = data.pod.notes || '';
        existing.podSignature = data.pod.signature || '';
      }
    }
    existing.updatedAt = now;
    updateRowObj(SHEETS.DELIVERIES, existing._row, existing);
  } else {
    appendRowObj(SHEETS.DELIVERIES, {
      id: genId('del'),
      companyId: order.companyId,
      orderId: order.id,
      orderNo: order.orderNo,
      customerName: order.customerName,
      customerPhone: order.customerPhone,
      customerAddress: order.customerAddress,
      routeInfo: order.routeInfo,
      driverId: order.driverId,
      driverName: order.driverName,
      status: statusMap[order.stage] || 'Assigned',
      startedAt: '',
      completedAt: '',
      podRecipient: '',
      podNotes: '',
      podSignature: '',
      updatedAt: now
    });
  }
}

function updateDelivery(data) {
  const deliveries = getSheetRows(SHEETS.DELIVERIES);
  const del = deliveries.find(function(d) { return d.id === data.deliveryId; });
  if (!del) return { ok: false, error: 'Delivery not found.' };
  const now = new Date().toISOString();
  del.status = data.status;
  if (data.status === 'In Transit') del.startedAt = now;
  if (data.status === 'Delivered') {
    del.completedAt = now;
    del.podRecipient = data.podRecipient || '';
    del.podNotes = data.podNotes || '';
    del.podSignature = data.podSignature || '';
  }
  del.updatedAt = now;
  updateRowObj(SHEETS.DELIVERIES, del._row, del);
  return { ok: true, delivery: del };
}
