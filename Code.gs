/**
 * ============================================================================
 *  FLEET OUTSTANDING TRACKER — Backend (Google Apps Script) v3
 *  Untuk: Tim Port Captain MBP Terminal
 *  Storage: Google Sheets
 *  Auth: Email + Password (hash SHA-256) + Session Token
 *  Roles: admin (kelola user & kategori) | operation (port captain: input data, beri order)
 *         | staff (staf shift: input data, kerjakan tugas shift)
 * ============================================================================
 */

// === KONFIGURASI ===
// Nilai rahasia disimpan di Script Properties (Apps Script → Project Settings → Script Properties):
//   SHEET_ID       — ID spreadsheet penyimpanan
//   PASSWORD_SALT  — salt untuk hash password (jangan diubah setelah ada user, hash lama jadi tidak valid)
//   ADMIN_EMAILS   — email admin untuk bootstrap pertama kali, dipisah koma
const SHEET_NAME = 'DashboardTerminal';
const LOG_SHEET_NAME = 'Dashboard';
const USERS_SHEET_NAME = 'Users';
const SESSIONS_SHEET_NAME = 'Sessions';
const CONFIG_SHEET_NAME = 'Config';
const PLANNING_SHEET_NAME = 'Planning';
const TASKS_SHEET_NAME = 'Tasks';
const TEMPLATES_SHEET_NAME = 'TaskTemplates';
const HANDOVERS_SHEET_NAME = 'Handovers';
const VALID_ROLES = ['admin', 'operation', 'staff'];

const SESSION_DAYS = 7;

function getProp_(key) {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  if (!value) {
    throw new Error('Script Property ' + key + ' belum di-set. Buka Apps Script → Project Settings → Script Properties.');
  }
  return value;
}

function openSS_() {
  return SpreadsheetApp.openById(getProp_('SHEET_ID'));
}

function getAdminEmails_() {
  return getProp_('ADMIN_EMAILS')
    .split(',')
    .map(e => e.toLowerCase().trim())
    .filter(e => e);
}

const DEFAULT_CATEGORIES = ['Plan MTC', 'Plan Docking', 'Update Perbaikan', 'Insiden', 'Isu Operasional', 'Plan Bunker', 'Lainnya'];

// === ENTRY POINT WEB APP ===

function doGet(e) {
  initUsersSheet();
  initConfigSheet();

  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('Fleet Outstanding Tracker')
    .setFaviconUrl('https://operationtaboneo-stack.github.io/Terminal-outstanding/favicon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// === HASH HELPER ===

function hashPassword(password) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    password + getProp_('PASSWORD_SALT')
  );
  return raw.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function generateToken() {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let token = '';
  for (let i = 0; i < 40; i++) {
    token += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return token + '_' + new Date().getTime();
}

// === CONFIG SHEET (Kategori & settings) ===

function initConfigSheet() {
  const ss = openSS_();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
    sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
    sheet.appendRow(['Categories', DEFAULT_CATEGORIES.join(',')]);
    sheet.hideSheet();
  }
  return sheet;
}

function getCategories() {
  const sheet = initConfigSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'Categories' && data[i][1]) {
      return String(data[i][1]).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
    }
  }
  return DEFAULT_CATEGORIES.slice();
}

function saveCategories(adminEmail, adminToken, categories) {
  if (!verifyToken(adminEmail, adminToken)) throw new Error('Session tidak valid. Login ulang.');
  if (!isAdmin(adminEmail)) throw new Error('Hanya admin yang bisa mengubah kategori');
  if (!Array.isArray(categories) || categories.length === 0) throw new Error('Minimal satu kategori harus ada');

  const cleanCats = categories.map(function(c) { return String(c).trim(); }).filter(Boolean);
  if (cleanCats.length === 0) throw new Error('Kategori tidak boleh kosong');

  const sheet = initConfigSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'Categories') {
      sheet.getRange(i + 1, 2).setValue(cleanCats.join(','));
      return { success: true, categories: cleanCats };
    }
  }
  sheet.appendRow(['Categories', cleanCats.join(',')]);
  return { success: true, categories: cleanCats };
}

// === DAFTAR VESSEL (dikelola admin & operation; satu nama per baris di Config) ===

function getVessels() {
  const data = initConfigSheet().getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'Vessels') {
      return String(data[i][1] || '').split('\n').map(function(s) { return s.trim(); }).filter(Boolean);
    }
  }
  return [];
}

function saveVessels(userEmail, userToken, vessels) {
  const userRow = requireSession_(userEmail, userToken);
  if (!canManageTasks_(userRow)) throw new Error('Hanya admin dan operation yang bisa mengubah daftar vessel');
  if (!Array.isArray(vessels)) throw new Error('Daftar vessel tidak valid');

  const seen = {};
  const clean = vessels.map(function(v) { return String(v).replace(/\s+/g, ' ').trim(); }).filter(function(v) {
    const key = v.toLowerCase();
    if (!v || seen[key]) return false;
    seen[key] = true;
    return true;
  }).sort(function(a, b) { return a.localeCompare(b); });

  return withLock_(function() {
    const sheet = initConfigSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'Vessels') {
        sheet.getRange(i + 1, 2).setValue(clean.join('\n'));
        return { success: true, vessels: clean };
      }
    }
    sheet.appendRow(['Vessels', clean.join('\n')]);
    return { success: true, vessels: clean };
  });
}

// === USERS SHEET MANAGEMENT ===

function initUsersSheet() {
  const ss = openSS_();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.getRange(1, 1, 1, 5).setValues([['Email', 'PasswordHash', 'CreatedAt', 'LastLogin', 'Role']]);
    sheet.getRange(1, 1, 1, 5)
      .setFontWeight('bold')
      .setBackground('#1F4E79')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    sheet.protect().setDescription('User credentials - admin only').setWarningOnly(true);
  }

  let sessSheet = ss.getSheetByName(SESSIONS_SHEET_NAME);
  if (!sessSheet) {
    sessSheet = ss.insertSheet(SESSIONS_SHEET_NAME);
    sessSheet.getRange(1, 1, 1, 3).setValues([['Token', 'Email', 'ExpiresAt']]);
    sessSheet.getRange(1, 1, 1, 3)
      .setFontWeight('bold')
      .setBackground('#1F4E79')
      .setFontColor('#FFFFFF');
    sessSheet.setFrozenRows(1);
    sessSheet.hideSheet();
  }

  return sheet;
}

function getUserRow(email) {
  const sheet = initUsersSheet();
  const data = sheet.getDataRange().getValues();
  const cleanEmail = email.toLowerCase().trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase().trim() === cleanEmail) {
      // Backward compat: jika Role belum ada, cek ADMIN_EMAILS
      const role = data[i][4] || (getAdminEmails_().indexOf(cleanEmail) !== -1 ? 'admin' : 'operation');
      return { rowNumber: i + 1, email: data[i][0], hash: data[i][1], role: role };
    }
  }
  return null;
}

function isAdmin(email) {
  if (!email) return false;
  const row = getUserRow(email.toLowerCase().trim());
  if (!row) return false;
  return row.role === 'admin';
}

// === API: BOOTSTRAP ADMIN PERTAMA ===
// Hanya bisa dipanggil jika belum ada user sama sekali

function bootstrapFirstAdmin(email, password) {
  const sheet = initUsersSheet();
  const data = sheet.getDataRange().getValues();

  if (data.length > 1) {
    throw new Error('Sudah ada user terdaftar. Bootstrap hanya untuk pertama kali.');
  }

  const cleanEmail = email.toLowerCase().trim();
  if (getAdminEmails_().indexOf(cleanEmail) === -1) {
    throw new Error('Email ini bukan admin. Edit Script Property ADMIN_EMAILS.');
  }
  if (!password || password.length < 6) {
    throw new Error('Password minimal 6 karakter');
  }

  const hash = hashPassword(password);
  sheet.appendRow([cleanEmail, hash, new Date(), '', 'admin']);

  return { success: true, email: cleanEmail };
}

// === API: REGISTER (admin only) ===

function registerUser(adminEmail, adminToken, newEmail, newPassword, role) {
  if (!verifyToken(adminEmail, adminToken)) {
    throw new Error('Session tidak valid. Login ulang.');
  }
  if (!isAdmin(adminEmail)) {
    throw new Error('Hanya admin yang bisa register user baru');
  }
  if (!newEmail || !newPassword) {
    throw new Error('Email dan password wajib diisi');
  }
  if (newPassword.length < 6) {
    throw new Error('Password minimal 6 karakter');
  }

  const userRole = (role && VALID_ROLES.indexOf(role) !== -1) ? role : 'operation';

  const cleanEmail = newEmail.toLowerCase().trim();
  const existing = getUserRow(cleanEmail);
  if (existing) {
    throw new Error('Email ' + cleanEmail + ' sudah terdaftar');
  }

  const sheet = initUsersSheet();
  const hash = hashPassword(newPassword);
  sheet.appendRow([cleanEmail, hash, new Date(), '', userRole]);

  return { success: true, email: cleanEmail, role: userRole };
}

// === API: SET USER ROLE (admin only) ===

function setUserRole(adminEmail, adminToken, targetEmail, newRole) {
  if (!verifyToken(adminEmail, adminToken)) throw new Error('Session tidak valid. Login ulang.');
  if (!isAdmin(adminEmail)) throw new Error('Hanya admin yang bisa mengubah role');

  if (VALID_ROLES.indexOf(newRole) === -1) throw new Error('Role tidak valid');

  const cleanTarget = targetEmail.toLowerCase().trim();
  if (cleanTarget === adminEmail.toLowerCase().trim()) {
    throw new Error('Tidak bisa mengubah role sendiri');
  }

  const user = getUserRow(cleanTarget);
  if (!user) throw new Error('User tidak ditemukan');

  const sheet = initUsersSheet();
  sheet.getRange(user.rowNumber, 5).setValue(newRole);
  return { success: true, role: newRole };
}

// === API: LOGIN ===

function login(email, password) {
  if (!email || !password) {
    return { success: false, message: 'Email dan password wajib diisi' };
  }

  const cleanEmail = email.toLowerCase().trim();
  const user = getUserRow(cleanEmail);

  if (!user) {
    return { success: false, message: 'Email tidak terdaftar. Hubungi admin.' };
  }

  const hash = hashPassword(password);
  if (hash !== user.hash) {
    return { success: false, message: 'Password salah' };
  }

  const sheet = initUsersSheet();
  sheet.getRange(user.rowNumber, 4).setValue(new Date());

  const token = generateToken();
  const expiresAt = new Date();
  expiresAt.setDate(expiresAt.getDate() + SESSION_DAYS);

  const ss = openSS_();
  const sessSheet = ss.getSheetByName(SESSIONS_SHEET_NAME);
  sessSheet.appendRow([token, cleanEmail, expiresAt]);

  cleanupExpiredSessions();

  return {
    success: true,
    email: cleanEmail,
    name: cleanEmail.split('@')[0],
    token: token,
    role: user.role,
    isAdmin: user.role === 'admin'
  };
}

// === API: LOGOUT ===

function logout(email, token) {
  try {
    const ss = openSS_();
    const sessSheet = ss.getSheetByName(SESSIONS_SHEET_NAME);
    const data = sessSheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] === token) {
        sessSheet.deleteRow(i + 1);
        break;
      }
    }
  } catch (e) {}
  return { success: true };
}

// === SESSION VERIFICATION ===

function verifyToken(email, token) {
  if (!email || !token) return false;
  try {
    const ss = openSS_();
    const sessSheet = ss.getSheetByName(SESSIONS_SHEET_NAME);
    const data = sessSheet.getDataRange().getValues();
    const cleanEmail = email.toLowerCase().trim();
    const now = new Date();

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === token && String(data[i][1]).toLowerCase().trim() === cleanEmail) {
        const expiresAt = new Date(data[i][2]);
        if (expiresAt > now) return true;
        return false;
      }
    }
  } catch (e) {}
  return false;
}

function cleanupExpiredSessions() {
  try {
    const ss = openSS_();
    const sessSheet = ss.getSheetByName(SESSIONS_SHEET_NAME);
    const data = sessSheet.getDataRange().getValues();
    const now = new Date();
    for (let i = data.length - 1; i >= 1; i--) {
      const expiresAt = new Date(data[i][2]);
      if (expiresAt < now) {
        sessSheet.deleteRow(i + 1);
      }
    }
  } catch (e) {}
}

// === API: CHANGE PASSWORD ===

function changePassword(email, token, oldPassword, newPassword) {
  if (!verifyToken(email, token)) {
    throw new Error('Session tidak valid. Login ulang.');
  }
  if (!newPassword || newPassword.length < 6) {
    throw new Error('Password baru minimal 6 karakter');
  }

  const user = getUserRow(email);
  if (!user) throw new Error('User tidak ditemukan');

  const oldHash = hashPassword(oldPassword);
  if (oldHash !== user.hash) {
    throw new Error('Password lama salah');
  }

  const sheet = initUsersSheet();
  const newHash = hashPassword(newPassword);
  sheet.getRange(user.rowNumber, 2).setValue(newHash);

  return { success: true };
}

// === API: ADMIN RESET PASSWORD ===

function adminResetPassword(adminEmail, adminToken, targetEmail, newPassword) {
  if (!verifyToken(adminEmail, adminToken)) {
    throw new Error('Session tidak valid. Login ulang.');
  }
  if (!isAdmin(adminEmail)) {
    throw new Error('Hanya admin yang bisa reset password');
  }
  if (!newPassword || newPassword.length < 6) {
    throw new Error('Password baru minimal 6 karakter');
  }

  const user = getUserRow(targetEmail);
  if (!user) throw new Error('User tidak ditemukan');

  const sheet = initUsersSheet();
  const newHash = hashPassword(newPassword);
  sheet.getRange(user.rowNumber, 2).setValue(newHash);

  return { success: true };
}

// === API: LIST USERS (admin only) ===

function listUsers(adminEmail, adminToken) {
  if (!verifyToken(adminEmail, adminToken)) {
    throw new Error('Session tidak valid');
  }
  if (!isAdmin(adminEmail)) {
    throw new Error('Hanya admin');
  }

  const sheet = initUsersSheet();
  const data = sheet.getDataRange().getValues();
  const users = [];
  const adminEmails = getAdminEmails_();
  for (let i = 1; i < data.length; i++) {
    const cleanEmail = String(data[i][0]).toLowerCase().trim();
    const role = data[i][4] || (adminEmails.indexOf(cleanEmail) !== -1 ? 'admin' : 'operation');
    users.push({
      email: data[i][0],
      createdAt: data[i][2] ? new Date(data[i][2]).toISOString() : '',
      lastLogin: data[i][3] ? new Date(data[i][3]).toISOString() : '',
      role: role,
      isAdmin: role === 'admin'
    });
  }
  return users;
}

// === API: DELETE USER (admin only) ===

function deleteUser(adminEmail, adminToken, targetEmail) {
  if (!verifyToken(adminEmail, adminToken)) {
    throw new Error('Session tidak valid');
  }
  if (!isAdmin(adminEmail)) {
    throw new Error('Hanya admin');
  }
  if (targetEmail.toLowerCase().trim() === adminEmail.toLowerCase().trim()) {
    throw new Error('Tidak bisa hapus akun sendiri');
  }

  const user = getUserRow(targetEmail);
  if (!user) throw new Error('User tidak ditemukan');

  const sheet = initUsersSheet();
  sheet.deleteRow(user.rowNumber);
  return { success: true };
}

// === SHEET HELPERS (outstanding data) ===

function getSheet() {
  const ss = openSS_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    initSheetHeaders(sheet);
  }
  return sheet;
}

function getLogSheet() {
  const ss = openSS_();
  let sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET_NAME);
    sheet.getRange(1, 1, 1, 5).setValues([['Timestamp', 'ItemID', 'User', 'Action', 'Detail']]);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
  }
  return sheet;
}

function initSheetHeaders(sheet) {
  const headers = [
    'ID', 'Timestamp', 'CreatedBy', 'Title', 'Vessel', 'Category',
    'Status', 'Priority', 'PIC', 'Deadline', 'Description',
    'UpdateLog', 'LastUpdatedBy', 'LastUpdatedAt', 'ClosedAt'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

// === API: READ ITEMS ===

function getAllItems(userEmail, userToken) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const categories = getCategories();
  const vessels = getVessels();
  const userRow = getUserRow(userEmail);
  const role = userRow ? userRow.role : 'operation';

  if (data.length < 2) return {
    items: [],
    user: { email: userEmail, name: userEmail.split('@')[0], role: role, isAdmin: role === 'admin' },
    categories: categories,
    vessels: vessels
  };

  const headers = data[0];
  const items = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const item = {};
    headers.forEach(function(h, idx) {
      let val = row[idx];
      if (val instanceof Date) val = val.toISOString();
      item[h] = val;
    });
    item._rowNumber = i + 1;
    items.push(item);
  }
  return {
    items: items,
    user: { email: userEmail, name: userEmail.split('@')[0], role: role, isAdmin: role === 'admin' },
    categories: categories,
    vessels: vessels
  };
}

// === API: CREATE ITEM ===

function createItem(userEmail, userToken, data) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');
  if (!data.Title || !data.Title.trim()) throw new Error('Title wajib diisi');

  const userName = userEmail.split('@')[0];
  const sheet = getSheet();
  const id = 'O' + new Date().getTime() + Math.floor(Math.random() * 1000);
  const now = new Date();
  const initialLog = '[' + formatDate(now) + ' - ' + userName + '] Outstanding dibuat';

  const row = [
    id, now, userEmail, data.Title.trim(), data.Vessel || '',
    data.Category || 'Lainnya', data.Status || 'Open', data.Priority || 'Normal',
    data.PIC || '', data.Deadline ? new Date(data.Deadline) : '',
    data.Description || '', initialLog, userEmail, now, ''
  ];

  sheet.appendRow(row);
  logActivity(id, userEmail, 'CREATE', data.Title);
  return { success: true, id: id };
}

// === API: UPDATE ITEM ===

function updateItem(userEmail, userToken, rowNumber, data, newLogEntry) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');

  const userName = userEmail.split('@')[0];
  const sheet = getSheet();
  const range = sheet.getRange(rowNumber, 1, 1, 15);
  const currentRow = range.getValues()[0];

  const id = currentRow[0];
  const oldStatus = currentRow[6];
  const oldLog = currentRow[11] || '';
  const now = new Date();

  let newLog = oldLog;
  if (newLogEntry && newLogEntry.trim()) {
    newLog = (oldLog ? oldLog + '\n' : '') + '[' + formatDate(now) + ' - ' + userName + '] ' + newLogEntry.trim();
  }
  if (oldStatus !== data.Status) {
    newLog = (newLog ? newLog + '\n' : '') + '[' + formatDate(now) + ' - ' + userName + '] Status: ' + oldStatus + ' → ' + data.Status;
  }

  let closedAt = currentRow[14];
  if (data.Status === 'Closed' && oldStatus !== 'Closed') closedAt = now;
  else if (data.Status !== 'Closed') closedAt = '';

  const updatedRow = [
    id, currentRow[1], currentRow[2], data.Title || currentRow[3], data.Vessel || '',
    data.Category || 'Lainnya', data.Status || 'Open', data.Priority || 'Normal',
    data.PIC || '', data.Deadline ? new Date(data.Deadline) : '',
    data.Description || '', newLog, userEmail, now, closedAt
  ];

  range.setValues([updatedRow]);
  logActivity(id, userEmail, 'UPDATE', data.Title);
  return { success: true };
}

// === API: DELETE ITEM (admin only) ===

function deleteItem(userEmail, userToken, rowNumber) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');
  if (!isAdmin(userEmail)) throw new Error('Hanya admin yang dapat menghapus');

  const sheet = getSheet();
  const id = sheet.getRange(rowNumber, 1).getValue();
  const title = sheet.getRange(rowNumber, 4).getValue();

  sheet.deleteRow(rowNumber);
  logActivity(id, userEmail, 'DELETE', title);
  return { success: true };
}

// === ACTIVITY LOG ===

function logActivity(itemId, userEmail, action, detail) {
  try {
    const logSheet = getLogSheet();
    logSheet.appendRow([new Date(), itemId, userEmail, action, detail]);
  } catch (e) {
    console.error('Log error: ' + e.message);
  }
}

function formatDate(d) {
  return Utilities.formatDate(d, 'Asia/Jakarta', 'dd-MMM-yyyy HH:mm');
}

// === PLANNING SHEET ===

function initPlanningSheet() {
  const ss = openSS_();
  let sheet = ss.getSheetByName(PLANNING_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PLANNING_SHEET_NAME);
    const headers = ['ID', 'Timestamp', 'CreatedBy', 'Title', 'Description', 'Date', 'Vessel', 'PIC', 'Status', 'CompletedAt', 'CompletedBy'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

function getPlans(userEmail, userToken) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');
  const sheet = initPlanningSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return { plans: [] };
  const headers = data[0];
  const plans = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const plan = {};
    headers.forEach(function(h, idx) {
      let val = row[idx];
      if (val instanceof Date) val = val.toISOString();
      plan[h] = val;
    });
    plan._rowNumber = i + 1;
    plans.push(plan);
  }
  return { plans: plans };
}

function createPlan(userEmail, userToken, data) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');
  if (!data.Title || !data.Title.trim()) throw new Error('Judul wajib diisi');
  if (!data.Date) throw new Error('Tanggal wajib diisi');

  const sheet = initPlanningSheet();
  const id = 'P' + new Date().getTime() + Math.floor(Math.random() * 1000);
  const now = new Date();
  sheet.appendRow([id, now, userEmail, data.Title.trim(), data.Description || '', new Date(data.Date), data.Vessel || '', data.PIC || '', 'Planned', '', '']);
  return { success: true, id: id };
}

function updatePlan(userEmail, userToken, rowNumber, data) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');

  const sheet = initPlanningSheet();
  const range = sheet.getRange(rowNumber, 1, 1, 11);
  const cur = range.getValues()[0];
  const updatedRow = [
    cur[0], cur[1], cur[2],
    data.Title       !== undefined ? data.Title.trim()   : cur[3],
    data.Description !== undefined ? data.Description     : cur[4],
    data.Date ? new Date(data.Date) : cur[5],
    data.Vessel  !== undefined ? data.Vessel : cur[6],
    data.PIC     !== undefined ? data.PIC    : cur[7],
    cur[8], cur[9], cur[10]
  ];
  range.setValues([updatedRow]);
  return { success: true };
}

function completePlan(userEmail, userToken, rowNumber, isDone) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');

  const sheet = initPlanningSheet();
  const now = new Date();
  if (isDone) {
    sheet.getRange(rowNumber, 9).setValue('Done');
    sheet.getRange(rowNumber, 10).setValue(now);
    sheet.getRange(rowNumber, 11).setValue(userEmail);
  } else {
    sheet.getRange(rowNumber, 9).setValue('Planned');
    sheet.getRange(rowNumber, 10).setValue('');
    sheet.getRange(rowNumber, 11).setValue('');
  }
  return { success: true };
}

function deletePlan(userEmail, userToken, rowNumber) {
  if (!verifyToken(userEmail, userToken)) throw new Error('Session tidak valid. Login ulang.');

  const sheet = initPlanningSheet();
  const createdBy = sheet.getRange(rowNumber, 3).getValue();
  if (!isAdmin(userEmail) && String(createdBy).toLowerCase().trim() !== userEmail.toLowerCase().trim()) {
    throw new Error('Hanya admin atau pembuat plan yang dapat menghapus');
  }
  sheet.deleteRow(rowNumber);
  return { success: true };
}

// === TUGAS SHIFT (koordinasi port captain ↔ staf) ===
// Mutasi tugas memakai ID + LockService, bukan rowNumber, karena banyak user
// bisa mengubah tugas yang sama dalam waktu berdekatan.

const TASK_HEADERS = ['ID', 'Type', 'TemplateID', 'OccurrenceKey', 'Title', 'Description', 'Vessel', 'CreatedBy', 'CreatedAt', 'DueAt', 'Status', 'Assignee', 'AcceptedAt', 'CompletedBy', 'CompletedAt', 'Log'];
const TEMPLATE_HEADERS = ['ID', 'Title', 'Description', 'Frequency', 'DayOfMonth', 'DueTime', 'Active', 'CreatedBy', 'CreatedAt'];
const HANDOVER_HEADERS = ['ID', 'FromUser', 'CreatedAt', 'Note', 'TaskIDs', 'Status', 'ToUser', 'ReceivedAt'];

const T = { ID: 0, TYPE: 1, TEMPLATE: 2, OCC: 3, TITLE: 4, DESC: 5, VESSEL: 6, CREATED_BY: 7, CREATED_AT: 8, DUE: 9, STATUS: 10, ASSIGNEE: 11, ACCEPTED_AT: 12, DONE_BY: 13, DONE_AT: 14, LOG: 15 };

function initNamedSheet_(name, headers, textColumns) {
  const ss = openSS_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#0e3b28').setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    // Kolom teks (tanggal 'yyyy-MM-dd', jam 'HH:mm') agar tidak diubah Sheets jadi Date.
    (textColumns || []).forEach(function(col) {
      sheet.getRange(1, col, sheet.getMaxRows(), 1).setNumberFormat('@');
    });
  }
  return sheet;
}

function initTasksSheet() { return initNamedSheet_(TASKS_SHEET_NAME, TASK_HEADERS, [T.OCC + 1]); }
function initTemplatesSheet() { return initNamedSheet_(TEMPLATES_SHEET_NAME, TEMPLATE_HEADERS, [6]); }
function initHandoversSheet() { return initNamedSheet_(HANDOVERS_SHEET_NAME, HANDOVER_HEADERS, []); }

function tz_() { return Session.getScriptTimeZone(); }
function userName_(email) { return String(email || '').split('@')[0]; }
function sameUser_(a, b) { return String(a || '').toLowerCase().trim() === String(b || '').toLowerCase().trim(); }

function requireSession_(email, token) {
  if (!verifyToken(email, token)) throw new Error('Session tidak valid. Login ulang.');
  const user = getUserRow(email);
  if (!user) throw new Error('User tidak ditemukan');
  return user;
}

function canManageTasks_(user) { return user.role === 'admin' || user.role === 'operation'; }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function logLine_(email, text) {
  return '[' + Utilities.formatDate(new Date(), tz_(), 'dd-MMM HH:mm') + ' - ' + userName_(email) + '] ' + text;
}

function appendLog_(row, email, text) {
  const cur = String(row[T.LOG] || '');
  row[T.LOG] = (cur ? cur + '\n' : '') + logLine_(email, text);
}

function normTime_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  const m = String(v || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function normKey_(v, pattern) {
  return v instanceof Date ? Utilities.formatDate(v, tz_(), pattern) : String(v || '');
}

function serialize_(headers, row) {
  const obj = {};
  headers.forEach(function(h, i) {
    obj[h] = row[i] instanceof Date ? row[i].toISOString() : row[i];
  });
  return obj;
}

// Cari baris tugas berdasarkan ID; kembalikan { range, row }
function findTaskRow_(sheet, id) {
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (ids[i][0] === id) {
      const range = sheet.getRange(i + 1, 1, 1, TASK_HEADERS.length);
      return { range: range, row: range.getValues()[0] };
    }
  }
  throw new Error('Tugas tidak ditemukan. Muat ulang halaman.');
}

function mutateTask_(id, fn) {
  return withLock_(function() {
    const sheet = initTasksSheet();
    const found = findTaskRow_(sheet, id);
    fn(found.row);
    found.range.setValues([found.row]);
    return { success: true };
  });
}

// Buat instance tugas rutin periode ini yang belum ada.
function generateRoutineTasks_() {
  const tpls = initTemplatesSheet().getDataRange().getValues().slice(1);
  if (!tpls.length) return;

  const zone = tz_();
  const now = new Date();
  const today = Utilities.formatDate(now, zone, 'yyyy-MM-dd');
  const month = Utilities.formatDate(now, zone, 'yyyy-MM');
  const dayNow = Number(Utilities.formatDate(now, zone, 'd'));
  const y = Number(month.slice(0, 4)), m = Number(month.slice(5, 7));
  const lastDay = new Date(y, m, 0).getDate();

  const wanted = [];
  tpls.forEach(function(t) {
    if (!t[0] || t[6] === false || String(t[6]).toUpperCase() === 'FALSE') return;
    const time = normTime_(t[5]) || '23:59';
    let key, dateStr;
    if (t[3] === 'Bulanan') {
      const day = Math.min(Math.max(Number(t[4]) || 1, 1), lastDay);
      if (dayNow < day) return;
      key = month;
      dateStr = month + '-' + ('0' + day).slice(-2);
    } else {
      key = today;
      dateStr = today;
    }
    const due = Utilities.parseDate(dateStr + ' ' + time, zone, 'yyyy-MM-dd HH:mm');
    // Template yang dibuat setelah batas periode ini baru berlaku periode berikutnya.
    if (t[8] instanceof Date && t[8] > due) return;
    wanted.push({ tpl: t, key: key, due: due });
  });
  if (!wanted.length) return;

  const exists = function(rows, w) {
    return rows.some(function(r) { return r[T.TEMPLATE] === w.tpl[0] && normKey_(r[T.OCC], w.key.length === 7 ? 'yyyy-MM' : 'yyyy-MM-dd') === w.key; });
  };

  const sheet = initTasksSheet();
  let rows = sheet.getDataRange().getValues().slice(1);
  if (wanted.every(function(w) { return exists(rows, w); })) return;

  withLock_(function() {
    rows = sheet.getDataRange().getValues().slice(1);
    const fresh = wanted.filter(function(w) { return !exists(rows, w); }).map(function(w, i) {
      return ['T' + now.getTime() + i + Math.floor(Math.random() * 1000), 'Rutin', w.tpl[0], w.key,
        w.tpl[1], w.tpl[2] || '', '', w.tpl[7], now, w.due, 'Baru', '', '', '', '',
        logLine_('sistem', 'Tugas rutin dibuat otomatis')];
    });
    if (fresh.length) sheet.getRange(sheet.getLastRow() + 1, 1, fresh.length, TASK_HEADERS.length).setValues(fresh);
  });
}

function getTasks(userEmail, userToken) {
  const user = requireSession_(userEmail, userToken);
  generateRoutineTasks_();

  const cutoff = new Date(Date.now() - 24 * 3600 * 1000);
  const tasks = initTasksSheet().getDataRange().getValues().slice(1)
    .filter(function(r) {
      if (!r[T.ID]) return false;
      if (r[T.STATUS] !== 'Selesai' && r[T.STATUS] !== 'Batal') return true;
      return r[T.DONE_AT] instanceof Date && r[T.DONE_AT] >= cutoff;
    })
    .map(function(r) {
      const t = serialize_(TASK_HEADERS, r);
      t.OccurrenceKey = normKey_(r[T.OCC], String(r[T.OCC]).length === 7 ? 'yyyy-MM' : 'yyyy-MM-dd');
      return t;
    });

  const templates = initTemplatesSheet().getDataRange().getValues().slice(1)
    .filter(function(r) { return r[0]; })
    .map(function(r) {
      const t = serialize_(TEMPLATE_HEADERS, r);
      t.DueTime = normTime_(r[5]);
      t.Active = !(r[6] === false || String(r[6]).toUpperCase() === 'FALSE');
      return t;
    });

  const allHandovers = initHandoversSheet().getDataRange().getValues().slice(1)
    .filter(function(r) { return r[0]; })
    .map(function(r) { return serialize_(HANDOVER_HEADERS, r); })
    .reverse();
  const handovers = allHandovers.filter(function(h, i) { return h.Status === 'Menunggu' || i < 20; });

  return { tasks: tasks, templates: templates, handovers: handovers, canManage: canManageTasks_(user) };
}

// --- Order dari port captain ---

function createOrder(userEmail, userToken, data) {
  const user = requireSession_(userEmail, userToken);
  if (!canManageTasks_(user)) throw new Error('Hanya port captain atau admin yang bisa membuat order');
  if (!data || !data.Title || !String(data.Title).trim()) throw new Error('Judul order wajib diisi');

  return withLock_(function() {
    const now = new Date();
    const id = 'T' + now.getTime() + Math.floor(Math.random() * 1000);
    initTasksSheet().appendRow([id, 'Order', '', '', String(data.Title).trim(), data.Description || '', data.Vessel || '',
      user.email, now, data.DueAt ? new Date(data.DueAt) : '', 'Baru', '', '', '', '',
      logLine_(user.email, 'Order dibuat')]);
    return { success: true, id: id };
  });
}

function updateOrder(userEmail, userToken, id, data) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (row[T.TYPE] !== 'Order') throw new Error('Hanya order yang bisa diedit di sini');
    if (user.role !== 'admin' && !sameUser_(row[T.CREATED_BY], user.email)) throw new Error('Hanya pembuat order atau admin yang bisa mengedit');
    if (data.Title !== undefined) {
      if (!String(data.Title).trim()) throw new Error('Judul order wajib diisi');
      row[T.TITLE] = String(data.Title).trim();
    }
    if (data.Description !== undefined) row[T.DESC] = data.Description;
    if (data.Vessel !== undefined) row[T.VESSEL] = data.Vessel;
    if (data.DueAt !== undefined) row[T.DUE] = data.DueAt ? new Date(data.DueAt) : '';
    appendLog_(row, user.email, 'Order diedit');
  });
}

function cancelTask(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (user.role !== 'admin' && !sameUser_(row[T.CREATED_BY], user.email)) throw new Error('Hanya pembuat atau admin yang bisa membatalkan');
    if (row[T.STATUS] === 'Selesai') throw new Error('Tugas sudah selesai');
    row[T.STATUS] = 'Batal';
    row[T.DONE_BY] = user.email;
    row[T.DONE_AT] = new Date();
    appendLog_(row, user.email, 'Dibatalkan');
  });
}

// --- Alur kerja staf ---

function acceptTask(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (row[T.STATUS] !== 'Baru') {
      throw new Error(row[T.ASSIGNEE] ? 'Tugas sudah diambil oleh ' + userName_(row[T.ASSIGNEE]) : 'Status tugas sudah berubah. Muat ulang.');
    }
    row[T.STATUS] = 'Dikerjakan';
    row[T.ASSIGNEE] = user.email;
    row[T.ACCEPTED_AT] = new Date();
    appendLog_(row, user.email, 'Diambil');
  });
}

function releaseTask(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (row[T.STATUS] !== 'Dikerjakan') throw new Error('Tugas tidak sedang dikerjakan');
    if (!sameUser_(row[T.ASSIGNEE], user.email) && user.role !== 'admin') throw new Error('Hanya pemegang tugas yang bisa melepasnya');
    row[T.STATUS] = 'Baru';
    row[T.ASSIGNEE] = '';
    row[T.ACCEPTED_AT] = '';
    appendLog_(row, user.email, 'Dilepas, kembali ke antrean');
  });
}

function completeTask(userEmail, userToken, id, note) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (row[T.STATUS] === 'Selesai' || row[T.STATUS] === 'Batal') throw new Error('Tugas sudah ' + row[T.STATUS].toLowerCase());
    if (!row[T.ASSIGNEE]) { row[T.ASSIGNEE] = user.email; row[T.ACCEPTED_AT] = new Date(); }
    row[T.STATUS] = 'Selesai';
    row[T.DONE_BY] = user.email;
    row[T.DONE_AT] = new Date();
    appendLog_(row, user.email, 'Selesai' + (note && String(note).trim() ? ': ' + String(note).trim() : ''));
  });
}

function reopenTask(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return mutateTask_(id, function(row) {
    if (row[T.STATUS] !== 'Selesai') throw new Error('Hanya tugas selesai yang bisa dibuka lagi');
    row[T.STATUS] = 'Dikerjakan';
    row[T.ASSIGNEE] = user.email;
    row[T.ACCEPTED_AT] = new Date();
    row[T.DONE_BY] = '';
    row[T.DONE_AT] = '';
    appendLog_(row, user.email, 'Dibuka lagi');
  });
}

function addTaskNote(userEmail, userToken, id, note) {
  const user = requireSession_(userEmail, userToken);
  if (!note || !String(note).trim()) throw new Error('Catatan kosong');
  return mutateTask_(id, function(row) { appendLog_(row, user.email, String(note).trim()); });
}

// --- Tugas rutin (template) ---

function saveTemplate(userEmail, userToken, data) {
  const user = requireSession_(userEmail, userToken);
  if (!canManageTasks_(user)) throw new Error('Hanya port captain atau admin yang bisa mengatur tugas rutin');
  if (!data || !data.Title || !String(data.Title).trim()) throw new Error('Nama tugas wajib diisi');
  const time = normTime_(data.DueTime);
  if (!time) throw new Error('Jam batas wajib diisi (HH:mm)');
  const freq = data.Frequency === 'Bulanan' ? 'Bulanan' : 'Harian';
  const day = freq === 'Bulanan' ? Math.min(Math.max(Number(data.DayOfMonth) || 1, 1), 31) : '';

  return withLock_(function() {
    const sheet = initTemplatesSheet();
    if (data.ID) {
      const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
      for (let i = 1; i < ids.length; i++) {
        if (ids[i][0] === data.ID) {
          sheet.getRange(i + 1, 2, 1, 5).setValues([[String(data.Title).trim(), data.Description || '', freq, day, time]]);
          return { success: true, id: data.ID };
        }
      }
      throw new Error('Tugas rutin tidak ditemukan');
    }
    const id = 'R' + new Date().getTime() + Math.floor(Math.random() * 1000);
    sheet.appendRow([id, String(data.Title).trim(), data.Description || '', freq, day, time, true, user.email, new Date()]);
    return { success: true, id: id };
  });
}

function toggleTemplate(userEmail, userToken, id, active) {
  const user = requireSession_(userEmail, userToken);
  if (!canManageTasks_(user)) throw new Error('Hanya port captain atau admin yang bisa mengatur tugas rutin');
  return withLock_(function() {
    const sheet = initTemplatesSheet();
    const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    for (let i = 1; i < ids.length; i++) {
      if (ids[i][0] === id) { sheet.getRange(i + 1, 7).setValue(!!active); return { success: true }; }
    }
    throw new Error('Tugas rutin tidak ditemukan');
  });
}

// --- Serah terima jaga ---

function createHandover(userEmail, userToken, note) {
  const user = requireSession_(userEmail, userToken);
  return withLock_(function() {
    const hSheet = initHandoversSheet();
    const pending = hSheet.getDataRange().getValues().slice(1).some(function(r) {
      return r[5] === 'Menunggu' && sameUser_(r[1], user.email);
    });
    if (pending) throw new Error('Serah terima Anda sebelumnya belum diterima. Batalkan dulu atau tunggu diterima.');

    const tSheet = initTasksSheet();
    const data = tSheet.getDataRange().getValues();
    const ids = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[T.STATUS] === 'Dikerjakan' && sameUser_(row[T.ASSIGNEE], user.email)) {
        row[T.STATUS] = 'Serah Terima';
        appendLog_(row, user.email, 'Diserahterimakan ke jaga berikutnya');
        tSheet.getRange(i + 1, 1, 1, TASK_HEADERS.length).setValues([row]);
        ids.push(row[T.ID]);
      }
    }
    const cleanNote = String(note || '').trim();
    if (!ids.length && !cleanNote) throw new Error('Tidak ada tugas yang sedang Anda kerjakan. Tulis catatan jika ingin tetap serah terima.');

    const id = 'H' + new Date().getTime() + Math.floor(Math.random() * 1000);
    hSheet.appendRow([id, user.email, new Date(), cleanNote, ids.join(','), 'Menunggu', '', '']);
    return { success: true, id: id, count: ids.length };
  });
}

function settleHandover_(userEmail, id, receive) {
  return withLock_(function() {
    const hSheet = initHandoversSheet();
    const hData = hSheet.getDataRange().getValues();
    let hIdx = -1;
    for (let i = 1; i < hData.length; i++) if (hData[i][0] === id) { hIdx = i; break; }
    if (hIdx < 0) throw new Error('Serah terima tidak ditemukan');
    const h = hData[hIdx];
    if (h[5] !== 'Menunggu') throw new Error('Serah terima ini sudah ' + String(h[5]).toLowerCase() + (h[6] ? ' oleh ' + userName_(h[6]) : ''));
    if (receive && sameUser_(h[1], userEmail)) throw new Error('Serah terima harus diterima oleh petugas jaga berikutnya');
    if (!receive && !sameUser_(h[1], userEmail)) throw new Error('Hanya pengirim yang bisa membatalkan serah terima');

    const ids = String(h[4] || '').split(',').filter(function(x) { return x; });
    const tSheet = initTasksSheet();
    const data = tSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (ids.indexOf(row[T.ID]) === -1 || row[T.STATUS] !== 'Serah Terima') continue;
      row[T.STATUS] = 'Dikerjakan';
      if (receive) {
        row[T.ASSIGNEE] = userEmail;
        row[T.ACCEPTED_AT] = new Date();
        appendLog_(row, userEmail, 'Diterima dari ' + userName_(h[1]) + ' lewat serah terima');
      } else {
        appendLog_(row, userEmail, 'Serah terima dibatalkan');
      }
      tSheet.getRange(i + 1, 1, 1, TASK_HEADERS.length).setValues([row]);
    }
    hSheet.getRange(hIdx + 1, 6, 1, 3).setValues([[receive ? 'Diterima' : 'Batal', receive ? userEmail : '', new Date()]]);
    return { success: true };
  });
}

function acceptHandover(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return settleHandover_(user.email, id, true);
}

function cancelHandover(userEmail, userToken, id) {
  const user = requireSession_(userEmail, userToken);
  return settleHandover_(user.email, id, false);
}

// === TEST FUNCTION ===

function testSetup() {
  try {
    initUsersSheet();
    initConfigSheet();
    initTasksSheet();
    initTemplatesSheet();
    initHandoversSheet();
    const sheet = getSheet();
    const logSheet = getLogSheet();
    const cats = getCategories();
    Logger.log('Sheet OK: ' + sheet.getName());
    Logger.log('Log sheet OK: ' + logSheet.getName());
    Logger.log('Users sheet siap');
    Logger.log('Sessions sheet siap');
    Logger.log('Config sheet siap');
    Logger.log('Categories: ' + cats.join(', '));
    Logger.log('Setup berhasil!');
  } catch (e) {
    Logger.log('Error: ' + e.message);
  }
}
