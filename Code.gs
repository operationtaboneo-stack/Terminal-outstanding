/**
 * ============================================================================
 *  FLEET OUTSTANDING TRACKER — Backend (Google Apps Script) v3
 *  Untuk: Tim Port Captain MBP Terminal
 *  Storage: Google Sheets
 *  Auth: Email + Password (hash SHA-256) + Session Token
 *  Roles: admin (kelola user & kategori) | operation (input & update data)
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

  const validRoles = ['admin', 'operation'];
  const userRole = (role && validRoles.indexOf(role) !== -1) ? role : 'operation';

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

  const validRoles = ['admin', 'operation'];
  if (validRoles.indexOf(newRole) === -1) throw new Error('Role tidak valid');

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
  const userRow = getUserRow(userEmail);
  const role = userRow ? userRow.role : 'operation';

  if (data.length < 2) return {
    items: [],
    user: { email: userEmail, name: userEmail.split('@')[0], role: role, isAdmin: role === 'admin' },
    categories: categories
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
    categories: categories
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

// === TEST FUNCTION ===

function testSetup() {
  try {
    initUsersSheet();
    initConfigSheet();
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
