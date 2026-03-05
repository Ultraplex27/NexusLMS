/**
 * ============================================================================
 * 1. REST API ROUTER (For Vercel / External Frontend)
 * ============================================================================
 */
function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    const action = request.action;
    const payload = request.payload || {};
    let result;

    // Route requests
    if (action === 'login') result = login(payload.username, payload.password);
    else if (action === 'getBookings') result = getBookings(payload.tenantId);
    else if (action === 'getUsersByTenant') result = getUsersByTenant(payload.tenantId);
    else if (action === 'getPayments') result = getPayments(payload.tenantId);
    else if (action === 'getInitialData') result = getInitialData(payload.tenantId);
    else if (action === 'addBooking') result = addBooking(payload.bookingData);
    else if (action === 'updateBookingStatus') result = updateBookingStatus(payload.bookingId, payload.status);
    else if (action === 'getFinancialData') result = getFinancialData(payload.tenantId);
    else if (action === 'addPayment') result = addPayment(payload.paymentData);

    // User CRUD
    else if (action === 'addUser') result = addUser(payload.userData);
    else if (action === 'updateUser') result = updateUser(payload.userId, payload.userData);
    else if (action === 'deleteUser') result = deleteUser(payload.userId);

    // Passwords
    else if (action === 'resetPassword') result = resetPassword(payload.userId, payload.newPassword);
    else if (action === 'changePassword') result = changePassword(payload.userId, payload.oldPassword, payload.newPassword);

    // Tenant CRUD
    else if (action === 'getTenants') result = getTenants();
    else if (action === 'addTenant') result = addTenant(payload.tenantData);
    else if (action === 'updateTenant') result = updateTenant(payload.tenantId, payload.tenantData);
    else if (action === 'deleteTenant') result = deleteTenant(payload.tenantId);

    // Knowledge Base
    else if (action === 'getResources') result = getResources(payload.tenantId);
    else if (action === 'addResource') result = addResource(payload.resourceData);
    else if (action === 'deleteResource') result = deleteResource(payload.resourceId);

    else throw new Error("Invalid action requested");

    return ContentService.createTextOutput(JSON.stringify({ success: true, result: result }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * ============================================================================
 * 2. INITIAL SETUP & UTILS
 * ============================================================================
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schema = {
    'Tenants':   ['id', 'name', 'logoText', 'primaryColor', 'secondaryColor', 'font'],
    'Users':     ['id', 'username', 'password', 'role', 'name', 'tenantId', 'teacherId', 'phone', 'rateLecture', 'ratePractice', 'rateSpecial'],
    'Bookings':  ['id', 'tenantId', 'teacherId', 'studentId', 'type', 'date', 'time', 'status'],
    'Payments':  ['id', 'tenantId', 'studentId', 'amount', 'date'],
    'Resources': ['id', 'tenantId', 'teacherId', 'title', 'type', 'url', 'content', 'assignedTo', 'createdAt']
  };

  for (const [sheetName, headers] of Object.entries(schema)) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  }
}

function _getSheetData(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getDisplayValues();
  if (data.length <= 1) return [];
  const headers = data.shift();
  return data.map((row, rowIndex) => {
    let obj = { _rowIndex: rowIndex + 2 };
    headers.forEach((header, colIndex) => { obj[header] = row[colIndex]; });
    return obj;
  });
}

function _getRowIndexById(sheetName, id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  if(data.length <= 1) return -1;
  const idCol = data[0].indexOf('id');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === id) return i + 1;
  }
  return -1;
}

function _formatUser(userRow) {
  return {
    id: userRow.id, username: userRow.username, role: userRow.role, name: userRow.name,
    tenantId: userRow.tenantId, teacherId: userRow.teacherId, phone: userRow.phone,
    rates: { lecture: Number(userRow.rateLecture) || 0, practice: Number(userRow.ratePractice) || 0, special: Number(userRow.rateSpecial) || 0 }
  };
}

/**
 * ============================================================================
 * 3. CORE API ENDPOINTS
 * ============================================================================
 */
function login(username, password) {
  const userRow = _getSheetData('Users').find(u => u.username === username && u.password === password);
  if (!userRow) throw new Error("Invalid credentials");

  let tenantObj = null;
  if (userRow.tenantId) {
    const tenantRow = _getSheetData('Tenants').find(t => t.id === userRow.tenantId);
    if (tenantRow) {
      tenantObj = {
        id: tenantRow.id, name: tenantRow.name, logoText: tenantRow.logoText,
        branding: { primary: tenantRow.primaryColor, secondary: tenantRow.secondaryColor, font: tenantRow.font }
      };
    }
  }
  return { user: _formatUser(userRow), tenant: tenantObj };
}

// User CRUD
function getUsersByTenant(tenantId) {
  return _getSheetData('Users').filter(u => u.tenantId === tenantId).map(_formatUser);
}

function addUser(userData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const newId = 'u_' + new Date().getTime();
  sheet.appendRow([
    newId, userData.username, userData.password, userData.role, userData.name,
    userData.tenantId || '', userData.teacherId || '', userData.phone || '',
    userData.rates?.lecture || '', userData.rates?.practice || '', userData.rates?.special || ''
  ]);
  return { id: newId, ...userData };
}

function updateUser(userId, userData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rowIndex = _getRowIndexById('Users', userId);
  if (rowIndex === -1) throw new Error("User not found");

  sheet.getRange(rowIndex, 2).setValue(userData.username);
  sheet.getRange(rowIndex, 4).setValue(userData.role);
  sheet.getRange(rowIndex, 5).setValue(userData.name);
  if(userData.teacherId !== undefined) sheet.getRange(rowIndex, 7).setValue(userData.teacherId);
  sheet.getRange(rowIndex, 8).setValue(userData.phone || '');

  if (userData.rates) {
    sheet.getRange(rowIndex, 9).setValue(userData.rates.lecture || '');
    sheet.getRange(rowIndex, 10).setValue(userData.rates.practice || '');
    sheet.getRange(rowIndex, 11).setValue(userData.rates.special || '');
  }
  return true;
}

function deleteUser(userId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rowIndex = _getRowIndexById('Users', userId);
  if (rowIndex === -1) throw new Error("User not found");
  sheet.deleteRow(rowIndex);
  return true;
}

// Password Management
function changePassword(userId, oldPass, newPass) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rowIndex = _getRowIndexById('Users', userId);
  if (rowIndex === -1) throw new Error("User not found");
  const currentPass = sheet.getRange(rowIndex, 3).getValue();
  if (currentPass !== oldPass) throw new Error("Incorrect current password");
  sheet.getRange(rowIndex, 3).setValue(newPass);
  return true;
}

function resetPassword(userId, newPass) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rowIndex = _getRowIndexById('Users', userId);
  if (rowIndex === -1) throw new Error("User not found");
  sheet.getRange(rowIndex, 3).setValue(newPass);
  return true;
}

// Tenant CRUD
function getTenants() {
  const tenants = _getSheetData('Tenants');
  const users = _getSheetData('Users');
  return tenants.map(t => {
    const owner = users.find(u => u.tenantId === t.id && u.role.toLowerCase() === 'owner');
    return {
      id: t.id, name: t.name, logoText: t.logoText,
      branding: { primary: t.primaryColor, secondary: t.secondaryColor, font: t.font },
      owner: owner ? _formatUser(owner) : null
    };
  });
}

function addTenant(tenantData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const newTenantId = 't_' + new Date().getTime();
  const newUserId = 'u_' + new Date().getTime();

  ss.getSheetByName('Tenants').appendRow([
    newTenantId, tenantData.name, tenantData.logoText, tenantData.primaryColor, tenantData.secondaryColor, tenantData.font
  ]);
  ss.getSheetByName('Users').appendRow([
    newUserId, tenantData.ownerUsername, tenantData.ownerPassword, 'owner', tenantData.ownerName, newTenantId, '', tenantData.ownerPhone, '', '', ''
  ]);
  return { success: true, tenantId: newTenantId };
}

function updateTenant(tenantId, tenantData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tRow = _getRowIndexById('Tenants', tenantId);
  if(tRow === -1) throw new Error("Tenant not found");

  const tSheet = ss.getSheetByName('Tenants');
  tSheet.getRange(tRow, 2).setValue(tenantData.name);
  tSheet.getRange(tRow, 3).setValue(tenantData.logoText);
  tSheet.getRange(tRow, 4).setValue(tenantData.primaryColor);
  tSheet.getRange(tRow, 5).setValue(tenantData.secondaryColor);
  tSheet.getRange(tRow, 6).setValue(tenantData.font);

  if (tenantData.ownerId) {
    const uRow = _getRowIndexById('Users', tenantData.ownerId);
    if(uRow !== -1) {
      const uSheet = ss.getSheetByName('Users');
      uSheet.getRange(uRow, 2).setValue(tenantData.ownerUsername);
      uSheet.getRange(uRow, 5).setValue(tenantData.ownerName);
      uSheet.getRange(uRow, 8).setValue(tenantData.ownerPhone);
    }
  }
  return true;
}

function deleteTenant(tenantId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tRow = _getRowIndexById('Tenants', tenantId);
  if(tRow === -1) throw new Error("Tenant not found");
  ss.getSheetByName('Tenants').deleteRow(tRow);

  ['Users', 'Bookings', 'Payments', 'Resources'].forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    const data = sheet.getDataRange().getValues();
    const tCol = data[0].indexOf('tenantId');
    if(tCol === -1) return;
    for (let i = data.length - 1; i > 0; i--) {
      if (data[i][tCol] === tenantId) sheet.deleteRow(i + 1);
    }
  });
  return true;
}

// Operational Data
function getBookings(tenantId) { return _getSheetData('Bookings').filter(b => b.tenantId === tenantId); }
function getPayments(tenantId) { return _getSheetData('Payments').filter(p => p.tenantId === tenantId); }

function getInitialData(tenantId) {
  const bookings  = _getSheetData('Bookings').filter(b => b.tenantId === tenantId);
  const users     = _getSheetData('Users').filter(u => u.tenantId === tenantId).map(_formatUser);
  const payments  = _getSheetData('Payments').filter(p => p.tenantId === tenantId);
  const resources = _getSheetData('Resources').filter(r => r.tenantId === tenantId).map(r => ({
    id: r.id, tenantId: r.tenantId, teacherId: r.teacherId, title: r.title,
    type: r.type, url: r.url || null, content: r.content || null,
    assignedTo: (() => { try { return JSON.parse(r.assignedTo); } catch(e) { return r.assignedTo || 'all'; } })(),
    createdAt: r.createdAt
  }));
  return { bookings, users, payments, resources };
}

function addBooking(bookingData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  const newId = 'b_' + new Date().getTime();
  sheet.appendRow([ newId, bookingData.tenantId || '', bookingData.teacherId || '', bookingData.studentId || '', bookingData.type || '', bookingData.date || '', bookingData.time || '', bookingData.status || 'pending' ]);
  return { id: newId, ...bookingData };
}

function updateBookingStatus(bookingId, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  const rowIndex = _getRowIndexById('Bookings', bookingId);
  if (rowIndex !== -1) { sheet.getRange(rowIndex, 8).setValue(status); return true; }
  throw new Error("Booking not found");
}

function addPayment(paymentData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Payments');
  sheet.appendRow([ 'p_' + new Date().getTime(), paymentData.tenantId, paymentData.studentId, paymentData.amount, new Date().toISOString().split('T')[0] ]);
  return true;
}

/**
 * ============================================================================
 * 4. KNOWLEDGE BASE
 * ============================================================================
 */
function getResources(tenantId) {
  return _getSheetData('Resources')
    .filter(r => r.tenantId === tenantId)
    .map(r => ({
      id: r.id,
      tenantId: r.tenantId,
      teacherId: r.teacherId,
      title: r.title,
      type: r.type,
      url: r.url || null,
      content: r.content || null,
      // assignedTo is stored as a JSON string in the sheet
      assignedTo: (() => { try { return JSON.parse(r.assignedTo); } catch(e) { return r.assignedTo || 'all'; } })(),
      createdAt: r.createdAt
    }));
}

function addResource(resourceData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Resources');
  if (!sheet) throw new Error("Resources sheet not found — run setupDatabase() first");
  const newId = 'r_' + new Date().getTime();
  sheet.appendRow([
    newId,
    resourceData.tenantId  || '',
    resourceData.teacherId || '',
    resourceData.title     || '',
    resourceData.type      || 'note',
    resourceData.url       || '',
    resourceData.content   || '',
    // assignedTo: store 'all' as-is, arrays as JSON string
    typeof resourceData.assignedTo === 'string' ? resourceData.assignedTo : JSON.stringify(resourceData.assignedTo || 'all'),
    resourceData.createdAt || new Date().toISOString()
  ]);
  return { id: newId };
}

function deleteResource(resourceId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Resources');
  if (!sheet) throw new Error("Resources sheet not found");
  const rowIndex = _getRowIndexById('Resources', resourceId);
  if (rowIndex === -1) throw new Error("Resource not found");
  sheet.deleteRow(rowIndex);
  return true;
}
