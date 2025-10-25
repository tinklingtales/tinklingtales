const CONFIG = {
  SPREADSHEET_ID: 'PASTE_SPREADSHEET_ID_HERE',
  SHEETS: {
    USERS: {
      name: 'Users',
      headers: [
        'userId',
        'username',
        'passwordHash',
        'fullName',
        'email',
        'phone',
        'address',
        'securityQuestion',
        'securityAnswer',
        'emailVerify',
        'emailVerifyCode',
        'resetToken',
        'resetExpiry',
        'pictureUrl',
        'createdAt'
      ]
    },
    PRODUCTS: {
      name: 'Products',
      headers: [
        'productId',
        'name',
        'price',
        'colors',
        'sizes',
        'finish',
        'tags',
        'images',
        'active',
        'createdAt'
      ]
    },
    ORDERS: {
      name: 'Orders',
      headers: [
        'orderId',
        'userId',
        'details',
        'total',
        'address',
        'status',
        'dateTime',
        'reviewRating',
        'reviewText',
        'reviewDateTime'
      ]
    }
  }
};

function doGet() {
  return jsonResponse({
    success: true,
    service: 'Tinkling Tales API',
    version: '1.0.0',
    timestamp: new Date().toISOString()
  });
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    const payload = body ? JSON.parse(body) : {};
    const action = (payload.action || '').trim();
    switch (action) {
      case 'checkUsername':
        return jsonResponse({ exists: checkUsername(payload.username) });
      case 'register':
        return jsonResponse(registerUser(payload));
      case 'login':
        return jsonResponse(login(payload.username, payload.passwordHash));
      case 'forgotPassword':
        return jsonResponse(initiatePasswordReset(payload.email));
      case 'updateUser':
        return jsonResponse(updateUserContact(payload));
      case 'deleteAccount':
        return jsonResponse(deleteAccount(payload.userId));
      case 'addOrder':
        return jsonResponse(addOrder(payload));
      case 'getOrders':
        return jsonResponse(getOrdersForUser(payload.userId));
      case 'updateOrder':
        return jsonResponse(updateOrderStatus(payload.orderId, payload.status));
      case 'addReview':
        return jsonResponse(addReview(payload));
      case 'verifyEmail':
        return jsonResponse(verifyEmail(payload.userId, payload.code));
      case 'listProducts':
        return jsonResponse({ success: true, products: listProducts() });
      default:
        return jsonResponse({ success: false, error: 'Unsupported action' });
    }
  } catch (err) {
    return jsonResponse({ success: false, error: err.message || err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet(config) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(config.name);
  if (!sheet) {
    sheet = ss.insertSheet(config.name);
  }
  ensureHeaders(sheet, config.headers);
  return sheet;
}

function ensureHeaders(sheet, headers) {
  const range = sheet.getRange(1, 1, 1, sheet.getMaxColumns());
  const existing = range.getValues()[0].slice(0, headers.length);
  const needsUpdate = headers.some((h, idx) => existing[idx] !== h);
  if (needsUpdate) {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
}

function mapRow(headers, row) {
  const obj = {};
  headers.forEach((h, idx) => {
    obj[h] = row[idx];
  });
  return obj;
}

function getAllRows(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(row => mapRow(headers, row));
}

function checkUsername(username) {
  if (!username) return false;
  const uname = String(username).trim().toLowerCase();
  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(sheet, headers);
  return users.some(user => (user.username || '').toString().toLowerCase() === uname);
}

function registerUser(payload) {
  const required = ['username', 'passwordHash', 'fullName', 'email'];
  required.forEach(key => {
    if (!payload[key]) {
      throw new Error('Missing field: ' + key);
    }
  });

  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(sheet, headers);

  const username = payload.username.trim();
  const email = payload.email.trim().toLowerCase();

  if (users.some(u => (u.username || '').toString().toLowerCase() === username.toLowerCase())) {
    throw new Error('Username already exists');
  }
  if (users.some(u => (u.email || '').toString().toLowerCase() === email)) {
    throw new Error('Email already registered');
  }

  const userId = Utilities.getUuid().split('-')[0];
  const verificationCode = ('' + Math.floor(100000 + Math.random() * 900000));
  const now = new Date().toISOString();

  const row = headers.map(header => {
    switch (header) {
      case 'userId':
        return userId;
      case 'username':
        return username;
      case 'passwordHash':
        return payload.passwordHash;
      case 'fullName':
        return payload.fullName.trim();
      case 'email':
        return email;
      case 'phone':
        return payload.phone || '';
      case 'address':
        return payload.address || '';
      case 'securityQuestion':
        return payload.securityQuestion || '';
      case 'securityAnswer':
        return payload.securityAnswer || '';
      case 'emailVerify':
        return 'pending';
      case 'emailVerifyCode':
        return verificationCode;
      case 'resetToken':
      case 'resetExpiry':
        return '';
      case 'pictureUrl':
        return payload.pictureUrl || '';
      case 'createdAt':
        return now;
      default:
        return '';
    }
  });

  sheet.appendRow(row);

  return {
    success: true,
    user: {
      userId: userId,
      username: username,
      fullName: payload.fullName.trim(),
      email: email,
      phone: payload.phone || '',
      address: payload.address || '',
      emailVerify: 'pending',
      picture: payload.pictureUrl || ''
    },
    verificationCode: verificationCode,
    message: 'Account created. A verification code has been generated.'
  };
}

function login(username, passwordHash) {
  if (!username || !passwordHash) {
    throw new Error('Missing credentials');
  }
  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return { success: false, error: 'Invalid username or password' };
  }
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const user = mapRow(headers, row);
    if ((user.username || '').toString().toLowerCase() === username.toLowerCase()) {
      if (user.passwordHash === passwordHash) {
        return {
          success: true,
          user: {
            userId: user.userId,
            username: user.username,
            fullName: user.fullName,
            email: user.email,
            phone: user.phone,
            address: user.address,
            emailVerify: user.emailVerify || 'pending',
            picture: user.pictureUrl || ''
          }
        };
      }
      break;
    }
  }
  return { success: false, error: 'Invalid username or password' };
}

function initiatePasswordReset(email) {
  if (!email) {
    throw new Error('Email is required');
  }
  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(sheet, headers);
  const targetIndex = users.findIndex(u => (u.email || '').toString().toLowerCase() === email.trim().toLowerCase());
  if (targetIndex === -1) {
    return { success: false, error: 'Email not found' };
  }
  const token = Utilities.getUuid();
  const expiry = new Date(Date.now() + 60 * 60 * 1000).toISOString();
  const rowNumber = targetIndex + 2;
  const tokenCol = headers.indexOf('resetToken') + 1;
  const expiryCol = headers.indexOf('resetExpiry') + 1;
  sheet.getRange(rowNumber, tokenCol).setValue(token);
  sheet.getRange(rowNumber, expiryCol).setValue(expiry);
  return {
    success: true,
    message: 'Password reset token generated. Send via email to the user.',
    resetToken: token,
    resetExpiry: expiry
  };
}

function updateUserContact(payload) {
  if (!payload.userId) {
    throw new Error('userId is required');
  }
  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(sheet, headers);
  const index = users.findIndex(u => u.userId === payload.userId);
  if (index === -1) {
    return { success: false, error: 'User not found' };
  }
  const rowNumber = index + 2;
  if (payload.phone !== undefined) {
    sheet.getRange(rowNumber, headers.indexOf('phone') + 1).setValue(payload.phone);
  }
  if (payload.address !== undefined) {
    sheet.getRange(rowNumber, headers.indexOf('address') + 1).setValue(payload.address);
  }
  return { success: true };
}

function deleteAccount(userId) {
  if (!userId) {
    throw new Error('userId is required');
  }
  const userSheet = getSheet(CONFIG.SHEETS.USERS);
  const userHeaders = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(userSheet, userHeaders);
  const index = users.findIndex(u => u.userId === userId);
  if (index === -1) {
    return { success: false, error: 'User not found' };
  }
  userSheet.deleteRow(index + 2);

  const orderSheet = getSheet(CONFIG.SHEETS.ORDERS);
  const orderHeaders = CONFIG.SHEETS.ORDERS.headers;
  const orders = getAllRows(orderSheet, orderHeaders);
  for (let i = orders.length - 1; i >= 0; i--) {
    if (orders[i].userId === userId) {
      orderSheet.deleteRow(i + 2);
    }
  }
  return { success: true };
}

function addOrder(payload) {
  const required = ['userId', 'details', 'total', 'address'];
  required.forEach(key => {
    if (!payload[key]) {
      throw new Error('Missing field: ' + key);
    }
  });

  const usersSheet = getSheet(CONFIG.SHEETS.USERS);
  const userHeaders = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(usersSheet, userHeaders);
  if (!users.some(u => u.userId === payload.userId)) {
    return { success: false, error: 'User not found' };
  }

  const orderSheet = getSheet(CONFIG.SHEETS.ORDERS);
  const headers = CONFIG.SHEETS.ORDERS.headers;
  const orderId = 'ORD-' + Utilities.getUuid().split('-')[0].toUpperCase();
  const now = new Date().toISOString();
  const row = headers.map(header => {
    switch (header) {
      case 'orderId':
        return orderId;
      case 'userId':
        return payload.userId;
      case 'details':
        return payload.details;
      case 'total':
        return Number(payload.total) || 0;
      case 'address':
        return payload.address;
      case 'status':
        return 'pending';
      case 'dateTime':
        return now;
      case 'reviewRating':
      case 'reviewText':
      case 'reviewDateTime':
        return '';
      default:
        return '';
    }
  });
  orderSheet.appendRow(row);
  return { success: true, orderId: orderId };
}

function getOrdersForUser(userId) {
  if (!userId) {
    throw new Error('userId is required');
  }
  const sheet = getSheet(CONFIG.SHEETS.ORDERS);
  const headers = CONFIG.SHEETS.ORDERS.headers;
  const orders = getAllRows(sheet, headers)
    .filter(o => o.userId === userId)
    .sort((a, b) => new Date(b.dateTime || 0) - new Date(a.dateTime || 0))
    .map(o => ({
      orderId: o.orderId,
      userId: o.userId,
      details: o.details,
      total: Number(o.total) || 0,
      address: o.address,
      status: o.status || 'pending',
      dateTime: o.dateTime,
      review: o.reviewRating ? {
        rating: Number(o.reviewRating),
        text: o.reviewText || '',
        dateTime: o.reviewDateTime || ''
      } : null
    }));
  return { success: true, orders: orders };
}

function updateOrderStatus(orderId, status) {
  if (!orderId || !status) {
    throw new Error('orderId and status are required');
  }
  const sheet = getSheet(CONFIG.SHEETS.ORDERS);
  const headers = CONFIG.SHEETS.ORDERS.headers;
  const orders = getAllRows(sheet, headers);
  const index = orders.findIndex(o => o.orderId === orderId);
  if (index === -1) {
    return { success: false, error: 'Order not found' };
  }
  sheet.getRange(index + 2, headers.indexOf('status') + 1).setValue(status);
  return { success: true };
}

function addReview(payload) {
  const required = ['orderId', 'userId', 'rating', 'text'];
  required.forEach(key => {
    if (!payload[key]) {
      throw new Error('Missing field: ' + key);
    }
  });
  const sheet = getSheet(CONFIG.SHEETS.ORDERS);
  const headers = CONFIG.SHEETS.ORDERS.headers;
  const orders = getAllRows(sheet, headers);
  const index = orders.findIndex(o => o.orderId === payload.orderId && o.userId === payload.userId);
  if (index === -1) {
    return { success: false, error: 'Order not found' };
  }
  const rowNumber = index + 2;
  sheet.getRange(rowNumber, headers.indexOf('reviewRating') + 1).setValue(Number(payload.rating));
  sheet.getRange(rowNumber, headers.indexOf('reviewText') + 1).setValue(payload.text);
  sheet.getRange(rowNumber, headers.indexOf('reviewDateTime') + 1).setValue(payload.dateTime || new Date().toISOString());
  return { success: true };
}

function verifyEmail(userId, code) {
  if (!userId || !code) {
    throw new Error('userId and code are required');
  }
  const sheet = getSheet(CONFIG.SHEETS.USERS);
  const headers = CONFIG.SHEETS.USERS.headers;
  const users = getAllRows(sheet, headers);
  const index = users.findIndex(u => u.userId === userId);
  if (index === -1) {
    return { success: false, error: 'User not found' };
  }
  const rowNumber = index + 2;
  const currentCode = sheet.getRange(rowNumber, headers.indexOf('emailVerifyCode') + 1).getValue();
  if (String(currentCode).trim() !== String(code).trim()) {
    return { success: false, error: 'Invalid code' };
  }
  sheet.getRange(rowNumber, headers.indexOf('emailVerify') + 1).setValue('verified');
  sheet.getRange(rowNumber, headers.indexOf('emailVerifyCode') + 1).setValue('');
  return { success: true };
}

function listProducts() {
  const sheet = getSheet(CONFIG.SHEETS.PRODUCTS);
  const headers = CONFIG.SHEETS.PRODUCTS.headers;
  const rows = getAllRows(sheet, headers);
  return rows
    .filter(row => String(row.active || 'true').toLowerCase() !== 'false')
    .map(row => ({
      productId: row.productId,
      name: row.name,
      price: Number(row.price) || 0,
      colors: splitAndTrim(row.colors),
      sizes: splitAndTrim(row.sizes),
      finish: row.finish || '',
      tags: splitAndTrim(row.tags),
      images: splitAndTrim(row.images),
      createdAt: row.createdAt
    }));
}

function splitAndTrim(value) {
  if (!value) return [];
  return value
    .toString()
    .split(',')
    .map(function (part) { return part.trim(); })
    .filter(function (part) { return part.length > 0; });
}

