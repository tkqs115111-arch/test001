const ORDER_HEADERS = ['訂購人姓名', '飲料品種', '甜度', '冰塊', '金額', '訂單編號', '送出時間'];
const ORDER_SHEET_NAME = '訂單紀錄';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('辦公室一起訂');
}

function setupOrdersSheet() {
  const sheet = getOrdersSheet_();
  sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
  sheet.setFrozenRows(1);
  sheet.getRange('E:E').setNumberFormat('$#,##0');
  sheet.getRange('G:G').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  return '訂單紀錄工作表已準備完成。';
}

function loginUser(name) {
  const cleanName = cleanText_(name, 30);
  if (!cleanName) throw new Error('請輸入姓名。');
  return { name: cleanName, role: 'user' };
}

function loginManager(email, password) {
  const properties = PropertiesService.getScriptProperties();
  const expectedEmail = (properties.getProperty('MANAGER_EMAIL') || '').trim().toLowerCase();
  const expectedPassword = properties.getProperty('MANAGER_PASSWORD') || '';
  if (!expectedEmail || !expectedPassword) {
    throw new Error('管理者帳號尚未設定，請先在 Apps Script 專案設定中新增 MANAGER_EMAIL 和 MANAGER_PASSWORD。');
  }
  if (String(email || '').trim().toLowerCase() !== expectedEmail || String(password || '') !== expectedPassword) {
    throw new Error('管理者 Email 或密碼不正確。');
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('manager:' + token, expectedEmail, 21600);
  return { name: expectedEmail, role: 'manager', token: token };
}

function verifyManagerSession(token) {
  const email = getManagerEmail_(token);
  return { name: email, role: 'manager' };
}

function submitOrder(order) {
  if (!order || !Array.isArray(order.items) || order.items.length === 0) {
    throw new Error('訂單沒有飲料品項。');
  }
  const customerName = cleanText_(order.name, 30);
  if (!customerName) throw new Error('缺少訂購人姓名。');

  const orderId = Utilities.getUuid();
  const submittedAt = new Date();
  const rows = [];
  order.items.forEach(function (item) {
    const drinkName = cleanText_(item.name, 80);
    const sugar = cleanText_(item.sugar, 20);
    const ice = cleanText_(item.ice, 20);
    const qty = Math.max(1, Math.min(30, Math.floor(Number(item.qty) || 1)));
    const unitPrice = Math.max(0, Math.min(5000, Math.round(Number(item.unitPrice) || 0)));
    const toppings = Array.isArray(item.toppings)
      ? item.toppings.map(function (topping) { return cleanText_(topping.name, 30); }).filter(Boolean)
      : [];
    const drinkWithToppings = toppings.length
      ? drinkName + '（加' + toppings.join('、') + '）'
      : drinkName;
    for (let i = 0; i < qty; i += 1) {
      rows.push([customerName, drinkWithToppings, sugar, ice, unitPrice, orderId, submittedAt]);
    }
  });
  if (!rows.length) throw new Error('訂單沒有有效飲料品項。');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrdersSheet_();
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, ORDER_HEADERS.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return { success: true, orderId: orderId, count: rows.length };
}

function listOrders() {
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, ORDER_HEADERS.length).getValues();
  const grouped = {};
  rows.forEach(function (row, index) {
    const name = String(row[0] || '').trim();
    const drink = String(row[1] || '').trim();
    if (!name || !drink) return;
    const id = String(row[5] || ('legacy-' + index));
    if (!grouped[id]) {
      grouped[id] = { id: id, name: name, count: 0, total: 0, items: [], at: row[6] instanceof Date ? row[6].toISOString() : String(row[6] || '') };
    }
    const order = grouped[id];
    order.count += 1;
    order.total += Number(row[4]) || 0;
    const existing = order.items.find(function (item) {
      return item.name === drink && item.sugar === String(row[2] || '') && item.ice === String(row[3] || '') && item.unitPrice === (Number(row[4]) || 0);
    });
    if (existing) existing.qty += 1;
    else order.items.push({ name: drink, sugar: String(row[2] || ''), ice: String(row[3] || ''), unitPrice: Number(row[4]) || 0, qty: 1 });
  });
  return Object.keys(grouped).map(function (id) { return grouped[id]; });
}

function clearOrders(token) {
  getManagerEmail_(token);
  const sheet = getOrdersSheet_();
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, ORDER_HEADERS.length).clearContent();
  }
  return true;
}

function getManagerEmail_(token) {
  const value = String(token || '');
  const email = value ? CacheService.getScriptCache().get('manager:' + value) : null;
  if (!email) throw new Error('管理者登入已逾時，請重新登入。');
  return email;
}

function getOrdersSheet_() {
  const properties = PropertiesService.getScriptProperties();
  const spreadsheetId = properties.getProperty('SPREADSHEET_ID');
  const spreadsheet = spreadsheetId
    ? SpreadsheetApp.openById(spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('找不到試算表，請設定 SPREADSHEET_ID。');
  let sheet = spreadsheet.getSheetByName(ORDER_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(ORDER_SHEET_NAME);
    sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange('E:E').setNumberFormat('$#,##0');
    sheet.getRange('G:G').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  return sheet;
}

function cleanText_(value, maxLength) {
  return String(value == null ? '' : value).replace(/[<>\u0000-\u001f]/g, '').trim().slice(0, maxLength);
}
