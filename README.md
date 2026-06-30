// CRM Backend - Google Apps Script
// הדבק קוד זה ב-Apps Script של Google Sheets שלך

const SHEET_NAMES = {
  CLIENTS: 'לקוחות',
  DEALS: 'עסקאות',
  QUOTES: 'הצעות מחיר',
  REMINDERS: 'תזכורות',
  LOG: 'לוג'
};

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const params = e.parameter || {};
  const postData = e.postData ? JSON.parse(e.postData.contents || '{}') : {};
  const data = Object.assign({}, params, postData);
  
  const action = data.action;
  let result;

  try {
    switch(action) {
      // --- CLIENTS ---
      case 'getClients':     result = getClients(); break;
      case 'addClient':      result = addClient(data); break;
      case 'updateClient':   result = updateClient(data); break;
      case 'deleteClient':   result = deleteClient(data.id); break;

      // --- DEALS ---
      case 'getDeals':       result = getDeals(); break;
      case 'addDeal':        result = addDeal(data); break;
      case 'updateDeal':     result = updateDeal(data); break;
      case 'deleteDeal':     result = deleteDeal(data.id); break;

      // --- QUOTES ---
      case 'getQuotes':      result = getQuotes(); break;
      case 'addQuote':       result = addQuote(data); break;
      case 'updateQuote':    result = updateQuote(data); break;

      // --- REMINDERS ---
      case 'getReminders':   result = getReminders(); break;
      case 'addReminder':    result = addReminder(data); break;
      case 'updateReminder': result = updateReminder(data); break;
      case 'deleteReminder': result = deleteReminder(data.id); break;

      // --- SETUP ---
      case 'setup':          result = setupSheets(); break;
      case 'ping':           result = { ok: true, ts: new Date().toISOString() }; break;

      default:
        result = { error: 'פעולה לא מוכרת: ' + action };
    }
  } catch(err) {
    result = { error: err.toString() };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── SETUP ───────────────────────────────────────────────────────────────────

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const configs = [
    {
      name: SHEET_NAMES.CLIENTS,
      headers: ['ID','שם','טלפון','מייל','סוג','חברה','כתובת','הערות','תאריך יצירה']
    },
    {
      name: SHEET_NAMES.DEALS,
      headers: ['ID','לקוח ID','שם עסקה','שלב','ערך משוער','תאריך פתיחה','תאריך סגירה משוער','הערות']
    },
    {
      name: SHEET_NAMES.QUOTES,
      headers: ['ID','לקוח ID','עסקה ID','מספר הצעה','סכום','מע"מ','סטטוס','תאריך','הערות']
    },
    {
      name: SHEET_NAMES.REMINDERS,
      headers: ['ID','לקוח ID','עסקה ID','תאריך','שעה','נושא','הושלם','הערות']
    }
  ];

  configs.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length)
        .setBackground('#1a1a2e')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  });

  return { ok: true, message: 'הגדרות הושלמו בהצלחה' };
}

// ─── HELPERS ─────────────────────────────────────────────────────────────────

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    setupSheets();
    sheet = ss.getSheetByName(name);
  }
  return sheet;
}

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  }).filter(obj => obj['ID']);
}

function generateId() {
  return Date.now().toString(36) + Math.random().toString(36).substr(2, 5);
}

function findRowById(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return i + 1;
  }
  return -1;
}

// ─── CLIENTS ─────────────────────────────────────────────────────────────────

function getClients() {
  return sheetToObjects(getSheet(SHEET_NAMES.CLIENTS));
}

function addClient(data) {
  const sheet = getSheet(SHEET_NAMES.CLIENTS);
  const id = generateId();
  sheet.appendRow([
    id,
    data.name || '',
    data.phone || '',
    data.email || '',
    data.type || 'כללי',
    data.company || '',
    data.address || '',
    data.notes || '',
    new Date().toLocaleDateString('he-IL')
  ]);
  return { ok: true, id };
}

function updateClient(data) {
  const sheet = getSheet(SHEET_NAMES.CLIENTS);
  const row = findRowById(sheet, data.id);
  if (row < 0) return { error: 'לקוח לא נמצא' };
  const vals = [data.id, data.name, data.phone, data.email, data.type, data.company, data.address, data.notes, sheet.getRange(row, 9).getValue()];
  sheet.getRange(row, 1, 1, vals.length).setValues([vals]);
  return { ok: true };
}

function deleteClient(id) {
  const sheet = getSheet(SHEET_NAMES.CLIENTS);
  const row = findRowById(sheet, id);
  if (row < 0) return { error: 'לקוח לא נמצא' };
  sheet.deleteRow(row);
  return { ok: true };
}

// ─── DEALS ───────────────────────────────────────────────────────────────────

function getDeals() {
  return sheetToObjects(getSheet(SHEET_NAMES.DEALS));
}

function addDeal(data) {
  const sheet = getSheet(SHEET_NAMES.DEALS);
  const id = generateId();
  sheet.appendRow([
    id,
    data.clientId || '',
    data.name || '',
    data.stage || 'ליד',
    data.value || 0,
    new Date().toLocaleDateString('he-IL'),
    data.closeDate || '',
    data.notes || ''
  ]);
  return { ok: true, id };
}

function updateDeal(data) {
  const sheet = getSheet(SHEET_NAMES.DEALS);
  const row = findRowById(sheet, data.id);
  if (row < 0) return { error: 'עסקה לא נמצאה' };
  const openDate = sheet.getRange(row, 6).getValue();
  sheet.getRange(row, 1, 1, 8).setValues([[
    data.id, data.clientId, data.name, data.stage,
    data.value || 0, openDate, data.closeDate || '', data.notes || ''
  ]]);
  return { ok: true };
}

function deleteDeal(id) {
  const sheet = getSheet(SHEET_NAMES.DEALS);
  const row = findRowById(sheet, id);
  if (row < 0) return { error: 'עסקה לא נמצאה' };
  sheet.deleteRow(row);
  return { ok: true };
}

// ─── QUOTES ──────────────────────────────────────────────────────────────────

function getQuotes() {
  return sheetToObjects(getSheet(SHEET_NAMES.QUOTES));
}

function addQuote(data) {
  const sheet = getSheet(SHEET_NAMES.QUOTES);
  const id = generateId();
  const quoteNum = 'QT-' + new Date().getFullYear() + '-' + String(sheet.getLastRow()).padStart(3,'0');
  sheet.appendRow([
    id,
    data.clientId || '',
    data.dealId || '',
    quoteNum,
    data.amount || 0,
    data.vat !== false,
    data.status || 'טיוטה',
    new Date().toLocaleDateString('he-IL'),
    data.notes || ''
  ]);
  return { ok: true, id, quoteNum };
}

function updateQuote(data) {
  const sheet = getSheet(SHEET_NAMES.QUOTES);
  const row = findRowById(sheet, data.id);
  if (row < 0) return { error: 'הצעה לא נמצאה' };
  const quoteNum = sheet.getRange(row, 4).getValue();
  const date = sheet.getRange(row, 8).getValue();
  sheet.getRange(row, 1, 1, 9).setValues([[
    data.id, data.clientId, data.dealId, quoteNum,
    data.amount || 0, data.vat !== false, data.status || 'טיוטה', date, data.notes || ''
  ]]);
  return { ok: true };
}

// ─── REMINDERS ───────────────────────────────────────────────────────────────

function getReminders() {
  return sheetToObjects(getSheet(SHEET_NAMES.REMINDERS));
}

function addReminder(data) {
  const sheet = getSheet(SHEET_NAMES.REMINDERS);
  const id = generateId();
  sheet.appendRow([
    id,
    data.clientId || '',
    data.dealId || '',
    data.date || '',
    data.time || '',
    data.subject || '',
    false,
    data.notes || ''
  ]);
  return { ok: true, id };
}

function updateReminder(data) {
  const sheet = getSheet(SHEET_NAMES.REMINDERS);
  const row = findRowById(sheet, data.id);
  if (row < 0) return { error: 'תזכורת לא נמצאה' };
  sheet.getRange(row, 1, 1, 8).setValues([[
    data.id, data.clientId, data.dealId, data.date,
    data.time, data.subject, data.done || false, data.notes || ''
  ]]);
  return { ok: true };
}

function deleteReminder(id) {
  const sheet = getSheet(SHEET_NAMES.REMINDERS);
  const row = findRowById(sheet, id);
  if (row < 0) return { error: 'תזכורת לא נמצאה' };
  sheet.deleteRow(row);
  return { ok: true };
}
