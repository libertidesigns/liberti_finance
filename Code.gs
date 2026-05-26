// ============================================================
//  Finance — Google Apps Script Backend
//  Zkopíruj celý tento soubor do Google Apps Script,
//  nasaď jako Web App (Execute as: Me, Access: Anyone),
//  zkopíruj URL a vlož do nastavení aplikace.
// ============================================================

const SHEETS = {
  ACCOUNTS: 'Accounts',
  TRANSACTIONS: 'Transactions',
  CATEGORIES: 'Categories',
  BUDGETS: 'Budgets',
  GOALS: 'Goals',
  RECURRING: 'Recurring',
  SETTINGS: 'Settings'
};

// ── HTTP handlers ────────────────────────────────────────────

function doGet(e) {
  try {
    initSheets();
    const action = e.parameter.action || 'getData';
    let result;
    if (action === 'getData') result = getData();
    else if (action === 'getTransactions') result = getTransactions(e.parameter.months || 3);
    else result = { error: 'Unknown action' };
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

function doPost(e) {
  try {
    initSheets();
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    let result;

    if (action === 'addTransaction')       result = addTransaction(body);
    else if (action === 'updateTransaction')  result = updateTransaction(body);
    else if (action === 'deleteTransaction')  result = deleteRow(SHEETS.TRANSACTIONS, body.id);
    else if (action === 'addAccount')         result = addAccount(body);
    else if (action === 'updateAccount')      result = updateAccount(body);
    else if (action === 'deleteAccount')      result = deleteRow(SHEETS.ACCOUNTS, body.id);
    else if (action === 'addCategory')        result = addCategory(body);
    else if (action === 'updateCategory')     result = updateCategory(body);
    else if (action === 'deleteCategory')     result = deleteRow(SHEETS.CATEGORIES, body.id);
    else if (action === 'addBudget')          result = addBudget(body);
    else if (action === 'updateBudget')       result = updateBudget(body);
    else if (action === 'deleteBudget')       result = deleteRow(SHEETS.BUDGETS, body.id);
    else if (action === 'addGoal')            result = addGoal(body);
    else if (action === 'updateGoal')         result = updateGoal(body);
    else if (action === 'deleteGoal')         result = deleteRow(SHEETS.GOALS, body.id);
    else if (action === 'addToGoal')          result = addToGoal(body);
    else if (action === 'addRecurring')       result = addRecurring(body);
    else if (action === 'updateRecurring')    result = updateRecurring(body);
    else if (action === 'deleteRecurring')    result = deleteRow(SHEETS.RECURRING, body.id);
    else if (action === 'processRecurring')   result = processRecurring();
    else if (action === 'updateSettings')     result = updateSettings(body.settings);
    else result = { error: 'Unknown action' };

    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Init ─────────────────────────────────────────────────────

function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ensureSheet(ss, SHEETS.ACCOUNTS,
    ['id','name','type','balance','color','icon','createdAt']);

  ensureSheet(ss, SHEETS.TRANSACTIONS,
    ['id','date','amount','type','categoryId','accountId','note','recurringId','createdAt']);

  ensureSheet(ss, SHEETS.CATEGORIES,
    ['id','name','icon','type','color']);

  ensureSheet(ss, SHEETS.BUDGETS,
    ['id','categoryId','amount','month','year']);

  ensureSheet(ss, SHEETS.GOALS,
    ['id','name','targetAmount','currentAmount','deadline','color','icon','note','createdAt']);

  ensureSheet(ss, SHEETS.RECURRING,
    ['id','name','amount','type','categoryId','accountId','dayOfMonth','active','note','lastProcessed']);

  ensureSheet(ss, SHEETS.SETTINGS,
    ['key','value']);

  // Seed default categories if empty
  const catSheet = ss.getSheetByName(SHEETS.CATEGORIES);
  if (catSheet.getLastRow() <= 1) seedCategories(catSheet);

  // Seed default accounts if empty
  const accSheet = ss.getSheetByName(SHEETS.ACCOUNTS);
  if (accSheet.getLastRow() <= 1) seedAccounts(accSheet);
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#1F2024')
      .setFontColor('#E6E6E8');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function seedCategories(sheet) {
  const cats = [
    [uid(),'LIBERTI','briefcase','both','#D4A843'],
    [uid(),'Nákup','shopping-cart','expense','#2563EB'],
    [uid(),'Zábava','star','expense','#8B5CF6'],
    [uid(),'Restaurace','utensils','expense','#F59E0B'],
    [uid(),'Investice','trending-up','expense','#22C55E'],
    [uid(),'Bydlení','home','expense','#6B7280'],
    [uid(),'Doprava','car','expense','#EF4444'],
    [uid(),'Zdraví','heart','expense','#EC4899'],
    [uid(),'Příjem','wallet','income','#22C55E'],
  ];
  cats.forEach(r => sheet.appendRow(r));
}

function seedAccounts(sheet) {
  const now = new Date().toISOString();
  const accs = [
    [uid(),'Běžný účet','bank',0,'#2563EB','bank',now],
    [uid(),'Spořicí účet','savings',0,'#22C55E','piggy-bank',now],
    [uid(),'Hotovost','cash',0,'#D4A843','banknotes',now],
  ];
  accs.forEach(r => sheet.appendRow(r));
}

// ── Read ─────────────────────────────────────────────────────

function getData() {
  return {
    accounts:     sheetToObjects(SHEETS.ACCOUNTS),
    categories:   sheetToObjects(SHEETS.CATEGORIES),
    budgets:      sheetToObjects(SHEETS.BUDGETS),
    goals:        sheetToObjects(SHEETS.GOALS),
    recurring:    sheetToObjects(SHEETS.RECURRING),
    settings:     settingsToObject(),
    transactions: getTransactions(3)
  };
}

function getTransactions(months) {
  const all = sheetToObjects(SHEETS.TRANSACTIONS);
  const cutoff = new Date();
  cutoff.setMonth(cutoff.getMonth() - parseInt(months));
  return all.filter(t => new Date(t.date) >= cutoff);
}

// ── Transactions ─────────────────────────────────────────────

function addTransaction(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.TRANSACTIONS);
  const id = uid();
  const now = new Date().toISOString();
  sheet.appendRow([
    id,
    body.date || now.split('T')[0],
    Number(body.amount),
    body.type,
    body.categoryId,
    body.accountId,
    body.note || '',
    body.recurringId || '',
    now
  ]);
  // Update account balance
  adjustBalance(body.accountId, body.type === 'income' ? Number(body.amount) : -Number(body.amount));
  return { success: true, id };
}

function updateTransaction(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.TRANSACTIONS);
  const old = findById(sheet, body.id);
  if (!old) return { error: 'Not found' };
  // Reverse old balance effect
  const oldRow = old.row;
  const oldData = old.data;
  adjustBalance(oldData.accountId, oldData.type === 'income' ? -Number(oldData.amount) : Number(oldData.amount));
  // Update row
  sheet.getRange(oldRow, 1, 1, 9).setValues([[
    body.id,
    body.date,
    Number(body.amount),
    body.type,
    body.categoryId,
    body.accountId,
    body.note || '',
    body.recurringId || '',
    oldData.createdAt
  ]]);
  // Apply new balance effect
  adjustBalance(body.accountId, body.type === 'income' ? Number(body.amount) : -Number(body.amount));
  return { success: true };
}

// ── Accounts ─────────────────────────────────────────────────

function addAccount(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCOUNTS);
  const id = uid();
  const now = new Date().toISOString();
  sheet.appendRow([id, body.name, body.type || 'bank', Number(body.balance || 0), body.color || '#2563EB', body.icon || 'bank', now]);
  return { success: true, id };
}

function updateAccount(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCOUNTS);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  sheet.getRange(found.row, 1, 1, 7).setValues([[
    body.id, body.name, body.type, Number(body.balance), body.color, body.icon, found.data.createdAt
  ]]);
  return { success: true };
}

function adjustBalance(accountId, delta) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCOUNTS);
  const found = findById(sheet, accountId);
  if (!found) return;
  const newBal = Number(found.data.balance) + delta;
  sheet.getRange(found.row, 4).setValue(newBal);
}

// ── Categories ───────────────────────────────────────────────

function addCategory(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CATEGORIES);
  const id = uid();
  sheet.appendRow([id, body.name, body.icon || 'tag', body.type || 'both', body.color || '#A1A1AA']);
  return { success: true, id };
}

function updateCategory(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CATEGORIES);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  sheet.getRange(found.row, 1, 1, 5).setValues([[body.id, body.name, body.icon, body.type, body.color]]);
  return { success: true };
}

// ── Budgets ──────────────────────────────────────────────────

function addBudget(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.BUDGETS);
  const id = uid();
  sheet.appendRow([id, body.categoryId, Number(body.amount), Number(body.month), Number(body.year)]);
  return { success: true, id };
}

function updateBudget(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.BUDGETS);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  sheet.getRange(found.row, 1, 1, 5).setValues([[body.id, body.categoryId, Number(body.amount), Number(body.month), Number(body.year)]]);
  return { success: true };
}

// ── Goals ────────────────────────────────────────────────────

function addGoal(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.GOALS);
  const id = uid();
  const now = new Date().toISOString();
  sheet.appendRow([id, body.name, Number(body.targetAmount), Number(body.currentAmount || 0), body.deadline || '', body.color || '#D4A843', body.icon || 'target', body.note || '', now]);
  return { success: true, id };
}

function updateGoal(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.GOALS);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  sheet.getRange(found.row, 1, 1, 9).setValues([[
    body.id, body.name, Number(body.targetAmount), Number(body.currentAmount),
    body.deadline || '', body.color, body.icon, body.note || '', found.data.createdAt
  ]]);
  return { success: true };
}

function addToGoal(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.GOALS);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  const newAmt = Number(found.data.currentAmount) + Number(body.amount);
  sheet.getRange(found.row, 4).setValue(newAmt);
  return { success: true, currentAmount: newAmt };
}

// ── Recurring ────────────────────────────────────────────────

function addRecurring(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.RECURRING);
  const id = uid();
  sheet.appendRow([id, body.name, Number(body.amount), body.type, body.categoryId, body.accountId, Number(body.dayOfMonth), body.active !== false, body.note || '', '']);
  return { success: true, id };
}

function updateRecurring(body) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.RECURRING);
  const found = findById(sheet, body.id);
  if (!found) return { error: 'Not found' };
  sheet.getRange(found.row, 1, 1, 10).setValues([[
    body.id, body.name, Number(body.amount), body.type, body.categoryId, body.accountId,
    Number(body.dayOfMonth), body.active !== false, body.note || '', found.data.lastProcessed || ''
  ]]);
  return { success: true };
}

function processRecurring() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.RECURRING);
  const recurring = sheetToObjects(SHEETS.RECURRING);
  const today = new Date();
  const thisMonth = today.getMonth() + 1;
  const thisYear = today.getFullYear();
  const added = [];

  recurring.forEach(r => {
    if (r.active === false || r.active === 'FALSE') return;
    const lastProc = r.lastProcessed ? new Date(r.lastProcessed) : null;
    if (lastProc && lastProc.getMonth() + 1 === thisMonth && lastProc.getFullYear() === thisYear) return;
    if (today.getDate() < Number(r.dayOfMonth)) return;

    const dateStr = `${thisYear}-${String(thisMonth).padStart(2,'0')}-${String(r.dayOfMonth).padStart(2,'0')}`;
    addTransaction({ date: dateStr, amount: r.amount, type: r.type, categoryId: r.categoryId, accountId: r.accountId, note: r.name, recurringId: r.id });

    const found = findById(sheet, r.id);
    if (found) sheet.getRange(found.row, 10).setValue(new Date().toISOString());
    added.push(r.id);
  });

  return { success: true, processed: added.length };
}

// ── Settings ─────────────────────────────────────────────────

function settingsToObject() {
  const rows = sheetToObjects(SHEETS.SETTINGS);
  const obj = {};
  rows.forEach(r => { obj[r.key] = r.value; });
  return obj;
}

function updateSettings(settings) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SETTINGS);
  const data = sheetToObjects(SHEETS.SETTINGS);
  Object.entries(settings).forEach(([key, value]) => {
    const existing = data.find(r => r.key === key);
    if (existing) {
      const found = findById(sheet, key, 0); // col 0 = key
      if (found) sheet.getRange(found.row, 2).setValue(value);
    } else {
      sheet.appendRow([key, value]);
    }
  });
  return { success: true };
}

// ── Helpers ──────────────────────────────────────────────────

function sheetToObjects(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const [headers, ...rows] = sheet.getDataRange().getValues();
  return rows
    .filter(r => r[0] !== '')
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = r[i]; });
      return obj;
    });
}

function findById(sheet, id, col) {
  const idCol = col !== undefined ? col : 0;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      const obj = {};
      headers.forEach((h, j) => { obj[h] = data[i][j]; });
      return { row: i + 1, data: obj };
    }
  }
  return null;
}

function deleteRow(sheetName, id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const found = findById(sheet, id);
  if (!found) return { error: 'Not found' };
  sheet.deleteRow(found.row);
  return { success: true };
}

function uid() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}
