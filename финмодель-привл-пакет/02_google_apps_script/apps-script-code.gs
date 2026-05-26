var SPREADSHEET_ID = '1bpETuxH12jfQTbrh-F2oq18xXdEfNzcZwZtrrZ5gDCU';
var API_VERSION = 'unit-economy-api-2026-05-26-pnl';

var SHEETS = {
  employees: ['name'],
  deals: [
    'id',
    'dealId',
    'saleDate',
    'employee',
    'month',
    'club',
    'tariff',
    'membershipCost',
    'check',
    'rate',
    'paymentType',
    'paymentCount',
    'leadSource',
    'comment',
    'model',
    'client',
    'participants',
    'fixedAmount'
  ],
  expenses: [
    'id',
    'employee',
    'month',
    'category',
    'article',
    'amount'
  ],
  recurringExpenses: [
    'id',
    'employee',
    'category',
    'article',
    'amount'
  ],
  employeePlans: [
    'id',
    'employee',
    'month',
    'planSales',
    'leads'
  ]
};

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  const callback = e && e.parameter && e.parameter.callback;

  if (!action && !callback) {
    return HtmlService
      .createHtmlOutputFromFile('Index')
      .setTitle('Юнит-экономика отдела продаж')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  let data;

  if (action === 'init') {
    initSheets_();
    data = { ok: true };
    return callback ? jsonp_(callback, data) : json_(data);
  }

  if (action === 'version') {
    data = { ok: true, version: API_VERSION };
    return callback ? jsonp_(callback, data) : json_(data);
  }

  if (action === 'save') {
    const payload = parsePayload_(e);
    saveData_(payload);
    data = { ok: true, savedAt: new Date().toISOString() };
    return callback ? jsonp_(callback, data) : json_(data);
  }

  data = loadData_();
  return callback ? jsonp_(callback, data) : json_(data);
}

function doPost(e) {
  const payload = parsePayload_(e);
  saveData_(payload);
  return json_({ ok: true, savedAt: new Date().toISOString() });
}

function parsePayload_(e) {
  let payloadText =
    (e && e.parameter && e.parameter.payload) ||
    (e && e.postData && e.postData.contents) ||
    '{}';

  payloadText = String(payloadText).trim();

  const payloadMatch = payloadText.match(/(?:^|&)payload=([^&]*)/);
  if (payloadMatch) {
    payloadText = decodeURIComponent(payloadMatch[1].replace(/\+/g, ' '));
  }

  return JSON.parse(payloadText);
}

function setup() {
  initSheets_();
}

function initSheets_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  Object.keys(SHEETS).forEach((sheetName) => {
    const sheet = getOrCreateSheet_(ss, sheetName);
    const headers = SHEETS[sheetName];
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  });

  const employees = Array.from({ length: 8 }, (_, i) => [`Сотрудник ${i + 1}`]);
  ss.getSheetByName('employees').getRange(2, 1, employees.length, 1).setValues(employees);
}

function loadData_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  return {
    employees: readObjects_(ss, 'employees').map((row) => row.name).filter(Boolean),
    deals: readObjects_(ss, 'deals'),
    expenses: readObjects_(ss, 'expenses'),
    recurringExpenses: readObjects_(ss, 'recurringExpenses'),
    employeePlans: readObjects_(ss, 'employeePlans')
  };
}

function saveData_(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  writeObjects_(ss, 'employees', (data.employees || []).map((name) => ({ name })));
  writeObjects_(ss, 'deals', data.deals || []);
  writeObjects_(ss, 'expenses', data.expenses || []);
  writeObjects_(ss, 'recurringExpenses', data.recurringExpenses || []);
  writeObjects_(ss, 'employeePlans', data.employeePlans || []);
}

function readObjects_(ss, sheetName) {
  const sheet = getOrCreateSheet_(ss, sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0];
  return values.slice(1)
    .filter((row) => row.some((cell) => cell !== ''))
    .map((row) => {
      const item = {};
      headers.forEach((header, index) => {
        item[header] = normalizeValue_(row[index]);
      });
      return item;
    });
}

function writeObjects_(ss, sheetName, rows) {
  const sheet = getOrCreateSheet_(ss, sheetName);
  const headers = SHEETS[sheetName];
  const values = rows.map((row) => headers.map((header) => row[header] ?? ''));

  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);

  if (values.length) {
    sheet.getRange(2, 1, values.length, headers.length).setValues(values);
  }
}

function getOrCreateSheet_(ss, sheetName) {
  return ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
}

function normalizeValue_(value) {
  if (value === '') return '';
  if (typeof value === 'number') return value;
  if (value === 'TRUE') return true;
  if (value === 'FALSE') return false;
  return value;
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonp_(callback, data) {
  return ContentService
    .createTextOutput(callback + '(' + JSON.stringify(data) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
