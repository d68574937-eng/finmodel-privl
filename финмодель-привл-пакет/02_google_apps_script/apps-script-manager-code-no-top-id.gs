var API_VERSION = 'unit-economy-manager-page-2026-05-25-deal-fields';
var CF_RATE = 0.25;
var CFF_MEMBERSHIP_INCOME = 181000;

var MONTHS = [
  'Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
  'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'
];

var SHEETS = {
  employees: ['name'],
  deals: ['id', 'dealId', 'saleDate', 'employee', 'month', 'club', 'tariff', 'membershipCost', 'check', 'rate', 'paymentType', 'paymentCount', 'leadSource', 'comment', 'model', 'client', 'participants', 'fixedAmount'],
  expenses: ['id', 'employee', 'month', 'category', 'article', 'amount'],
  recurringExpenses: ['id', 'employee', 'category', 'article', 'amount']
};

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  var callback = e && e.parameter && e.parameter.callback;
  var data;

  if (!action && !callback) {
    try {
      return HtmlService
        .createHtmlOutput(renderManagerPage_())
        .setTitle('Юнит-экономика отдела продаж')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } catch (error) {
      return HtmlService
        .createHtmlOutput(renderErrorPage_(error))
        .setTitle('Ошибка юнит-экономики')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
  }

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
    var payload = parsePayload_(e);
    saveData_(payload);
    data = { ok: true, savedAt: new Date().toISOString() };
    return callback ? jsonp_(callback, data) : json_(data);
  }

  data = loadData_();
  return callback ? jsonp_(callback, data) : json_(data);
}

function doPost(e) {
  var payload = parsePayload_(e);
  saveData_(payload);
  return json_({ ok: true, savedAt: new Date().toISOString() });
}

function renderManagerPage_() {
  var data = normalizeState_(loadData_());
  var totals = getTotals_(data);
  var monthRows = MONTHS.map(function(month) {
    return getMonthTotals_(data, month);
  });
  var employeeRows = data.employees.map(function(employee) {
    var income = sum_(data.deals.filter(function(deal) { return deal.employee === employee; }).map(dealIncome_));
    var oneTime = sum_(data.expenses.filter(function(expense) { return expense.employee === employee; }).map(function(expense) { return expense.amount; }));
    var recurring = sum_(data.recurringExpenses.filter(function(expense) { return expense.employee === employee; }).map(function(expense) { return expense.amount; })) * 12;
    return { name: employee, result: income - oneTime - recurring };
  });
  var maxLoss = Math.max.apply(null, employeeRows.map(function(row) { return Math.abs(row.result); }).concat([1]));

  return '<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<style>' + managerCss_() + '</style></head><body>' +
    '<aside><div class="brand">UE</div><h1>Юнит-экономика</h1><p>Отдел продаж</p><nav><a href="#summary">Сводка</a><a href="#employees">Сотрудники</a><a href="#months">Месяцы</a></nav><span>Google Sheets: данные загружены</span></aside>' +
    '<main id="summary"><p class="eyebrow">Рабочая панель</p><h2>Сводка</h2>' +
    '<section class="kpis">' +
    kpi_('Оборот продаж', totals.revenue) +
    kpi_('Доход отдела', totals.income) +
    kpi_('Все расходы', totals.expenses) +
    kpi_('Результат', totals.result, true) +
    '</section>' +
    '<section class="grid">' +
    '<article class="panel" id="employees"><header><h3>Сотрудники</h3><b>' + data.employees.length + ' сотрудников</b></header>' +
    employeeRows.map(function(row) {
      var width = Math.max(4, Math.round(Math.abs(row.result) / maxLoss * 100));
      return '<div class="bar-row"><strong>' + esc_(row.name) + '</strong><div><i style="width:' + width + '%"></i></div><em>' + money_(row.result) + '</em></div>';
    }).join('') + '</article>' +
    '<article class="panel" id="months"><header><h3>Месяцы</h3><b>Доход и расходы</b></header><table><thead><tr><th>Месяц</th><th>Доход</th><th>Расходы</th><th>Результат</th></tr></thead><tbody>' +
    monthRows.map(function(row) {
      return '<tr><td>' + esc_(row.month) + '</td><td>' + money_(row.income) + '</td><td>' + money_(row.expenses) + '</td><td class="' + (row.result < 0 ? 'bad' : 'good') + '">' + money_(row.result) + '</td></tr>';
    }).join('') + '</tbody></table></article>' +
    '</section><p class="stamp">Обновлено: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm') + '</p></main></body></html>';
}

function renderErrorPage_(error) {
  return '<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<style>body{margin:0;background:#eef3f6;color:#172033;font-family:system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;padding:28px}.box{max-width:760px;background:white;border:1px solid #d7e0e8;border-radius:8px;padding:24px;box-shadow:0 18px 45px rgba(23,32,51,.08)}h1{margin:0 0 12px;font-size:28px}.message{white-space:pre-wrap;background:#f7fafc;border:1px solid #d7e0e8;border-radius:8px;padding:14px;color:#b55345;font-weight:800}</style></head><body>' +
    '<div class="box"><h1>Не удалось собрать страницу</h1><p>Apps Script открылся, но при чтении или расчете данных возникла ошибка.</p>' +
    '<div class="message">' + esc_(error && error.stack ? error.stack : error) + '</div></div></body></html>';
}

function kpi_(label, value, isResult) {
  return '<article class="kpi"><span>' + label + '</span><strong class="' + (isResult && value < 0 ? 'bad' : 'good') + '">' + money_(value) + '</strong></article>';
}

function managerCss_() {
  return 'body{margin:0;background:#eef3f6;color:#172033;font-family:Inter,system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}aside{position:fixed;inset:0 auto 0 0;width:260px;background:#17314a;color:white;padding:28px;box-sizing:border-box}aside .brand{width:52px;height:52px;border-radius:8px;background:#e9f6f2;color:#17314a;display:grid;place-items:center;font-weight:900;margin-bottom:18px}aside h1{font-size:24px;margin:0}aside p{color:#b8c7d5;margin:4px 0 28px}nav{display:grid;gap:10px;margin-bottom:40px}nav a{color:#d9e5ef;text-decoration:none;font-weight:800;padding:13px 14px;border-radius:8px;background:rgba(255,255,255,.08)}aside span{position:absolute;left:28px;right:28px;bottom:28px;border:1px solid rgba(255,255,255,.18);border-radius:8px;padding:12px;color:#d8f4e9;font-weight:800}main{margin-left:260px;padding:34px}.eyebrow{text-transform:uppercase;color:#667487;font-weight:900;letter-spacing:.04em;margin:0}h2{font-size:42px;margin:2px 0 28px}.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px}.kpi,.panel{background:white;border:1px solid #d7e0e8;border-radius:8px;box-shadow:0 18px 45px rgba(23,32,51,.08)}.kpi{padding:22px}.kpi span{display:block;color:#667487;font-weight:900;margin-bottom:8px}.kpi strong{font-size:32px}.grid{display:grid;grid-template-columns:1.4fr 1fr;gap:18px;margin-top:18px}.panel{padding:0;overflow:hidden}.panel header{display:flex;justify-content:space-between;align-items:center;padding:20px 22px;border-bottom:1px solid #d7e0e8}.panel h3{margin:0;font-size:22px}.panel b{color:#667487}.bar-row{display:grid;grid-template-columns:180px 1fr 120px;gap:14px;align-items:center;padding:9px 22px}.bar-row strong,.bar-row em{font-style:normal;font-weight:900}.bar-row div{height:16px;border-radius:999px;background:#e8eff3;overflow:hidden}.bar-row i{display:block;height:100%;background:#a95a4d;border-radius:999px}table{width:100%;border-collapse:collapse}th,td{text-align:left;padding:14px 16px;border-bottom:1px solid #d7e0e8;font-weight:800}th{color:#667487;text-transform:uppercase;font-size:13px}.bad{color:#b55345}.good{color:#1f7a5a}.stamp{color:#667487;font-weight:800}@media(max-width:900px){aside{position:static;width:auto}aside span{position:static;display:block;margin-top:20px}main{margin-left:0;padding:20px}.kpis,.grid{grid-template-columns:1fr}.bar-row{grid-template-columns:1fr}.kpi strong{font-size:30px}h2{font-size:36px}}';
}

function getTotals_(data) {
  var revenue = sum_(data.deals.map(dealRevenue_));
  var income = sum_(data.deals.map(dealIncome_));
  var expenses = sum_(MONTHS.map(function(month) { return getMonthTotals_(data, month).expenses; }));
  return { revenue: revenue, income: income, expenses: expenses, result: income - expenses };
}

function getMonthTotals_(data, month) {
  var income = sum_(data.deals.filter(function(deal) { return deal.month === month; }).map(dealIncome_));
  var oneTime = sum_(data.expenses.filter(function(expense) { return expense.month === month; }).map(function(expense) { return expense.amount; }));
  var recurring = sum_(data.recurringExpenses.map(function(expense) { return expense.amount; }));
  return { month: month, income: income, expenses: oneTime + recurring, result: income - oneTime - recurring };
}

function dealIncome_(deal) {
  if (deal.club === 'CFF') return CFF_MEMBERSHIP_INCOME;
  return deal.check * deal.rate;
}

function dealRevenue_(deal) {
  if (deal.club === 'CFF' || deal.model === 'fixedPerParticipant') return deal.check || dealIncome_(deal);
  return deal.check;
}

function normalizeState_(data) {
  return {
    employees: normalizeEmployees_(data && data.employees),
    deals: (data.deals || []).map(function(deal) {
      deal.club = deal.club || (deal.model === 'fixedPerParticipant' ? 'CFF' : 'CF');
      deal.month = deal.month || monthFromDate_(deal.saleDate);
      deal.check = Number(deal.check || 0);
      deal.rate = Number(deal.rate || CF_RATE);
      deal.participants = Math.max(1, Number(deal.participants || 1));
      deal.fixedAmount = Number(deal.fixedAmount || CFF_MEMBERSHIP_INCOME);
      deal.membershipCost = Number(deal.membershipCost || 0);
      deal.paymentCount = Math.max(1, Number(deal.paymentCount || 1));
      return deal;
    }),
    expenses: (data.expenses || []).map(function(expense) {
      expense.amount = Number(expense.amount || 0);
      return expense;
    }),
    recurringExpenses: (data.recurringExpenses || []).map(function(expense) {
      expense.amount = Number(expense.amount || 0);
      return expense;
    })
  };
}

function monthFromDate_(value) {
  if (!value) return '';
  var date = new Date(String(value));
  if (isNaN(date.getTime())) return '';
  return MONTHS[date.getMonth()] || '';
}

function normalizeEmployees_(list) {
  var clean = Array.isArray(list) ? list.filter(Boolean).slice(0, 8) : [];
  while (clean.length < 8) clean.push('Сотрудник ' + (clean.length + 1));
  return clean;
}

function sum_(numbers) {
  return numbers.reduce(function(total, value) { return total + Number(value || 0); }, 0);
}

function money_(value) {
  return Math.round(Number(value || 0)).toLocaleString('ru-RU') + ' ₽';
}

function esc_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function parsePayload_(e) {
  var payloadText =
    (e && e.parameter && e.parameter.payload) ||
    (e && e.postData && e.postData.contents) ||
    '{}';

  payloadText = String(payloadText).trim();
  var payloadMatch = payloadText.match(/(?:^|&)payload=([^&]*)/);
  if (payloadMatch) {
    payloadText = decodeURIComponent(payloadMatch[1].replace(/\+/g, ' '));
  }

  return JSON.parse(payloadText);
}

function setup() {
  initSheets_();
}

function initSheets_() {
  var ss = SpreadsheetApp.openById('1bpETuxH12jfQTbrh-F2oq18xXdEfNzcZwZtrrZ5gDCU');
  Object.keys(SHEETS).forEach(function(sheetName) {
    var sheet = getOrCreateSheet_(ss, sheetName);
    var headers = SHEETS[sheetName];
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  });
  var employees = Array.from({ length: 8 }, function(_, index) { return ['Сотрудник ' + (index + 1)]; });
  ss.getSheetByName('employees').getRange(2, 1, employees.length, 1).setValues(employees);
}

function loadData_() {
  var ss = SpreadsheetApp.openById('1bpETuxH12jfQTbrh-F2oq18xXdEfNzcZwZtrrZ5gDCU');
  return {
    employees: readObjects_(ss, 'employees').map(function(row) { return row.name; }).filter(Boolean),
    deals: readObjects_(ss, 'deals'),
    expenses: readObjects_(ss, 'expenses'),
    recurringExpenses: readObjects_(ss, 'recurringExpenses')
  };
}

function saveData_(data) {
  var ss = SpreadsheetApp.openById('1bpETuxH12jfQTbrh-F2oq18xXdEfNzcZwZtrrZ5gDCU');
  writeObjects_(ss, 'employees', (data.employees || []).map(function(name) { return { name: name }; }));
  writeObjects_(ss, 'deals', data.deals || []);
  writeObjects_(ss, 'expenses', data.expenses || []);
  writeObjects_(ss, 'recurringExpenses', data.recurringExpenses || []);
}

function readObjects_(ss, sheetName) {
  var sheet = getOrCreateSheet_(ss, sheetName);
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  return values.slice(1)
    .filter(function(row) { return row.some(function(cell) { return cell !== ''; }); })
    .map(function(row) {
      var item = {};
      headers.forEach(function(header, index) {
        item[header] = normalizeValue_(row[index]);
      });
      return item;
    });
}

function writeObjects_(ss, sheetName, rows) {
  var sheet = getOrCreateSheet_(ss, sheetName);
  var headers = SHEETS[sheetName];
  var values = rows.map(function(row) {
    return headers.map(function(header) { return row[header] == null ? '' : row[header]; });
  });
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
