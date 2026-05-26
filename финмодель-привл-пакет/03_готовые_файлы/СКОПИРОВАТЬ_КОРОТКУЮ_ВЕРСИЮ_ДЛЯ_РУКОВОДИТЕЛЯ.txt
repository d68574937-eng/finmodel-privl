var API_VERSION = 'unit-economy-manager-short-2026-05-26-pnl';
var TABLE_ID = '1bpETuxH12jfQTbrh-F2oq18xXdEfNzcZwZtrrZ5gDCU';
var MONTHS = ['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'];
var CF_RATE = 0.25;
var CFF_MEMBERSHIP_INCOME = 181000;
var LEAD_CATEGORY = 'Закупка лидов';
var SHEETS = {
  employees: ['name'],
  deals: ['id','dealId','saleDate','employee','month','club','tariff','membershipCost','check','rate','paymentType','paymentCount','leadSource','comment','model','client','participants','fixedAmount'],
  expenses: ['id','employee','month','category','article','amount'],
  recurringExpenses: ['id','employee','category','article','amount'],
  employeePlans: ['id','employee','month','planSales','leads']
};

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  var callback = e && e.parameter && e.parameter.callback;
  if (!action && !callback) {
    return HtmlService.createHtmlOutput(buildPage_()).setTitle('Юнит-экономика отдела продаж');
  }
  if (action === 'version') return json_({ ok: true, version: API_VERSION });
  var data = loadData_();
  return callback ? jsonp_(callback, data) : json_(data);
}

function buildPage_() {
  try {
    var data = normalize_(loadData_());
    var totals = totals_(data);
    var employeeHtml = data.employees.map(function(name) {
      var income = sum_(data.deals.filter(function(x) { return x.employee === name; }).map(dealIncome_));
      var one = sum_(data.expenses.filter(function(x) { return x.employee === name; }).map(function(x) { return x.amount; }));
      var rec = sum_(data.recurringExpenses.filter(function(x) { return x.employee === name; }).map(function(x) { return x.amount; })) * 12;
      return '<tr><td>' + esc_(name) + '</td><td>' + money_(income - one - rec) + '</td></tr>';
    }).join('');
    var monthHtml = MONTHS.map(function(month) {
      var mt = monthTotals_(data, month);
      return '<tr><td>' + month + '</td><td>' + money_(mt.income) + '</td><td>' + money_(mt.expenses) + '</td><td>' + money_(mt.result) + '</td></tr>';
    }).join('');
    var pnlHtml = pnlRows_(data, null).map(function(row) {
      return '<tr class="' + (row.netProfit < 0 ? 'bad-bg' : '') + '"><td>' + esc_(row.employee) + '</td><td>' + row.sales + '</td><td>' + money_(row.companyRevenue) + '</td><td>' + money_(row.actualReceipts) + '</td><td>' + money_(row.totalExpenses) + '</td><td>' + money_(row.grossProfit) + '</td><td>' + money_(row.netProfit) + '</td><td>' + percent_(row.roi) + '</td><td>' + percent_(row.margin) + '</td><td>' + money_(row.averageCheck) + '</td><td>' + money_(row.saleCost) + '</td><td>' + metricMoney_(row.cpl) + '</td><td>' + ratio_(row.leadPayback) + '</td><td>' + percent_(row.conversion) + '</td><td>' + row.planSales + '</td><td>' + row.factSales + '</td><td>' + percent_(row.planCompletion) + '</td></tr>';
    }).join('');
    return '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>' +
      'body{margin:0;background:#eef3f6;color:#172033;font-family:Arial,sans-serif}.wrap{max-width:1180px;margin:auto;padding:24px}h1{font-size:38px;margin:0 0 20px}.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}.card,.box{background:white;border:1px solid #d7e0e8;border-radius:8px;padding:18px}.card span{display:block;color:#667487;font-weight:bold}.card b{font-size:30px}.cols{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-top:14px}.wide{margin-top:14px;overflow:auto}table{width:100%;border-collapse:collapse}td,th{padding:10px;border-bottom:1px solid #d7e0e8;text-align:left;white-space:nowrap}.bad{color:#b55345}.ok{color:#1f7a5a}.bad-bg td{background:#fff7f5}@media(max-width:800px){.grid,.cols{grid-template-columns:1fr}.wrap{padding:14px}}' +
      '</style></head><body><main class="wrap"><p>Рабочая панель</p><h1>Сводка</h1><section class="grid">' +
      card_('Оборот продаж', totals.revenue) + card_('Доход отдела', totals.income) + card_('Все расходы', totals.expenses) + card_('Результат', totals.result) +
      '</section><section class="cols"><div class="box"><h2>Сотрудники</h2><table><tbody>' + employeeHtml +
      '</tbody></table></div><div class="box"><h2>Месяцы</h2><table><thead><tr><th>Месяц</th><th>Доход</th><th>Расходы</th><th>Результат</th></tr></thead><tbody>' + monthHtml +
      '</tbody></table></div></section><section class="box wide"><h2>PNL сотрудников</h2><table><thead><tr><th>Менеджер</th><th>Продажи</th><th>Выручка компании</th><th>Факт. поступления</th><th>Общие расходы</th><th>Валовая прибыль</th><th>Чистая прибыль</th><th>ROI</th><th>Маржинальность</th><th>Средний чек</th><th>CAC</th><th>CPL</th><th>Окупаемость лида</th><th>Конверсия</th><th>План</th><th>Факт</th><th>Выполнение</th></tr></thead><tbody>' + pnlHtml +
      '</tbody></table></section><p>Google Sheets: данные загружены. Обновлено: ' + new Date().toLocaleString('ru-RU') + '</p></main></body></html>';
  } catch (error) {
    return '<pre style="white-space:pre-wrap;color:#b55345;font:16px monospace">' + esc_(error && error.stack ? error.stack : error) + '</pre>';
  }
}

function card_(label, value) {
  return '<article class="card"><span>' + label + '</span><b class="' + (value < 0 ? 'bad' : 'ok') + '">' + money_(value) + '</b></article>';
}
function totals_(data) {
  var revenue = sum_(data.deals.map(dealRevenue_));
  var income = sum_(data.deals.map(dealIncome_));
  var expenses = sum_(MONTHS.map(function(month) { return monthTotals_(data, month).expenses; }));
  return { revenue: revenue, income: income, expenses: expenses, result: income - expenses };
}
function monthTotals_(data, month) {
  var income = sum_(data.deals.filter(function(x) { return x.month === month; }).map(dealIncome_));
  var one = sum_(data.expenses.filter(function(x) { return x.month === month; }).map(function(x) { return x.amount; }));
  var rec = sum_(data.recurringExpenses.map(function(x) { return x.amount; }));
  return { income: income, expenses: one + rec, result: income - one - rec };
}
function dealIncome_(deal) {
  if (deal.club === 'CFF') return CFF_MEMBERSHIP_INCOME;
  return deal.check * deal.rate;
}
function dealRevenue_(deal) {
  return deal.club === 'CFF' || deal.model === 'fixedPerParticipant' ? (deal.check || dealIncome_(deal)) : deal.check;
}
function normalize_(data) {
  return {
    employees: data.employees && data.employees.length ? data.employees : ['Сотрудник 1','Сотрудник 2','Сотрудник 3','Сотрудник 4','Сотрудник 5','Сотрудник 6','Сотрудник 7','Сотрудник 8'],
    deals: (data.deals || []).map(function(x) {
      x.club = x.club || (x.model === 'fixedPerParticipant' ? 'CFF' : 'CF');
      x.month = x.month || monthFromDate_(x.saleDate);
      x.check = Number(x.check || 0);
      x.rate = Number(x.rate || CF_RATE);
      x.participants = Number(x.participants || 1);
      x.fixedAmount = Number(x.fixedAmount || CFF_MEMBERSHIP_INCOME);
      x.membershipCost = Number(x.membershipCost || 0);
      x.paymentCount = Number(x.paymentCount || 1);
      return x;
    }),
    expenses: (data.expenses || []).map(function(x) { x.amount=Number(x.amount||0); return x; }),
    recurringExpenses: (data.recurringExpenses || []).map(function(x) { x.amount=Number(x.amount||0); return x; }),
    employeePlans: (data.employeePlans || []).map(function(x) { x.planSales=Number(x.planSales||0); x.leads=Number(x.leads||0); return x; })
  };
}
function monthFromDate_(value) {
  if (!value) return '';
  var date = new Date(String(value));
  if (isNaN(date.getTime())) return '';
  return MONTHS[date.getMonth()] || '';
}
function loadData_() {
  var ss = SpreadsheetApp.openById(TABLE_ID);
  return { employees: read_(ss,'employees').map(function(x){return x.name;}).filter(Boolean), deals: read_(ss,'deals'), expenses: read_(ss,'expenses'), recurringExpenses: read_(ss,'recurringExpenses'), employeePlans: read_(ss,'employeePlans') };
}
function read_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) return [];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  return values.slice(1).filter(function(row){return row.some(function(cell){return cell !== '';});}).map(function(row){var item={}; headers.forEach(function(h,i){item[h]=row[i];}); return item;});
}
function sum_(list) { return list.reduce(function(a,b){ return a + Number(b || 0); }, 0); }
function money_(value) { return Math.round(Number(value || 0)).toLocaleString('ru-RU') + ' ₽'; }
function percent_(value) { return value == null || isNaN(value) ? '—' : Math.round(Number(value || 0) * 1000) / 10 + '%'; }
function metricMoney_(value) { return value == null || isNaN(value) ? '—' : money_(value); }
function ratio_(value) { return value == null || isNaN(value) ? '—' : Math.round(Number(value || 0) * 10) / 10 + '×'; }
function esc_(value) { return String(value == null ? '' : value).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }
function json_(data) { return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON); }
function jsonp_(callback, data) { return ContentService.createTextOutput(callback + '(' + JSON.stringify(data) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT); }

function pnlRows_(data, month) {
  var periodMonths = month ? [month] : MONTHS;
  var expenses = data.expenses.filter(function(x) { return periodMonths.indexOf(x.month) >= 0; })
    .concat(data.recurringExpenses.reduce(function(list, x) {
      return list.concat(periodMonths.map(function(m) { return { employee:x.employee, month:m, category:x.category, amount:x.amount }; }));
    }, []));
  var deals = data.deals.filter(function(x) { return periodMonths.indexOf(x.month) >= 0; });
  var plans = data.employeePlans.filter(function(x) { return periodMonths.indexOf(x.month) >= 0; });
  return data.employees.map(function(employee) {
    var employeeDeals = deals.filter(function(x) { return x.employee === employee; });
    var employeeExpenses = expenses.filter(function(x) { return x.employee === employee; });
    var employeePlans = plans.filter(function(x) { return x.employee === employee; });
    var sales = employeeDeals.length;
    var companyRevenue = sum_(employeeDeals.map(dealIncome_));
    var actualReceipts = sum_(employeeDeals.map(dealRevenue_));
    var totalExpenses = sum_(employeeExpenses.map(function(x) { return x.amount; }));
    var leadExpenses = sum_(employeeExpenses.filter(function(x) { return x.category === LEAD_CATEGORY; }).map(function(x) { return x.amount; }));
    var leads = sum_(employeePlans.map(function(x) { return x.leads; }));
    var planSales = sum_(employeePlans.map(function(x) { return x.planSales; }));
    var netProfit = companyRevenue - totalExpenses;
    return { employee: employee, sales: sales, companyRevenue: companyRevenue, actualReceipts: actualReceipts, totalExpenses: totalExpenses, grossProfit: companyRevenue - leadExpenses, netProfit: netProfit, roi: totalExpenses ? netProfit / totalExpenses : null, margin: companyRevenue ? netProfit / companyRevenue : null, averageCheck: sales ? actualReceipts / sales : 0, saleCost: sales ? totalExpenses / sales : 0, cpl: leads ? leadExpenses / leads : null, leadPayback: leadExpenses ? companyRevenue / leadExpenses : null, conversion: leads ? sales / leads : null, planSales: planSales, factSales: sales, planCompletion: planSales ? sales / planSales : null };
  });
}
