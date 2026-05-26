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
      .createHtmlOutput(APP_HTML)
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


var APP_HTML = `<!doctype html>
<html lang="ru">
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>Юнит-экономика отдела продаж</title>
    <style>
:root {
  --bg: #eef3f6;
  --panel: #ffffff;
  --panel-soft: #f7fafc;
  --ink: #172033;
  --muted: #667487;
  --line: #d7e0e8;
  --primary: #174466;
  --primary-2: #246b86;
  --accent: #3d8f79;
  --warn: #b55345;
  --good: #1f7a5a;
  --shadow: 0 18px 45px rgba(23, 32, 51, 0.12);
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  min-height: 100vh;
  background: var(--bg);
  color: var(--ink);
  font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  letter-spacing: 0;
}

button,
input,
select {
  font: inherit;
}

button {
  cursor: pointer;
}

.app-shell {
  display: grid;
  grid-template-columns: 220px minmax(0, 1fr);
  min-height: 100vh;
}

.sidebar {
  display: flex;
  flex-direction: column;
  gap: 20px;
  padding: 18px 16px;
  background: #122c43;
  color: #ffffff;
}

.brand {
  display: flex;
  align-items: center;
  gap: 10px;
}

.brand-mark {
  display: grid;
  place-items: center;
  width: 38px;
  height: 38px;
  border-radius: 8px;
  background: #e8f3ef;
  color: #17324d;
  font-weight: 800;
}

.brand h1 {
  margin: 0;
  font-size: 17px;
  line-height: 1.1;
}

.brand p,
.eyebrow {
  margin: 4px 0 0;
  color: rgba(255, 255, 255, 0.66);
  font-size: 12px;
}

.nav {
  display: grid;
  gap: 8px;
}

.nav-item,
.ghost-button,
.danger-button,
.entry-form button {
  min-height: 42px;
  border: 0;
  border-radius: 8px;
  font-weight: 700;
}

.nav-item {
  padding: 0 12px;
  text-align: left;
  background: transparent;
  color: rgba(255, 255, 255, 0.74);
  font-size: 15px;
}

.nav-item.active,
.nav-item:hover {
  background: rgba(255, 255, 255, 0.12);
  color: #ffffff;
}

.sidebar-actions {
  display: grid;
  gap: 10px;
  margin-top: auto;
}

.sync-status {
  min-height: 40px;
  width: 100%;
  padding: 10px 12px;
  border: 1px solid rgba(255, 255, 255, 0.14);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.08);
  color: rgba(255, 255, 255, 0.78);
  font-size: 13px;
  font-weight: 700;
  line-height: 1.25;
  text-align: left;
}

.sync-status.ok {
  color: #d7f5e8;
}

.sync-status.error {
  color: #ffd9d4;
}

.ghost-button,
.danger-button {
  display: grid;
  place-items: center;
  padding: 0 12px;
  color: #ffffff;
}

.ghost-button {
  background: rgba(255, 255, 255, 0.12);
}

.danger-button {
  background: rgba(181, 83, 69, 0.92);
}

.import-button input {
  position: absolute;
  width: 1px;
  height: 1px;
  opacity: 0;
  pointer-events: none;
}

.workspace {
  min-width: 0;
  padding: 22px;
}

.topbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 18px;
  margin-bottom: 22px;
}

.topbar .eyebrow {
  color: var(--muted);
  text-transform: uppercase;
  font-weight: 800;
  letter-spacing: 0;
}

.topbar h2 {
  margin: 2px 0 0;
  font-size: 30px;
  line-height: 1.1;
}

.period-control {
  display: grid;
  gap: 6px;
  min-width: 190px;
}

.period-control label {
  color: var(--muted);
  font-size: 12px;
  font-weight: 800;
  text-transform: uppercase;
}

select,
input {
  width: 100%;
  min-height: 42px;
  border: 1px solid var(--line);
  border-radius: 8px;
  padding: 0 12px;
  background: #ffffff;
  color: var(--ink);
}

select:disabled,
input:disabled {
  background: #edf2f6;
  color: #8a98a8;
  cursor: not-allowed;
}

.view {
  display: none;
}

.view.active {
  display: grid;
  gap: 18px;
}

.kpi-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 14px;
}

.kpi-card,
.panel {
  background: var(--panel);
  border: 1px solid var(--line);
  border-radius: 8px;
  box-shadow: var(--shadow);
}

.kpi-card {
  padding: 18px;
}

.kpi-card span {
  display: block;
  color: var(--muted);
  font-size: 13px;
  font-weight: 800;
}

.kpi-card strong {
  display: block;
  margin-top: 8px;
  font-size: 28px;
  line-height: 1.05;
}

.kpi-card.result strong.positive {
  color: var(--good);
}

.kpi-card.result strong.negative {
  color: var(--warn);
}

.dashboard-grid {
  display: grid;
  grid-template-columns: minmax(0, 1.25fr) minmax(360px, 0.75fr);
  gap: 18px;
}

.panel {
  min-width: 0;
  overflow: hidden;
}

.panel-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 16px 18px;
  border-bottom: 1px solid var(--line);
  background: var(--panel-soft);
}

.panel-head h3 {
  margin: 0;
  font-size: 17px;
}

.panel-head span {
  color: var(--muted);
  font-size: 13px;
  font-weight: 700;
}

.employee-bars {
  display: grid;
  gap: 12px;
  padding: 18px;
}

.bar-row {
  display: grid;
  grid-template-columns: 150px minmax(120px, 1fr) 140px;
  align-items: center;
  gap: 12px;
}

.bar-name {
  font-weight: 800;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.bar-track {
  height: 14px;
  border-radius: 999px;
  background: #e6edf1;
  overflow: hidden;
}

.bar-fill {
  width: 0%;
  height: 100%;
  border-radius: inherit;
  background: linear-gradient(90deg, var(--primary-2), var(--accent));
}

.bar-fill.negative {
  background: linear-gradient(90deg, #9f554a, var(--warn));
}

.bar-value {
  text-align: right;
  color: var(--muted);
  font-weight: 800;
}

.month-table-wrap,
.table-wrap {
  overflow: auto;
}

table {
  width: 100%;
  border-collapse: collapse;
}

th,
td {
  min-height: 44px;
  padding: 12px 14px;
  border-bottom: 1px solid var(--line);
  text-align: left;
  vertical-align: middle;
  white-space: nowrap;
}

th {
  background: #f6f9fb;
  color: #4b5c70;
  font-size: 12px;
  text-transform: uppercase;
}

td.money,
td.percent,
td.number {
  text-align: right;
  font-variant-numeric: tabular-nums;
}

.entry-form {
  display: grid;
  grid-template-columns: 1.15fr 0.85fr 1.2fr 0.8fr 0.75fr auto;
  gap: 10px;
  padding: 14px;
  background: var(--panel);
  border: 1px solid var(--line);
  border-radius: 8px;
  box-shadow: var(--shadow);
}

.deal-form {
  grid-template-columns: repeat(4, minmax(150px, 1fr));
  align-items: stretch;
}

.deal-form #dealMembershipCost,
.deal-form #dealLeadSource,
.deal-form #dealComment {
  grid-column: span 2;
}

.deal-form button {
  min-width: 130px;
}

.income-preview {
  display: flex;
  align-items: center;
  min-height: 46px;
  padding: 0 12px;
  border: 1px solid var(--line);
  border-radius: 8px;
  background: #f7fafc;
  color: var(--primary);
  font-weight: 900;
  white-space: nowrap;
}

#dealsView .table-wrap table {
  min-width: 1540px;
}

#expenseForm {
  grid-template-columns: 1.1fr 0.75fr 1.1fr 1.2fr 0.8fr auto;
}

.plan-panel {
  margin-bottom: 18px;
}

.plan-form {
  grid-template-columns: 1.15fr 0.75fr 0.9fr 0.9fr auto;
  border: 0;
  border-bottom: 1px solid var(--line);
  border-radius: 0;
  box-shadow: none;
}

.recurring-panel {
  margin-bottom: 18px;
}

.recurring-form {
  grid-template-columns: 1.15fr 1.25fr 1.35fr 0.9fr auto;
  border: 0;
  border-bottom: 1px solid var(--line);
  border-radius: 0;
  box-shadow: none;
}

.entry-form button {
  padding: 0 20px;
  background: var(--primary);
  color: #ffffff;
}

.row-action {
  width: 34px;
  height: 34px;
  border: 1px solid var(--line);
  border-radius: 8px;
  background: #ffffff;
  color: var(--warn);
  font-weight: 900;
}

.empty-cell {
  height: 80px;
  color: var(--muted);
  text-align: center;
}

.employee-editor {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px;
  padding: 18px;
}

.pnl-grid {
  display: grid;
  grid-template-columns: minmax(320px, 0.9fr) minmax(420px, 1.1fr);
  gap: 18px;
}

.pnl-top-list {
  display: grid;
  gap: 10px;
  padding: 16px;
}

.pnl-top-row {
  display: grid;
  grid-template-columns: 34px minmax(0, 1fr) auto;
  align-items: center;
  gap: 12px;
  min-height: 44px;
  padding: 0 12px;
  border: 1px solid #d8e5dc;
  border-radius: 8px;
  background: #f5fbf8;
}

.pnl-top-row.loss {
  border-color: #efd6d1;
  background: #fff7f5;
}

.pnl-top-row span {
  display: grid;
  place-items: center;
  width: 28px;
  height: 28px;
  border-radius: 999px;
  background: #e3f2ec;
  color: var(--accent);
  font-weight: 900;
}

.pnl-top-row strong {
  overflow: hidden;
  font-weight: 900;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pnl-top-row b {
  color: var(--good);
  font-variant-numeric: tabular-nums;
}

.pnl-top-row.loss b {
  color: var(--warn);
}

.pnl-dynamics {
  display: grid;
  grid-template-columns: repeat(12, minmax(32px, 1fr));
  align-items: end;
  gap: 8px;
  height: 220px;
  padding: 18px;
}

.pnl-month {
  display: grid;
  grid-template-rows: 1fr auto;
  align-items: end;
  gap: 8px;
  height: 100%;
  min-width: 0;
}

.pnl-column {
  width: 100%;
  min-height: 4px;
  border-radius: 8px 8px 2px 2px;
}

.pnl-column.positive {
  background: linear-gradient(180deg, var(--accent), var(--good));
}

.pnl-column.negative {
  background: linear-gradient(180deg, #d98274, var(--warn));
}

.pnl-month span {
  color: var(--muted);
  font-size: 11px;
  font-weight: 800;
  text-align: center;
}

.pnl-table {
  min-width: 1880px;
}

.pnl-table tr.loss-row td {
  background: #fff7f5;
}

.pnl-table tr.profit-row td {
  background: #fbfffd;
}

.employee-field {
  display: grid;
  gap: 6px;
}

.employee-field label {
  color: var(--muted);
  font-size: 12px;
  font-weight: 800;
  text-transform: uppercase;
}

.pricing-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 18px;
}

.price-list {
  display: grid;
}

.price-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  padding: 18px;
  border-bottom: 1px solid var(--line);
}

.price-row:last-child {
  border-bottom: 0;
}

.price-row strong,
.price-row span {
  display: block;
}

.price-row strong {
  font-size: 17px;
}

.price-row span {
  margin-top: 4px;
  color: var(--muted);
  font-size: 13px;
}

.price-row b {
  flex: 0 0 auto;
  min-width: 120px;
  color: var(--primary);
  font-size: 20px;
  text-align: right;
}

@media (max-width: 1100px) {
  .app-shell {
    grid-template-columns: 1fr;
  }

  .sidebar {
    position: static;
  }

  .nav {
    grid-template-columns: repeat(4, minmax(0, 1fr));
  }

  .sidebar-actions,
  .dashboard-grid,
  .pnl-grid,
  .pricing-grid,
  .kpi-grid,
  .entry-form,
  .recurring-form,
  .plan-form,
  #expenseForm {
    grid-template-columns: 1fr;
  }

  .deal-form {
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }

  .deal-form #dealMembershipCost,
  .deal-form #dealLeadSource,
  .deal-form #dealComment {
    grid-column: span 2;
  }

  .bar-row {
    grid-template-columns: 1fr;
  }

  .bar-value {
    text-align: left;
  }
}

@media (max-width: 720px) {
  .workspace,
  .sidebar {
    padding: 16px;
  }

  .topbar {
    align-items: stretch;
    flex-direction: column;
  }

  .nav,
  .employee-editor,
  .deal-form,
  .pnl-dynamics {
    grid-template-columns: 1fr;
  }

  .pnl-dynamics {
    height: auto;
  }

  .pnl-month {
    grid-template-columns: 52px 1fr;
    grid-template-rows: auto;
    align-items: center;
  }

  .pnl-column {
    height: 12px !important;
  }

  .deal-form #dealMembershipCost,
  .deal-form #dealLeadSource,
  .deal-form #dealComment {
    grid-column: auto;
  }

  .kpi-card strong {
    font-size: 24px;
  }
}

    </style>
  </head>
  <body>
    <div class="app-shell">
      <aside class="sidebar">
        <div class="brand">
          <span class="brand-mark">UE</span>
          <div>
            <h1>Юнит-экономика</h1>
            <p>Отдел продаж</p>
          </div>
        </div>
        <nav class="nav" aria-label="Разделы">
          <button class="nav-item active" data-view="dashboard">Сводка</button>
          <button class="nav-item" data-view="deals">Сделки</button>
          <button class="nav-item" data-view="expenses">Расходы</button>
          <button class="nav-item" data-view="pnl">PNL сотрудников</button>
          <button class="nav-item" data-view="pricing">Ценники</button>
          <button class="nav-item" data-view="employees">Сотрудники</button>
        </nav>
        <div class="sidebar-actions">
          <button class="sync-status" id="syncStatus" type="button">Google Sheets: подключение v2</button>
          <button class="ghost-button" id="saveToCloud">Сохранить в Google</button>
          <button class="ghost-button" id="exportJson">Экспорт JSON</button>
          <button class="ghost-button" id="exportCsv">Экспорт CSV</button>
          <label class="ghost-button import-button">
            Импорт JSON
            <input id="importData" type="file" accept="application/json">
          </label>
          <button class="danger-button" id="resetDemo">Очистить</button>
        </div>
      </aside>

      <main class="workspace">
        <header class="topbar">
          <div>
            <p class="eyebrow">Рабочая панель</p>
            <h2 id="viewTitle">Сводка</h2>
          </div>
          <div class="period-control">
            <label for="periodFilter">Период</label>
            <select id="periodFilter"></select>
          </div>
        </header>

        <section class="view active" id="dashboardView">
          <div class="kpi-grid">
            <article class="kpi-card">
              <span>Оборот продаж</span>
              <strong id="kpiRevenue">0 ₽</strong>
            </article>
            <article class="kpi-card">
              <span>Доход отдела</span>
              <strong id="kpiDeptIncome">0 ₽</strong>
            </article>
            <article class="kpi-card">
              <span>Все расходы</span>
              <strong id="kpiExpenses">0 ₽</strong>
            </article>
            <article class="kpi-card result">
              <span>Результат</span>
              <strong id="kpiProfit">0 ₽</strong>
            </article>
          </div>

          <div class="dashboard-grid">
            <section class="panel chart-panel">
              <div class="panel-head">
                <h3>Сотрудники</h3>
                <span id="summaryMeta">8 сотрудников</span>
              </div>
              <div class="employee-bars" id="employeeBars"></div>
            </section>

            <section class="panel">
              <div class="panel-head">
                <h3>Месяцы</h3>
                <span>Доход и расходы</span>
              </div>
              <div class="month-table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Месяц</th>
                      <th>Доход</th>
                      <th>Расходы</th>
                      <th>Результат</th>
                    </tr>
                  </thead>
                  <tbody id="monthSummaryRows"></tbody>
                </table>
              </div>
            </section>
          </div>
        </section>

        <section class="view" id="dealsView">
          <form class="entry-form deal-form" id="dealForm">
            <input id="dealExternalId" type="text" placeholder="ID сделки">
            <input id="dealSaleDate" type="date" aria-label="Дата продажи">
            <select id="dealEmployee" required></select>
            <select id="dealClub" required></select>
            <select id="dealTariff" required></select>
            <input id="dealMembershipCost" type="number" min="0" step="1" inputmode="decimal" placeholder="Полная стоимость членства">
            <input id="dealCheck" type="number" min="0" step="1" inputmode="decimal" placeholder="Чек">
            <input id="dealRate" type="number" min="0" max="100" step="0.1" value="25" placeholder="Ставка, %">
            <output class="income-preview" id="dealIncomePreview">Доход: 0 ₽</output>
            <select id="dealPaymentType" required></select>
            <input id="dealPaymentCount" type="number" min="1" step="1" inputmode="numeric" value="1" placeholder="Количество платежей">
            <input id="dealLeadSource" type="text" placeholder="Источник лида">
            <input id="dealComment" type="text" placeholder="Комментарий">
            <button type="submit">Добавить</button>
          </form>
          <section class="panel">
            <div class="panel-head">
              <h3>Сделки</h3>
              <span id="dealsCount">0 строк</span>
            </div>
            <div class="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>ID сделки</th>
                    <th>Дата продажи</th>
                    <th>Сотрудник</th>
                    <th>Клуб</th>
                    <th>Тариф</th>
                    <th>Стоимость</th>
                    <th>Чек</th>
                    <th>Ставка</th>
                    <th>Доход компании</th>
                    <th>Тип оплаты</th>
                    <th>Платежей</th>
                    <th>Источник лида</th>
                    <th>Комментарий</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody id="dealRows"></tbody>
              </table>
            </div>
          </section>
        </section>

        <section class="view" id="expensesView">
          <section class="panel recurring-panel">
            <div class="panel-head">
              <h3>Ежемесячные расходы</h3>
              <span id="recurringCount">0 пунктов</span>
            </div>
            <form class="entry-form recurring-form" id="recurringExpenseForm">
              <select id="recurringEmployee" required></select>
              <select id="recurringCategory" required></select>
              <input id="recurringArticle" type="text" placeholder="Статья, например З/П">
              <input id="recurringAmount" type="number" min="0" step="1" inputmode="decimal" placeholder="Сумма в месяц">
              <button type="submit">Добавить</button>
            </form>
            <div class="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Сотрудник</th>
                    <th>Категория</th>
                    <th>Статья</th>
                    <th>Сумма в месяц</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody id="recurringExpenseRows"></tbody>
              </table>
            </div>
          </section>

          <form class="entry-form" id="expenseForm">
            <select id="expenseEmployee" required></select>
            <select id="expenseMonth" required></select>
            <select id="expenseCategory" required></select>
            <input id="expenseArticle" type="text" placeholder="Статья">
            <input id="expenseAmount" type="number" min="0" step="1" inputmode="decimal" placeholder="Сумма">
            <button type="submit">Добавить</button>
          </form>
          <section class="panel">
            <div class="panel-head">
              <h3>Расходы</h3>
              <span id="expensesCount">0 строк</span>
            </div>
            <div class="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Сотрудник</th>
                    <th>Месяц</th>
                    <th>Категория</th>
                    <th>Статья</th>
                    <th>Сумма</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody id="expenseRows"></tbody>
              </table>
            </div>
          </section>
        </section>

        <section class="view" id="employeesView">
          <section class="panel plan-panel">
            <div class="panel-head">
              <h3>Планы и лиды по месяцам</h3>
              <span id="employeePlansCount">0 строк</span>
            </div>
            <form class="entry-form plan-form" id="employeePlanForm">
              <select id="planEmployee" required></select>
              <select id="planMonth" required></select>
              <input id="planSales" type="number" min="0" step="1" inputmode="numeric" placeholder="План продаж">
              <input id="planLeads" type="number" min="0" step="1" inputmode="numeric" placeholder="Количество лидов">
              <button type="submit">Добавить</button>
            </form>
            <div class="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Сотрудник</th>
                    <th>Месяц</th>
                    <th>План продаж</th>
                    <th>Лиды</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody id="employeePlanRows"></tbody>
              </table>
            </div>
          </section>

          <section class="panel">
            <div class="panel-head">
              <h3>Сотрудники</h3>
              <span>8 человек</span>
            </div>
            <div class="employee-editor" id="employeeEditor"></div>
          </section>
        </section>

        <section class="view" id="pnlView">
          <div class="pnl-grid">
            <section class="panel pnl-top-panel">
              <div class="panel-head">
                <h3>Топ прибыльных сотрудников</h3>
                <span id="pnlTopMeta">по чистой прибыли</span>
              </div>
              <div class="pnl-top-list" id="pnlTopRows"></div>
            </section>

            <section class="panel pnl-dynamics-panel">
              <div class="panel-head">
                <h3>Динамика по месяцам</h3>
                <span>чистая прибыль</span>
              </div>
              <div class="pnl-dynamics" id="pnlDynamics"></div>
            </section>
          </div>

          <section class="panel">
            <div class="panel-head">
              <h3>PNL сотрудников</h3>
              <span id="pnlCount">0 сотрудников</span>
            </div>
            <div class="table-wrap">
              <table class="pnl-table">
                <thead>
                  <tr>
                    <th>Менеджер</th>
                    <th>Продажи</th>
                    <th>Выручка компании</th>
                    <th>Факт. поступления</th>
                    <th>Общие расходы</th>
                    <th>Валовая прибыль</th>
                    <th>Чистая прибыль</th>
                    <th>ROI</th>
                    <th>Маржинальность</th>
                    <th>Средний чек</th>
                    <th>CAC / Стоимость продажи</th>
                    <th>CPL</th>
                    <th>Окупаемость лида</th>
                    <th>Конверсия</th>
                    <th>План продаж</th>
                    <th>Факт продаж</th>
                    <th>Выполнение плана</th>
                  </tr>
                </thead>
                <tbody id="pnlRows"></tbody>
              </table>
            </div>
          </section>
        </section>

        <section class="view" id="pricingView">
          <div class="pricing-grid">
            <section class="panel price-panel">
              <div class="panel-head">
                <h3>Закупка лидов от КМ</h3>
                <span>2 статуса</span>
              </div>
              <div class="price-list">
                <div class="price-row">
                  <div>
                    <strong>Готов ко встрече</strong>
                    <span>Лид квалифицирован и готов к контакту</span>
                  </div>
                  <b>15 000 ₽</b>
                </div>
                <div class="price-row">
                  <div>
                    <strong>Готов к подписанию контракта</strong>
                    <span>Лид дошел до этапа подписания</span>
                  </div>
                  <b>30 000 ₽</b>
                </div>
              </div>
            </section>

            <section class="panel price-panel">
              <div class="panel-head">
                <h3>Закупка лидов от лидгена</h3>
                <span>2 статуса</span>
              </div>
              <div class="price-list">
                <div class="price-row">
                  <div>
                    <strong>Готов ко встрече</strong>
                    <span>Лид подтвердил готовность к встрече</span>
                  </div>
                  <b>20 000 ₽</b>
                </div>
                <div class="price-row">
                  <div>
                    <strong>Пришел на встречу</strong>
                    <span>Лид фактически посетил встречу</span>
                  </div>
                  <b>40 000 ₽</b>
                </div>
              </div>
            </section>
          </div>
        </section>
      </main>
    </div>

    <template id="emptyState">
      <tr>
        <td colspan="7" class="empty-cell">Пока нет данных</td>
      </tr>
    </template>

    <script>
const months = [
  "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
  "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
];

const expenseCategories = [
  "Фиксированное вознаграждение",
  "Налоги и взносы",
  "Переменное вознаграждение",
  "Закупка лидов",
  "Мероприятия и амбассадоры",
  "Накладные расходы",
  "Комиссия платформы",
  "Другое",
];

const storageKey = "unitEconomySalesTeamApp";
const cloudApiUrl = "https://script.google.com/macros/s/AKfycbw6Q9zrr6N9HZcPs8iRsLyVEmysqUiMhTI2RGDoaoezAzhG8ysafxanJNYvfb_fWbI/exec";
const defaultCfRate = 0.25;
const cffMembershipIncome = 181000;
const clubs = ["CF", "CFF"];
const tariffs = ["Федеральный", "Региональный"];
const paymentTypes = ["Полная", "Рассрочка"];
const leadExpenseCategory = "Закупка лидов";

const state = loadState();
let isLoadingCloud = false;

const els = {
  viewTitle: document.getElementById("viewTitle"),
  periodFilter: document.getElementById("periodFilter"),
  kpiRevenue: document.getElementById("kpiRevenue"),
  kpiDeptIncome: document.getElementById("kpiDeptIncome"),
  kpiExpenses: document.getElementById("kpiExpenses"),
  kpiProfit: document.getElementById("kpiProfit"),
  employeeBars: document.getElementById("employeeBars"),
  monthSummaryRows: document.getElementById("monthSummaryRows"),
  dealForm: document.getElementById("dealForm"),
  expenseForm: document.getElementById("expenseForm"),
  recurringExpenseForm: document.getElementById("recurringExpenseForm"),
  employeePlanForm: document.getElementById("employeePlanForm"),
  dealRows: document.getElementById("dealRows"),
  expenseRows: document.getElementById("expenseRows"),
  recurringExpenseRows: document.getElementById("recurringExpenseRows"),
  employeePlanRows: document.getElementById("employeePlanRows"),
  pnlRows: document.getElementById("pnlRows"),
  pnlTopRows: document.getElementById("pnlTopRows"),
  pnlDynamics: document.getElementById("pnlDynamics"),
  dealsCount: document.getElementById("dealsCount"),
  expensesCount: document.getElementById("expensesCount"),
  recurringCount: document.getElementById("recurringCount"),
  employeePlansCount: document.getElementById("employeePlansCount"),
  pnlCount: document.getElementById("pnlCount"),
  syncStatus: document.getElementById("syncStatus"),
  employeeEditor: document.getElementById("employeeEditor"),
  summaryMeta: document.getElementById("summaryMeta"),
  saveToCloud: document.getElementById("saveToCloud"),
  exportJson: document.getElementById("exportJson"),
  exportCsv: document.getElementById("exportCsv"),
  importData: document.getElementById("importData"),
  resetDemo: document.getElementById("resetDemo"),
};

init();

function init() {
  hydrateStaticSelects();
  bindNavigation();
  bindForms();
  bindActions();
  updateDealFormMode();
  render();
  loadCloudData();
}

function loadState() {
  const fallback = {
    employees: Array.from({ length: 8 }, (_, i) => \`Сотрудник \${i + 1}\`),
    deals: [],
    expenses: [],
    recurringExpenses: [],
    employeePlans: [],
  };

  try {
    const saved = JSON.parse(readLocalState());
    if (!saved) return fallback;
    return {
      employees: normalizeEmployees(saved.employees),
      deals: Array.isArray(saved.deals) ? saved.deals.map(normalizeDeal) : [],
      expenses: Array.isArray(saved.expenses) ? saved.expenses.map(normalizeExpense) : [],
      recurringExpenses: Array.isArray(saved.recurringExpenses) ? saved.recurringExpenses.map(normalizeRecurringExpense) : [],
      employeePlans: Array.isArray(saved.employeePlans) ? saved.employeePlans.map(normalizeEmployeePlan) : [],
    };
  } catch {
    return fallback;
  }
}

function normalizeDeal(deal) {
  const club = deal.club || (deal.model === "fixedPerParticipant" ? "CFF" : "CF");
  const saleDate = deal.saleDate || "";
  return {
    ...deal,
    dealId: deal.dealId || deal.externalId || "",
    saleDate,
    employee: deal.employee || "",
    month: deal.month || monthFromDate(saleDate),
    club,
    tariff: deal.tariff || "Федеральный",
    membershipCost: Number(deal.membershipCost || deal.fullMembershipCost || 0),
    model: deal.model || "percent",
    client: deal.client || "",
    check: Number(deal.check || 0),
    rate: Number(deal.rate || defaultCfRate),
    participants: Math.max(1, Number(deal.participants || 1)),
    fixedAmount: Number(deal.fixedAmount || cffMembershipIncome),
    paymentType: deal.paymentType || "Полная",
    paymentCount: Math.max(1, Number(deal.paymentCount || 1)),
    leadSource: deal.leadSource || "",
    comment: deal.comment || deal.client || "",
  };
}

function normalizeExpense(expense) {
  return {
    ...expense,
    amount: Number(expense.amount || 0),
  };
}

function normalizeRecurringExpense(expense) {
  return {
    ...expense,
    amount: Number(expense.amount || 0),
  };
}

function normalizeEmployeePlan(plan) {
  return {
    ...plan,
    id: plan.id || crypto.randomUUID(),
    employee: plan.employee || "",
    month: plan.month || months[0],
    planSales: Number(plan.planSales || 0),
    leads: Number(plan.leads || 0),
  };
}

function normalizeState(data) {
  return {
    employees: normalizeEmployees(data && data.employees),
    deals: Array.isArray(data && data.deals) ? data.deals.map(normalizeDeal) : [],
    expenses: Array.isArray(data && data.expenses) ? data.expenses.map(normalizeExpense) : [],
    recurringExpenses: Array.isArray(data && data.recurringExpenses)
      ? data.recurringExpenses.map(normalizeRecurringExpense)
      : [],
    employeePlans: Array.isArray(data && data.employeePlans)
      ? data.employeePlans.map(normalizeEmployeePlan)
      : [],
  };
}

function normalizeEmployees(list) {
  const clean = Array.isArray(list) ? list.filter(Boolean).slice(0, 8) : [];
  while (clean.length < 8) clean.push(\`Сотрудник \${clean.length + 1}\`);
  return clean;
}

function saveState() {
  writeLocalState(state);
  if (!isLoadingCloud) {
    saveCloudData();
  }
}

function applyState(nextState) {
  const normalized = normalizeState(nextState);
  state.employees = normalized.employees;
  state.deals = normalized.deals;
  state.expenses = normalized.expenses;
  state.recurringExpenses = normalized.recurringExpenses;
  state.employeePlans = normalized.employeePlans;
  writeLocalState(state);
  updateEmployeeSelects();
  render();
}

function readLocalState() {
  try {
    return window.localStorage.getItem(storageKey);
  } catch {
    return null;
  }
}

function writeLocalState(data) {
  try {
    window.localStorage.setItem(storageKey, JSON.stringify(data));
  } catch {
    // В некоторых локальных окнах браузер запрещает localStorage. Google Sheets все равно остается источником данных.
  }
}

function hasBusinessData(data) {
  return Boolean(
    data &&
    (
      (Array.isArray(data.deals) && data.deals.length) ||
      (Array.isArray(data.expenses) && data.expenses.length) ||
      (Array.isArray(data.recurringExpenses) && data.recurringExpenses.length) ||
      (Array.isArray(data.employeePlans) && data.employeePlans.length)
    )
  );
}

function setSyncStatus(text, type = "") {
  if (!els.syncStatus) return;
  els.syncStatus.textContent = text;
  els.syncStatus.classList.toggle("ok", type === "ok");
  els.syncStatus.classList.toggle("error", type === "error");
}

function loadCloudData() {
  if (!cloudApiUrl) return;
  setSyncStatus("Google Sheets: загрузка данных");
  isLoadingCloud = true;

  jsonpLoad(cloudApiUrl)
    .then((cloudData) => {
      if (hasBusinessData(cloudData) || !hasBusinessData(state)) {
        applyState(cloudData);
        setSyncStatus("Google Sheets: данные загружены", "ok");
      } else {
        saveCloudData();
        setSyncStatus("Google Sheets: локальные данные отправлены", "ok");
      }
    })
    .catch((error) => {
      setSyncStatus(\`Google Sheets: нет связи (\${error.message})\`, "error");
    })
    .finally(() => {
      isLoadingCloud = false;
    });
}

function saveCloudData() {
  if (!cloudApiUrl) return;
  setSyncStatus("Google Sheets: сохранение");

  postJsonNoCors(cloudApiUrl, state)
    .then(() => setSyncStatus("Google Sheets: сохранено", "ok"))
    .catch((error) => setSyncStatus(\`Google Sheets: ошибка сохранения (\${error.message})\`, "error"));
}

function postJsonNoCors(url, payload) {
  return fetch(url, {
    method: "POST",
    mode: "no-cors",
    headers: {
      "Content-Type": "text/plain;charset=utf-8",
    },
    body: JSON.stringify(payload),
  });
}

function jsonpLoad(url, params = {}) {
  return new Promise((resolve, reject) => {
    const callbackName = \`unitEconomyCallback\${Date.now()}\${Math.round(Math.random() * 100000)}\`;
    const script = document.createElement("script");
    const timeoutId = window.setTimeout(() => {
      cleanup();
      reject(new Error("таймаут"));
    }, 45000);

    function cleanup() {
      window.clearTimeout(timeoutId);
      delete window[callbackName];
      script.remove();
    }

    window[callbackName] = (data) => {
      cleanup();
      resolve(data);
    };

    script.onerror = () => {
      cleanup();
      reject(new Error("ошибка загрузки"));
    };

    const separator = url.includes("?") ? "&" : "?";
    const query = new URLSearchParams({
      ...params,
      callback: callbackName,
      _: Date.now().toString(),
    });
    script.async = true;
    script.src = \`\${url}\${separator}\${query.toString()}\`;
    document.head.appendChild(script);
  });
}

function hydrateStaticSelects() {
  els.periodFilter.innerHTML = optionHtml(["Все месяцы", ...months]);
  fillSelect("dealClub", clubs);
  fillSelect("dealTariff", tariffs);
  fillSelect("dealPaymentType", paymentTypes);
  fillSelect("expenseMonth", months);
  fillSelect("planMonth", months);
  fillSelect("expenseCategory", expenseCategories);
  fillSelect("recurringCategory", expenseCategories);
  updateEmployeeSelects();
}

function updateEmployeeSelects() {
  fillSelect("dealEmployee", state.employees);
  fillSelect("expenseEmployee", state.employees);
  fillSelect("recurringEmployee", state.employees);
  fillSelect("planEmployee", state.employees);
}

function fillSelect(id, values) {
  document.getElementById(id).innerHTML = optionHtml(values);
}

function optionHtml(values) {
  return values.map((value) => \`<option value="\${escapeHtml(value)}">\${escapeHtml(value)}</option>\`).join("");
}

function bindNavigation() {
  document.querySelectorAll(".nav-item").forEach((button) => {
    button.addEventListener("click", () => {
      const view = button.dataset.view;
      document.querySelectorAll(".nav-item").forEach((item) => item.classList.toggle("active", item === button));
      document.querySelectorAll(".view").forEach((section) => section.classList.toggle("active", section.id === \`\${view}View\`));
      els.viewTitle.textContent = button.textContent;
    });
  });
  els.periodFilter.addEventListener("change", render);
}

function bindForms() {
  ["dealClub", "dealCheck", "dealRate", "dealPaymentType"].forEach((id) => {
    const field = document.getElementById(id);
    if (field) field.addEventListener("input", updateDealFormMode);
    if (field) field.addEventListener("change", updateDealFormMode);
  });

  els.dealForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const selectedEmployee = value("dealEmployee");
    const selectedClub = value("dealClub");
    const selectedTariff = value("dealTariff");
    const selectedRate = value("dealRate");
    const selectedPaymentType = value("dealPaymentType");
    const selectedPaymentCount = value("dealPaymentCount") || "1";
    const saleDate = value("dealSaleDate");
    const rate = selectedClub === "CF" ? numberValue("dealRate") / 100 : defaultCfRate;
    const deal = {
      id: crypto.randomUUID(),
      dealId: value("dealExternalId"),
      saleDate,
      employee: selectedEmployee,
      month: monthFromDate(saleDate) || months[new Date().getMonth()],
      club: selectedClub,
      tariff: selectedTariff,
      membershipCost: numberValue("dealMembershipCost"),
      check: numberValue("dealCheck"),
      rate,
      paymentType: selectedPaymentType,
      paymentCount: Math.max(1, numberValue("dealPaymentCount")),
      leadSource: value("dealLeadSource"),
      comment: value("dealComment"),
      model: selectedClub === "CFF" ? "fixedPerParticipant" : "percent",
      participants: 1,
      fixedAmount: selectedClub === "CFF" ? cffMembershipIncome : 0,
    };
    state.deals.unshift(deal);
    document.getElementById("dealExternalId").value = "";
    document.getElementById("dealMembershipCost").value = "";
    document.getElementById("dealCheck").value = "";
    document.getElementById("dealLeadSource").value = "";
    document.getElementById("dealComment").value = "";
    document.getElementById("dealEmployee").value = selectedEmployee;
    document.getElementById("dealClub").value = selectedClub;
    document.getElementById("dealTariff").value = selectedTariff;
    document.getElementById("dealRate").value = selectedRate || "25";
    document.getElementById("dealPaymentType").value = selectedPaymentType;
    document.getElementById("dealPaymentCount").value = selectedPaymentCount;
    updateDealFormMode();
    saveState();
    render();
  });

  els.expenseForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const selectedEmployee = value("expenseEmployee");
    const selectedMonth = value("expenseMonth");
    const selectedCategory = value("expenseCategory");
    const expense = {
      id: crypto.randomUUID(),
      employee: selectedEmployee,
      month: selectedMonth,
      category: selectedCategory,
      article: value("expenseArticle"),
      amount: numberValue("expenseAmount"),
    };
    state.expenses.unshift(expense);
    document.getElementById("expenseArticle").value = "";
    document.getElementById("expenseAmount").value = "";
    document.getElementById("expenseEmployee").value = selectedEmployee;
    document.getElementById("expenseMonth").value = selectedMonth;
    document.getElementById("expenseCategory").value = selectedCategory;
    saveState();
    render();
  });

  els.recurringExpenseForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const selectedEmployee = value("recurringEmployee");
    const selectedCategory = value("recurringCategory");
    const recurringExpense = {
      id: crypto.randomUUID(),
      employee: selectedEmployee,
      category: selectedCategory,
      article: value("recurringArticle"),
      amount: numberValue("recurringAmount"),
    };
    state.recurringExpenses.unshift(recurringExpense);
    document.getElementById("recurringArticle").value = "";
    document.getElementById("recurringAmount").value = "";
    document.getElementById("recurringEmployee").value = selectedEmployee;
    document.getElementById("recurringCategory").value = selectedCategory;
    saveState();
    render();
  });

  els.employeePlanForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const selectedEmployee = value("planEmployee");
    const selectedMonth = value("planMonth");
    const existing = state.employeePlans.find((plan) => plan.employee === selectedEmployee && plan.month === selectedMonth);
    if (existing) {
      existing.planSales = numberValue("planSales");
      existing.leads = numberValue("planLeads");
    } else {
      state.employeePlans.unshift({
        id: crypto.randomUUID(),
        employee: selectedEmployee,
        month: selectedMonth,
        planSales: numberValue("planSales"),
        leads: numberValue("planLeads"),
      });
    }
    document.getElementById("planEmployee").value = selectedEmployee;
    document.getElementById("planMonth").value = selectedMonth;
    document.getElementById("planSales").value = "";
    document.getElementById("planLeads").value = "";
    saveState();
    render();
  });

  els.dealRows.addEventListener("click", (event) => {
    if (!event.target.matches("[data-delete-deal]")) return;
    state.deals = state.deals.filter((deal) => deal.id !== event.target.dataset.deleteDeal);
    saveState();
    render();
  });

  els.employeePlanRows.addEventListener("click", (event) => {
    if (!event.target.matches("[data-delete-plan]")) return;
    state.employeePlans = state.employeePlans.filter((plan) => plan.id !== event.target.dataset.deletePlan);
    saveState();
    render();
  });

  els.expenseRows.addEventListener("click", (event) => {
    if (!event.target.matches("[data-delete-expense]")) return;
    state.expenses = state.expenses.filter((expense) => expense.id !== event.target.dataset.deleteExpense);
    saveState();
    render();
  });

  els.recurringExpenseRows.addEventListener("click", (event) => {
    if (!event.target.matches("[data-delete-recurring-expense]")) return;
    state.recurringExpenses = state.recurringExpenses.filter((expense) => expense.id !== event.target.dataset.deleteRecurringExpense);
    saveState();
    render();
  });
}

function updateDealFormMode() {
  const club = value("dealClub") || "CF";
  const rateField = document.getElementById("dealRate");
  const paymentCountField = document.getElementById("dealPaymentCount");
  const preview = document.getElementById("dealIncomePreview");
  const isCff = club === "CFF";
  rateField.disabled = isCff;
  rateField.placeholder = isCff ? "Фикс. 181 000 ₽" : "Ставка, %";
  if (!isCff && !rateField.value) rateField.value = "25";

  const isInstallment = value("dealPaymentType") === "Рассрочка";
  paymentCountField.disabled = !isInstallment;
  if (!isInstallment) paymentCountField.value = "1";

  if (!preview) return;
  const check = numberValue("dealCheck");
  const rate = numberValue("dealRate") / 100 || defaultCfRate;
  const income = isCff ? cffMembershipIncome : check * rate;
  preview.textContent = \`Доход: \${money(income)}\`;
}

function bindActions() {
  els.employeeEditor.addEventListener("change", (event) => {
    const index = Number(event.target.dataset.employeeIndex);
    if (Number.isNaN(index)) return;
    const oldName = state.employees[index];
    const newName = event.target.value.trim() || \`Сотрудник \${index + 1}\`;
    state.employees[index] = newName;
    state.deals.forEach((deal) => {
      if (deal.employee === oldName) deal.employee = newName;
    });
    state.expenses.forEach((expense) => {
      if (expense.employee === oldName) expense.employee = newName;
    });
    state.recurringExpenses.forEach((expense) => {
      if (expense.employee === oldName) expense.employee = newName;
    });
    state.employeePlans.forEach((plan) => {
      if (plan.employee === oldName) plan.employee = newName;
    });
    saveState();
    updateEmployeeSelects();
    render();
  });

  els.exportJson.addEventListener("click", exportJson);
  els.exportCsv.addEventListener("click", exportCsv);
  els.saveToCloud.addEventListener("click", saveCloudData);
  els.importData.addEventListener("change", importData);
  els.syncStatus.addEventListener("click", loadCloudData);
  els.resetDemo.addEventListener("click", () => {
    if (!confirm("Очистить все сделки и расходы?")) return;
    state.deals = [];
    state.expenses = [];
    state.recurringExpenses = [];
    state.employeePlans = [];
    saveState();
    render();
  });
}

function render() {
  const period = els.periodFilter.value;
  const filteredDeals = filterByPeriod(state.deals, period);
  const filteredExpenses = getExpensesForPeriod(period);
  const employeeSummary = buildEmployeeSummary(filteredDeals, filteredExpenses);
  const total = employeeSummary.reduce((acc, row) => ({
    dealCount: acc.dealCount + row.dealCount,
    revenue: acc.revenue + row.revenue,
    deptIncome: acc.deptIncome + row.deptIncome,
    expenses: acc.expenses + row.expenses,
  }), { dealCount: 0, revenue: 0, deptIncome: 0, expenses: 0 });

  const profit = total.deptIncome - total.expenses;
  els.kpiRevenue.textContent = money(total.revenue);
  els.kpiDeptIncome.textContent = money(total.deptIncome);
  els.kpiExpenses.textContent = money(total.expenses);
  els.kpiProfit.textContent = money(profit);
  els.kpiProfit.classList.toggle("positive", profit >= 0);
  els.kpiProfit.classList.toggle("negative", profit < 0);
  els.summaryMeta.textContent = \`\${state.employees.length} сотрудников\`;

  renderEmployeeBars(employeeSummary);
  renderMonthRows();
  renderDealRows();
  renderExpenseRows();
  renderRecurringExpenseRows();
  renderEmployeeEditor();
  renderEmployeePlanRows();
  renderPnl();
}

function buildEmployeeSummary(deals, expenses) {
  return state.employees.map((employee) => {
    const employeeDeals = deals.filter((deal) => deal.employee === employee);
    const employeeExpenses = expenses.filter((expense) => expense.employee === employee);
    const revenue = sum(employeeDeals, dealRevenue);
    const deptIncome = sum(employeeDeals, dealIncome);
    const expenseTotal = sum(employeeExpenses, (expense) => expense.amount);
    return {
      employee,
      dealCount: employeeDeals.length,
      revenue,
      deptIncome,
      expenses: expenseTotal,
      profit: deptIncome - expenseTotal,
      expenseShare: deptIncome ? expenseTotal / deptIncome : 0,
    };
  });
}

function renderEmployeeBars(rows) {
  const max = Math.max(...rows.map((row) => Math.abs(row.profit)), 1);
  els.employeeBars.innerHTML = rows.map((row) => {
    const width = Math.round((Math.abs(row.profit) / max) * 100);
    const status = row.profit >= 0 ? "positive" : "negative";
    return \`
      <div class="bar-row">
        <div class="bar-name" title="\${escapeHtml(row.employee)}">\${escapeHtml(row.employee)}</div>
        <div class="bar-track"><div class="bar-fill \${status}" style="width:\${width}%"></div></div>
        <div class="bar-value">\${money(row.profit)}</div>
      </div>
    \`;
  }).join("");
}

function renderMonthRows() {
  els.monthSummaryRows.innerHTML = months.map((month) => {
    const deals = state.deals.filter((deal) => deal.month === month);
    const expenses = getExpensesForPeriod(month);
    const deptIncome = sum(deals, dealIncome);
    const expenseTotal = sum(expenses, (expense) => expense.amount);
    const profit = deptIncome - expenseTotal;
    return \`
      <tr>
        <td>\${month}</td>
        <td class="money">\${money(deptIncome)}</td>
        <td class="money">\${money(expenseTotal)}</td>
        <td class="money">\${money(profit)}</td>
      </tr>
    \`;
  }).join("");
}

function renderDealRows() {
  els.dealsCount.textContent = \`\${state.deals.length} строк\`;
  if (!state.deals.length) {
    els.dealRows.innerHTML = emptyRow(14);
    return;
  }
  els.dealRows.innerHTML = state.deals.map((deal) => \`
    <tr>
      <td>\${escapeHtml(deal.dealId || "—")}</td>
      <td>\${escapeHtml(formatDate(deal.saleDate) || "—")}</td>
      <td>\${escapeHtml(deal.employee)}</td>
      <td>\${escapeHtml(deal.club || "CF")}</td>
      <td>\${escapeHtml(deal.tariff || "Федеральный")}</td>
      <td class="money">\${money(deal.membershipCost)}</td>
      <td class="money">\${money(deal.check)}</td>
      <td class="percent">\${deal.club === "CFF" ? "181 000 ₽" : percent(deal.rate)}</td>
      <td class="money">\${money(dealIncome(deal))}</td>
      <td>\${escapeHtml(deal.paymentType || "Полная")}</td>
      <td class="number">\${deal.paymentCount || 1}</td>
      <td>\${escapeHtml(deal.leadSource || "")}</td>
      <td>\${escapeHtml(deal.comment || "")}</td>
      <td><button class="row-action" data-delete-deal="\${deal.id}" title="Удалить">×</button></td>
    </tr>
  \`).join("");
}

function renderExpenseRows() {
  els.expensesCount.textContent = \`\${state.expenses.length} строк\`;
  if (!state.expenses.length) {
    els.expenseRows.innerHTML = emptyRow(6);
    return;
  }
  els.expenseRows.innerHTML = state.expenses.map((expense) => \`
    <tr>
      <td>\${escapeHtml(expense.employee)}</td>
      <td>\${escapeHtml(expense.month)}</td>
      <td>\${escapeHtml(expense.category)}</td>
      <td>\${escapeHtml(expense.article || "")}</td>
      <td class="money">\${money(expense.amount)}</td>
      <td><button class="row-action" data-delete-expense="\${expense.id}" title="Удалить">×</button></td>
    </tr>
  \`).join("");
}

function renderRecurringExpenseRows() {
  els.recurringCount.textContent = \`\${state.recurringExpenses.length} пунктов\`;
  if (!state.recurringExpenses.length) {
    els.recurringExpenseRows.innerHTML = emptyRow(5);
    return;
  }
  els.recurringExpenseRows.innerHTML = state.recurringExpenses.map((expense) => \`
    <tr>
      <td>\${escapeHtml(expense.employee)}</td>
      <td>\${escapeHtml(expense.category)}</td>
      <td>\${escapeHtml(expense.article || "")}</td>
      <td class="money">\${money(expense.amount)}</td>
      <td><button class="row-action" data-delete-recurring-expense="\${expense.id}" title="Удалить">×</button></td>
    </tr>
  \`).join("");
}

function renderEmployeeEditor() {
  els.employeeEditor.innerHTML = state.employees.map((employee, index) => \`
    <div class="employee-field">
      <label for="employee\${index}">Сотрудник \${index + 1}</label>
      <input id="employee\${index}" data-employee-index="\${index}" value="\${escapeHtml(employee)}">
    </div>
  \`).join("");
}

function renderEmployeePlanRows() {
  els.employeePlansCount.textContent = \`\${state.employeePlans.length} строк\`;
  if (!state.employeePlans.length) {
    els.employeePlanRows.innerHTML = emptyRow(5);
    return;
  }
  els.employeePlanRows.innerHTML = state.employeePlans.map((plan) => \`
    <tr>
      <td>\${escapeHtml(plan.employee)}</td>
      <td>\${escapeHtml(plan.month)}</td>
      <td class="number">\${plan.planSales}</td>
      <td class="number">\${plan.leads}</td>
      <td><button class="row-action" data-delete-plan="\${plan.id}" title="Удалить">×</button></td>
    </tr>
  \`).join("");
}

function renderPnl() {
  const period = els.periodFilter.value;
  const rows = buildPnlRows(period);
  els.pnlCount.textContent = \`\${rows.length} сотрудников\`;
  renderPnlTop(rows);
  renderPnlDynamics();

  if (!rows.length) {
    els.pnlRows.innerHTML = emptyRow(17);
    return;
  }

  els.pnlRows.innerHTML = rows.map((row) => \`
    <tr class="\${row.netProfit < 0 ? "loss-row" : "profit-row"}">
      <td>\${escapeHtml(row.employee)}</td>
      <td class="number">\${row.sales}</td>
      <td class="money">\${money(row.companyRevenue)}</td>
      <td class="money">\${money(row.actualReceipts)}</td>
      <td class="money">\${money(row.totalExpenses)}</td>
      <td class="money">\${money(row.grossProfit)}</td>
      <td class="money">\${money(row.netProfit)}</td>
      <td class="percent">\${metricPercent(row.roi)}</td>
      <td class="percent">\${metricPercent(row.margin)}</td>
      <td class="money">\${money(row.averageCheck)}</td>
      <td class="money">\${money(row.saleCost)}</td>
      <td class="money">\${metricMoney(row.cpl)}</td>
      <td class="number">\${metricRatio(row.leadPayback)}</td>
      <td class="percent">\${metricPercent(row.conversion)}</td>
      <td class="number">\${row.planSales}</td>
      <td class="number">\${row.factSales}</td>
      <td class="percent">\${metricPercent(row.planCompletion)}</td>
    </tr>
  \`).join("");
}

function renderPnlTop(rows) {
  const topRows = [...rows]
    .sort((a, b) => b.netProfit - a.netProfit)
    .slice(0, 5);

  els.pnlTopRows.innerHTML = topRows.map((row, index) => \`
    <div class="pnl-top-row \${row.netProfit < 0 ? "loss" : ""}">
      <span>\${index + 1}</span>
      <strong>\${escapeHtml(row.employee)}</strong>
      <b>\${money(row.netProfit)}</b>
    </div>
  \`).join("");
}

function renderPnlDynamics() {
  const monthRows = months.map((month) => {
    const netProfit = sum(buildPnlRows(month), (row) => row.netProfit);
    return { month, netProfit };
  });
  const max = Math.max(...monthRows.map((row) => Math.abs(row.netProfit)), 1);

  els.pnlDynamics.innerHTML = monthRows.map((row) => {
    const height = Math.max(4, Math.round((Math.abs(row.netProfit) / max) * 100));
    return \`
      <div class="pnl-month" title="\${escapeHtml(row.month)}: \${money(row.netProfit)}">
        <div class="pnl-column \${row.netProfit < 0 ? "negative" : "positive"}" style="height:\${height}%"></div>
        <span>\${escapeHtml(row.month.slice(0, 3))}</span>
      </div>
    \`;
  }).join("");
}

function filterByPeriod(rows, period) {
  if (!period || period === "Все месяцы") return rows;
  return rows.filter((row) => row.month === period);
}

function monthFromDate(dateString) {
  if (!dateString) return "";
  const date = parseDateValue(dateString);
  if (!date) return "";
  return months[date.getMonth()] || "";
}

function formatDate(dateString) {
  if (!dateString) return "";
  const date = parseDateValue(dateString);
  if (!date) return "";
  return new Intl.DateTimeFormat("ru-RU").format(date);
}

function parseDateValue(value) {
  if (value instanceof Date) return Number.isNaN(value.getTime()) ? null : value;
  const text = String(value);
  const date = new Date(text.includes("T") ? text : \`\${text}T00:00:00\`);
  return Number.isNaN(date.getTime()) ? null : date;
}

function getExpensesForPeriod(period) {
  const oneTimeExpenses = filterByPeriod(state.expenses, period);
  const repeatCount = !period || period === "Все месяцы" ? months.length : 1;
  const recurringExpenses = state.recurringExpenses.map((expense) => ({
    ...expense,
    month: period && period !== "Все месяцы" ? period : "Каждый месяц",
    amount: expense.amount * repeatCount,
    recurring: true,
  }));
  return [...oneTimeExpenses, ...recurringExpenses];
}

function buildPnlRows(period) {
  const periodMonths = getPeriodMonths(period);
  const expenses = getExpensesForPeriod(period);
  const deals = state.deals.filter((deal) => periodMonths.includes(deal.month));
  const plans = state.employeePlans.filter((plan) => periodMonths.includes(plan.month));

  return state.employees.map((employee) => {
    const employeeDeals = deals.filter((deal) => deal.employee === employee);
    const employeeExpenses = expenses.filter((expense) => expense.employee === employee);
    const employeePlans = plans.filter((plan) => plan.employee === employee);
    const sales = employeeDeals.length;
    const companyRevenue = sum(employeeDeals, dealIncome);
    const actualReceipts = sum(employeeDeals, dealRevenue);
    const totalExpenses = sum(employeeExpenses, (expense) => expense.amount);
    const leadExpenses = sum(
      employeeExpenses.filter((expense) => expense.category === leadExpenseCategory),
      (expense) => expense.amount,
    );
    const leads = sum(employeePlans, (plan) => plan.leads);
    const planSales = sum(employeePlans, (plan) => plan.planSales);
    const netProfit = companyRevenue - totalExpenses;

    return {
      employee,
      sales,
      companyRevenue,
      actualReceipts,
      totalExpenses,
      grossProfit: companyRevenue - leadExpenses,
      netProfit,
      roi: totalExpenses ? netProfit / totalExpenses : null,
      margin: companyRevenue ? netProfit / companyRevenue : null,
      averageCheck: sales ? actualReceipts / sales : 0,
      saleCost: sales ? totalExpenses / sales : 0,
      cpl: leads ? leadExpenses / leads : null,
      leadPayback: leadExpenses ? companyRevenue / leadExpenses : null,
      conversion: leads ? sales / leads : null,
      planSales,
      factSales: sales,
      planCompletion: planSales ? sales / planSales : null,
    };
  });
}

function getPeriodMonths(period) {
  if (!period || period === "Все месяцы") return months;
  return [period];
}

function value(id) {
  return document.getElementById(id).value.trim();
}

function numberValue(id) {
  const rawValue = document.getElementById(id).value || "0";
  const normalized = rawValue
    .replace(/\\s/g, "")
    .replace("₽", "")
    .replace(",", ".");
  return Number(normalized) || 0;
}

function sum(rows, selector) {
  return rows.reduce((total, row) => total + selector(row), 0);
}

function dealIncome(deal) {
  if (deal.club === "CFF") {
    return cffMembershipIncome;
  }
  return Number(deal.check || 0) * Number(deal.rate || 0);
}

function dealRevenue(deal) {
  if (deal.club === "CFF" || deal.model === "fixedPerParticipant") {
    return Number(deal.check || 0) || dealIncome(deal);
  }
  return Number(deal.check || 0);
}

function money(value) {
  return new Intl.NumberFormat("ru-RU", {
    style: "currency",
    currency: "RUB",
    maximumFractionDigits: 0,
  }).format(value || 0);
}

function metricMoney(value) {
  return value === null || Number.isNaN(value) ? "—" : money(value);
}

function metricPercent(value) {
  return value === null || Number.isNaN(value) ? "—" : percent(value);
}

function metricRatio(value) {
  if (value === null || Number.isNaN(value)) return "—";
  return \`\${new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 1 }).format(value)}×\`;
}

function percent(value) {
  return new Intl.NumberFormat("ru-RU", {
    style: "percent",
    maximumFractionDigits: 1,
  }).format(value || 0);
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function emptyRow(colspan) {
  return \`<tr><td colspan="\${colspan}" class="empty-cell">Пока нет данных</td></tr>\`;
}

function exportJson() {
  const payload = JSON.stringify(state, null, 2);
  download("unit-economy-data.json", payload, "application/json");
}

function exportCsv() {
  const dealsCsv = toCsv([
    [
      "ID сделки",
      "Дата продажи",
      "Сотрудник",
      "Клуб",
      "Тариф",
      "Полная стоимость членства",
      "Чек",
      "Ставка",
      "Доход компании",
      "Тип оплаты",
      "Количество платежей",
      "Источник лида",
      "Комментарий",
    ],
    ...state.deals.map((deal) => [
      deal.dealId,
      deal.saleDate,
      deal.employee,
      deal.club,
      deal.tariff,
      deal.membershipCost,
      deal.check,
      deal.club === "CFF" ? cffMembershipIncome : deal.rate,
      dealIncome(deal),
      deal.paymentType,
      deal.paymentCount,
      deal.leadSource,
      deal.comment,
    ]),
  ]);
  const expensesCsv = toCsv([
    ["Сотрудник", "Месяц", "Категория", "Статья", "Сумма", "Тип"],
    ...state.expenses.map((expense) => [
      expense.employee,
      expense.month,
      expense.category,
      expense.article,
      expense.amount,
      "Разовый",
    ]),
    ...state.recurringExpenses.map((expense) => [
      expense.employee,
      "Каждый месяц",
      expense.category,
      expense.article,
      expense.amount,
      "Ежемесячный",
    ]),
  ]);
  const plansCsv = toCsv([
    ["Сотрудник", "Месяц", "План продаж", "Количество лидов"],
    ...state.employeePlans.map((plan) => [
      plan.employee,
      plan.month,
      plan.planSales,
      plan.leads,
    ]),
  ]);
  const pnlCsv = toCsv([
    [
      "Менеджер",
      "Количество продаж",
      "Выручка компании",
      "Фактические поступления",
      "Общие расходы",
      "Валовая прибыль",
      "Чистая прибыль",
      "ROI сотрудника",
      "Маржинальность",
      "Средний чек",
      "Стоимость продажи",
      "CAC",
      "CPL",
      "Окупаемость лида",
      "Конверсия",
      "План продаж",
      "Факт продаж",
      "Выполнение плана %",
    ],
    ...buildPnlRows(els.periodFilter.value).map((row) => [
      row.employee,
      row.sales,
      row.companyRevenue,
      row.actualReceipts,
      row.totalExpenses,
      row.grossProfit,
      row.netProfit,
      row.roi ?? "",
      row.margin ?? "",
      row.averageCheck,
      row.saleCost,
      row.saleCost,
      row.cpl ?? "",
      row.leadPayback ?? "",
      row.conversion ?? "",
      row.planSales,
      row.factSales,
      row.planCompletion ?? "",
    ]),
  ]);
  download("unit-economy-deals.csv", dealsCsv, "text/csv;charset=utf-8");
  download("unit-economy-expenses.csv", expensesCsv, "text/csv;charset=utf-8");
  download("unit-economy-plans.csv", plansCsv, "text/csv;charset=utf-8");
  download("unit-economy-pnl.csv", pnlCsv, "text/csv;charset=utf-8");
}

function importData(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    try {
      const imported = JSON.parse(reader.result);
      const normalized = normalizeState(imported);
      state.employees = normalized.employees;
      state.deals = normalized.deals;
      state.expenses = normalized.expenses;
      state.recurringExpenses = normalized.recurringExpenses;
      state.employeePlans = normalized.employeePlans;
      saveState();
      updateEmployeeSelects();
      render();
    } catch {
      alert("Не удалось импортировать файл");
    }
  };
  reader.readAsText(file);
  event.target.value = "";
}

function toCsv(rows) {
  return rows.map((row) => row.map((cell) => \`"\${String(cell ?? "").replaceAll('"', '""')}"\`).join(",")).join("\\n");
}

function download(fileName, content, mime) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.click();
  URL.revokeObjectURL(url);
}

    </script>
  </body>
</html>
`;
