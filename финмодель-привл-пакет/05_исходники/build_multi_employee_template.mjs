import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "/Users/darabyckova/Documents/Codex/2026-05-13/files-mentioned-by-the-user-csv/outputs/multi_employee_template";
const outputPath = `${outputDir}/Шаблон юнит-экономики - 8 сотрудников.xlsx`;

const employees = Array.from({ length: 8 }, (_, i) => `Сотрудник ${i + 1}`);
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

function colName(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - m) / 26);
  }
  return s;
}

function writeMatrix(sheet, startCell, rows) {
  const match = startCell.match(/^([A-Z]+)(\d+)$/);
  const startColNum = match[1].charCodeAt(0) - 64;
  const startRow = Number(match[2]);
  const endCol = colName(startColNum + rows[0].length - 1);
  const endRow = startRow + rows.length - 1;
  sheet.getRange(`${startCell}:${endCol}${endRow}`).values = rows;
}

function addTitle(sheet, title, subtitle, width) {
  const end = colName(width);
  sheet.getRange(`A1:${end}1`).merge();
  sheet.getRange("A1").values = [[title]];
  sheet.getRange("A1").format = {
    fill: "#17324D",
    font: { color: "#FFFFFF", bold: true, size: 18 },
    horizontalAlignment: "left",
    verticalAlignment: "center",
  };
  sheet.getRange(`A2:${end}2`).merge();
  sheet.getRange("A2").values = [[subtitle]];
  sheet.getRange("A2").format = {
    fill: "#EAF1F7",
    font: { color: "#455466", italic: true },
    verticalAlignment: "center",
    wrapText: true,
  };
  sheet.getRange("A1:A2").format.rowHeightPx = 34;
}

function styleHeader(range) {
  range.format = {
    fill: "#17324D",
    font: { color: "#FFFFFF", bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#AFC0CF" },
  };
}

function styleBody(range) {
  range.format = {
    fill: "#FFFFFF",
    font: { color: "#172033" },
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
}

function setMoney(range) {
  range.format.numberFormat = '#,##0 "₽"';
  range.format.horizontalAlignment = "right";
}

function setPercent(range) {
  range.format.numberFormat = "0.0%";
  range.format.horizontalAlignment = "right";
}

await fs.mkdir(outputDir, { recursive: true });
const workbook = Workbook.create();

const dashboard = workbook.worksheets.getOrAdd("Резюме", { renameFirstIfOnlyNewSpreadsheet: true });
const employeesSheet = workbook.worksheets.add("Свод по сотрудникам");
const monthsSheet = workbook.worksheets.add("Свод по месяцам");
const deals = workbook.worksheets.add("Сделки");
const expenses = workbook.worksheets.add("Расходы");
const dictionary = workbook.worksheets.add("Справочник");
const instruction = workbook.worksheets.add("Как заполнять");

for (const sheet of [dashboard, employeesSheet, monthsSheet, deals, expenses, dictionary, instruction]) {
  sheet.showGridLines = false;
}

addTitle(dashboard, "Шаблон юнит-экономики отдела продаж", "Чистая форма на 8 сотрудников. Заполняйте листы «Сделки» и «Расходы», а сводные листы пересчитаются автоматически.", 10);
dashboard.getRange("A4:J4").values = [["Показатель", "Итого", "Комментарий", "", "", "", "", "", "", ""]];
styleHeader(dashboard.getRange("A4:C4"));
dashboard.getRange("A5:C12").values = [
  ["Количество сделок", null, "Считается по заполненным строкам на листе «Сделки»"],
  ["Оборот продаж", null, "Сумма чеков по всем сотрудникам"],
  ["Доход отдела", null, "Чек × ставка дохода отдела"],
  ["Расходы на сотрудников", null, "ЗП, налоги, переменная часть"],
  ["Маркетинг и операционные расходы", null, "Лиды, мероприятия, накладные, комиссия платформы, другое"],
  ["Все расходы", null, "Сумма всех расходов"],
  ["Финансовый результат", null, "Доход отдела минус расходы"],
  ["Рентабельность по доходу отдела", null, "Финансовый результат / доход отдела"],
];
dashboard.getRange("B5:B12").formulas = [
  ["SUM('Свод по сотрудникам'!B5:B12)"],
  ["SUM('Свод по сотрудникам'!C5:C12)"],
  ["SUM('Свод по сотрудникам'!D5:D12)"],
  ["SUM('Свод по сотрудникам'!E5:E12)"],
  ["SUM('Свод по сотрудникам'!F5:F12)"],
  ["SUM('Свод по сотрудникам'!G5:G12)"],
  ["B7-B10"],
  ["IFERROR(B11/B7,0)"],
];
styleBody(dashboard.getRange("A5:C12"));
dashboard.getRange("A5:A12").format.font.bold = true;
setMoney(dashboard.getRange("B6:B11"));
dashboard.getRange("B5").format.numberFormat = "0";
setPercent(dashboard.getRange("B12"));
dashboard.getRange("A4:C12").format.rowHeightPx = 30;

dashboard.getRange("A15:J15").values = [["Сотрудник", "Сделки", "Оборот", "Доход отдела", "Все расходы", "Результат", "Расходы / доход", "", "", ""]];
styleHeader(dashboard.getRange("A15:G15"));
for (let i = 0; i < employees.length; i++) {
  const r = 16 + i;
  dashboard.getRange(`A${r}:G${r}`).formulas = [[
    `'Свод по сотрудникам'!A${5 + i}`,
    `'Свод по сотрудникам'!B${5 + i}`,
    `'Свод по сотрудникам'!C${5 + i}`,
    `'Свод по сотрудникам'!D${5 + i}`,
    `'Свод по сотрудникам'!G${5 + i}`,
    `'Свод по сотрудникам'!H${5 + i}`,
    `'Свод по сотрудникам'!I${5 + i}`,
  ]];
}
styleBody(dashboard.getRange("A16:G23"));
setMoney(dashboard.getRange("C16:F23"));
setPercent(dashboard.getRange("G16:G23"));
dashboard.getRange("A:A").format.columnWidthPx = 230;
dashboard.getRange("B:B").format.columnWidthPx = 130;
dashboard.getRange("C:G").format.columnWidthPx = 140;
dashboard.getRange("H:J").format.columnWidthPx = 36;

dashboard.charts.add("ColumnClustered", {
  title: "Доход отдела и расходы по сотрудникам",
  titleTextStyle: { fontSize: 14, bold: true },
  categories: employees,
  series: [
    { name: "Доход отдела", values: employees.map(() => 0) },
    { name: "Все расходы", values: employees.map(() => 0) },
  ],
  hasLegend: true,
  legend: { position: "bottom" },
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 110 },
  yAxis: { title: { text: "руб." }, majorGridlines: { visible: true } },
  from: { row: 14, col: 7 },
  extent: { widthPx: 560, heightPx: 300 },
});

addTitle(employeesSheet, "Свод по сотрудникам", "Автоматическая сводка по 8 сотрудникам. Имена подтягиваются из листа «Справочник».", 10);
employeesSheet.getRange("A4:J4").values = [["Сотрудник", "Кол-во сделок", "Оборот продаж", "Доход отдела", "Расходы на сотрудника", "Маркетинг и операционные", "Все расходы", "Финансовый результат", "Расходы / доход", "Комментарий"]];
styleHeader(employeesSheet.getRange("A4:J4"));
for (let i = 0; i < employees.length; i++) {
  const r = 5 + i;
  employeesSheet.getRange(`A${r}`).formulas = [[`'Справочник'!A${5 + i}`]];
  employeesSheet.getRange(`B${r}`).formulas = [[`COUNTIF('Сделки'!$A$5:$A$504,A${r})`]];
  employeesSheet.getRange(`C${r}`).formulas = [[`SUMIF('Сделки'!$A$5:$A$504,A${r},'Сделки'!$D$5:$D$504)`]];
  employeesSheet.getRange(`D${r}`).formulas = [[`SUMIF('Сделки'!$A$5:$A$504,A${r},'Сделки'!$F$5:$F$504)`]];
  employeesSheet.getRange(`E${r}`).formulas = [[`SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$A$5:$A$504,A${r},'Расходы'!$C$5:$C$504,"Фиксированное вознаграждение")+SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$A$5:$A$504,A${r},'Расходы'!$C$5:$C$504,"Налоги и взносы")+SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$A$5:$A$504,A${r},'Расходы'!$C$5:$C$504,"Переменное вознаграждение")`]];
  employeesSheet.getRange(`F${r}`).formulas = [[`SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$A$5:$A$504,A${r})-E${r}`]];
  employeesSheet.getRange(`G${r}`).formulas = [[`E${r}+F${r}`]];
  employeesSheet.getRange(`H${r}`).formulas = [[`D${r}-G${r}`]];
  employeesSheet.getRange(`I${r}`).formulas = [[`IFERROR(G${r}/D${r},0)`]];
  employeesSheet.getRange(`J${r}`).values = [[""]];
}
styleBody(employeesSheet.getRange("A5:J12"));
setMoney(employeesSheet.getRange("C5:H12"));
setPercent(employeesSheet.getRange("I5:I12"));
employeesSheet.getRange("A:A").format.columnWidthPx = 190;
employeesSheet.getRange("B:B").format.columnWidthPx = 100;
employeesSheet.getRange("C:H").format.columnWidthPx = 135;
employeesSheet.getRange("I:I").format.columnWidthPx = 120;
employeesSheet.getRange("J:J").format.columnWidthPx = 190;
employeesSheet.freezePanes.freezeRows(4);

addTitle(monthsSheet, "Свод по месяцам", "Автоматическая сводка по всем сотрудникам, чтобы видеть динамику отдела по месяцам.", 9);
monthsSheet.getRange("A4:I4").values = [["Месяц", "Кол-во сделок", "Оборот продаж", "Доход отдела", "Расходы на сотрудников", "Маркетинг и операционные", "Все расходы", "Финансовый результат", "Расходы / доход"]];
styleHeader(monthsSheet.getRange("A4:I4"));
for (let i = 0; i < months.length; i++) {
  const r = 5 + i;
  monthsSheet.getRange(`A${r}`).values = [[months[i]]];
  monthsSheet.getRange(`B${r}`).formulas = [[`COUNTIF('Сделки'!$B$5:$B$504,A${r})`]];
  monthsSheet.getRange(`C${r}`).formulas = [[`SUMIF('Сделки'!$B$5:$B$504,A${r},'Сделки'!$D$5:$D$504)`]];
  monthsSheet.getRange(`D${r}`).formulas = [[`SUMIF('Сделки'!$B$5:$B$504,A${r},'Сделки'!$F$5:$F$504)`]];
  monthsSheet.getRange(`E${r}`).formulas = [[`SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$B$5:$B$504,A${r},'Расходы'!$C$5:$C$504,"Фиксированное вознаграждение")+SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$B$5:$B$504,A${r},'Расходы'!$C$5:$C$504,"Налоги и взносы")+SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$B$5:$B$504,A${r},'Расходы'!$C$5:$C$504,"Переменное вознаграждение")`]];
  monthsSheet.getRange(`F${r}`).formulas = [[`SUMIFS('Расходы'!$E$5:$E$504,'Расходы'!$B$5:$B$504,A${r})-E${r}`]];
  monthsSheet.getRange(`G${r}`).formulas = [[`E${r}+F${r}`]];
  monthsSheet.getRange(`H${r}`).formulas = [[`D${r}-G${r}`]];
  monthsSheet.getRange(`I${r}`).formulas = [[`IFERROR(G${r}/D${r},0)`]];
}
styleBody(monthsSheet.getRange("A5:I16"));
setMoney(monthsSheet.getRange("C5:H16"));
setPercent(monthsSheet.getRange("I5:I16"));
monthsSheet.getRange("A:A").format.columnWidthPx = 120;
monthsSheet.getRange("B:B").format.columnWidthPx = 100;
monthsSheet.getRange("C:H").format.columnWidthPx = 135;
monthsSheet.getRange("I:I").format.columnWidthPx = 120;
monthsSheet.freezePanes.freezeRows(4);

addTitle(deals, "Сделки", "Заполняйте одну строку на одну продажу: сотрудник, месяц, клиент, чек и ставка дохода отдела. Доход отдела посчитается сам.", 7);
deals.getRange("A4:G4").values = [["Сотрудник", "Месяц", "Клиент / участник", "Чек", "Ставка дохода отдела", "Доход отдела", "Комментарий"]];
styleHeader(deals.getRange("A4:G4"));
for (let r = 5; r <= 504; r++) {
  deals.getRange(`A${r}:G${r}`).values = [["", "", "", 0, 0.25, null, ""]];
  deals.getRange(`F${r}`).formulas = [[`IF(D${r}=0,0,D${r}*E${r})`]];
}
styleBody(deals.getRange("A5:G504"));
setMoney(deals.getRange("D5:D504"));
setPercent(deals.getRange("E5:E504"));
setMoney(deals.getRange("F5:F504"));
deals.getRange("A:A").format.columnWidthPx = 180;
deals.getRange("B:B").format.columnWidthPx = 110;
deals.getRange("C:C").format.columnWidthPx = 240;
deals.getRange("D:F").format.columnWidthPx = 130;
deals.getRange("G:G").format.columnWidthPx = 220;
deals.freezePanes.freezeRows(4);

addTitle(expenses, "Расходы", "Заполняйте одну строку на одну статью расходов: сотрудник, месяц, категория, статья и сумма.", 6);
expenses.getRange("A4:F4").values = [["Сотрудник", "Месяц", "Категория", "Статья", "Сумма", "Комментарий"]];
styleHeader(expenses.getRange("A4:F4"));
for (let r = 5; r <= 504; r++) {
  expenses.getRange(`A${r}:F${r}`).values = [["", "", "", "", 0, ""]];
}
styleBody(expenses.getRange("A5:F504"));
setMoney(expenses.getRange("E5:E504"));
expenses.getRange("A:A").format.columnWidthPx = 180;
expenses.getRange("B:B").format.columnWidthPx = 110;
expenses.getRange("C:C").format.columnWidthPx = 230;
expenses.getRange("D:D").format.columnWidthPx = 240;
expenses.getRange("E:E").format.columnWidthPx = 130;
expenses.getRange("F:F").format.columnWidthPx = 220;
expenses.freezePanes.freezeRows(4);

addTitle(dictionary, "Справочник", "Переименуйте сотрудников и используйте одинаковые названия месяцев/категорий при заполнении листов.", 4);
dictionary.getRange("A4:D4").values = [["Сотрудники", "Месяцы", "Категории расходов", "Базовая ставка дохода отдела"]];
styleHeader(dictionary.getRange("A4:D4"));
for (let i = 0; i < 12; i++) {
  dictionary.getRange(`A${5 + i}:D${5 + i}`).values = [[employees[i] ?? "", months[i] ?? "", expenseCategories[i] ?? "", i === 0 ? 0.25 : ""]];
}
styleBody(dictionary.getRange("A5:D16"));
setPercent(dictionary.getRange("D5:D5"));
dictionary.getRange("A:C").format.columnWidthPx = 230;
dictionary.getRange("D:D").format.columnWidthPx = 170;

addTitle(instruction, "Как вести учет", "Короткая памятка для заполнения шаблона.", 4);
instruction.getRange("A4:D4").values = [["Шаг", "Где заполнять", "Что внести", "Что получится"]];
styleHeader(instruction.getRange("A4:D4"));
instruction.getRange("A5:D10").values = [
  ["1", "Справочник", "Переименуйте «Сотрудник 1…8» на реальные ФИО", "Эти имена появятся в сводке и резюме"],
  ["2", "Сделки", "По каждой продаже заполните сотрудника, месяц, клиента, чек и ставку", "Доход отдела посчитается автоматически"],
  ["3", "Расходы", "По каждой трате заполните сотрудника, месяц, категорию, статью и сумму", "Расходы попадут в сводку сотрудника и месяца"],
  ["4", "Резюме", "Ничего не заполняйте", "Это готовый лист для руководителя"],
  ["5", "Свод по сотрудникам", "Ничего не заполняйте", "Показывает эффективность каждого из 8 сотрудников"],
  ["6", "Свод по месяцам", "Ничего не заполняйте", "Показывает динамику отдела по месяцам"],
];
styleBody(instruction.getRange("A5:D10"));
instruction.getRange("A:D").format.wrapText = true;
instruction.getRange("A:A").format.columnWidthPx = 70;
instruction.getRange("B:B").format.columnWidthPx = 170;
instruction.getRange("C:D").format.columnWidthPx = 310;
instruction.getRange("A5:D10").format.rowHeightPx = 48;

const errorScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
console.log(errorScan.ndjson);

const dashboardCheck = await workbook.inspect({
  kind: "table",
  range: "Резюме!A4:G23",
  include: "values,formulas",
  tableMaxRows: 24,
  tableMaxCols: 7,
});
console.log(dashboardCheck.ndjson);

await workbook.render({ sheetName: "Резюме", range: "A1:J24", scale: 1.4 });
await workbook.render({ sheetName: "Свод по сотрудникам", range: "A1:J12", scale: 1.4 });
await workbook.render({ sheetName: "Свод по месяцам", range: "A1:I16", scale: 1.2 });
await workbook.render({ sheetName: "Сделки", range: "A1:G22", scale: 1.1 });
await workbook.render({ sheetName: "Расходы", range: "A1:F22", scale: 1.1 });
await workbook.render({ sheetName: "Справочник", range: "A1:D16", scale: 1.2 });
await workbook.render({ sheetName: "Как заполнять", range: "A1:D10", scale: 1.2 });

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(outputPath);
