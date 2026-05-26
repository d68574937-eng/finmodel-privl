import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "/Users/darabyckova/Documents/Codex/2026-05-13/files-mentioned-by-the-user-csv/outputs/egorov_unit_economy";
const inputCsv = "/Users/darabyckova/Downloads/юнит экономика  - Егоров.csv";
const outputPath = `${outputDir}/Юнит-экономика - Егоров.xlsx`;

const months = ["Декабрь", "Январь", "Февраль", "Март"];

const salesRows = [
  ["Декабрь", "Зверков Максим Александрович", 550000, 0.25, 137500, "из исходного CSV"],
  ["Декабрь", "Скворцов Владимир Викторович", 550000, 0.25, 137500, "из исходного CSV"],
  ["Декабрь", "Гагуа Давид Мерабович", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Декабрь", "Давидов Алексей Ядагович", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Декабрь", "Шамбер Ольга Олеговна", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Декабрь", "Арбатова Лариса Иосифовна", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Декабрь", "Овчинников Степан", 890000, 0.25, 222500, "из исходного CSV"],
  ["Декабрь", "Бабченкова Елена Игоревна", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Декабрь", "Никольская Виктория Викторовна", 400000, 0.25, 100000, "из исходного CSV"],
  ["Январь", "Скляров Дмитрий Сергеевич", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Январь", "Зверков Максим Александрович", 550000, 0.25, 137500, "из исходного CSV"],
  ["Февраль", "Волжанин Александр Леонидович", 890000, 0.25, 222500, "из исходного CSV"],
  ["Февраль", "Степанова Мария Дмитриевна", 790000, 0.25, 197500, "из исходного CSV"],
  ["Февраль", "Бирман Александр Петрович", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Февраль", "Попоски Воислав", 1300000, 0.25, 325000, "из исходного CSV"],
  ["Февраль", "Заячковская Татьяна", 1100000, 0.25, 275000, "из исходного CSV"],
  ["Март", "Петров Филипп", 1100000, 0.25, 275000, "мартовский блок справа"],
  ["Март", "Никольская Виктория", 400000, 0.25, 100000, "мартовский блок справа"],
];

const expenseRows = [
  ["Декабрь", "Фиксированное вознаграждение", "З/П", 120000, "из исходного CSV"],
  ["Декабрь", "Фиксированное вознаграждение", "НДФЛ + соцстрах", 44996, "из исходного CSV"],
  ["Декабрь", "Переменное вознаграждение", "4-6% по сделкам", 337600.04, "итог из исходного CSV"],
  ["Декабрь", "Закупка лидов", "Лиды", 80000, "4 лида по 20 000"],
  ["Декабрь", "Мероприятия и амбассадоры", "Посещенные мероприятия и амбассадоры", 100000, "5 строк по 20 000"],
  ["Декабрь", "Накладные расходы", "Аренда места", 31500, "из исходного CSV"],
  ["Декабрь", "Накладные расходы", "Связь", 1820, "из исходного CSV"],
  ["Декабрь", "Накладные расходы", "Лицензия Wazzup", 4000, "из исходного CSV"],
  ["Декабрь", "Комиссия платформы", "20%", 229500, "из исходного CSV"],
  ["Январь", "Фиксированное вознаграждение", "З/П", 120000, "из исходного CSV"],
  ["Январь", "Фиксированное вознаграждение", "НДФЛ + соцстрах", 44996, "из исходного CSV"],
  ["Январь", "Переменное вознаграждение", "4% по сделкам", 66000, "итог из исходного CSV"],
  ["Январь", "Закупка лидов", "Лиды", 140000, "7 лидов по 20 000"],
  ["Январь", "Закупка лидов", "Доп. сумма из строки исходника", 119320, "строка без подписи в январском блоке"],
  ["Январь", "Накладные расходы", "Аренда места", 31500, "из исходного CSV"],
  ["Январь", "Накладные расходы", "Связь", 1820, "из исходного CSV"],
  ["Январь", "Накладные расходы", "Интеграция TG с Битрикс", 4000, "из исходного CSV"],
  ["Январь", "Комиссия платформы", "20%", 229500, "из исходного CSV"],
  ["Февраль", "Фиксированное вознаграждение", "З/П", 120000, "из исходного CSV"],
  ["Февраль", "Фиксированное вознаграждение", "НДФЛ + соцстрах", 44996, "из исходного CSV"],
  ["Февраль", "Переменное вознаграждение", "4-6% по сделкам", 223000, "итог из исходного CSV"],
  ["Февраль", "Закупка лидов", "Лиды", 140000, "7 лидов по 20 000"],
  ["Февраль", "Накладные расходы", "Аренда места", 31500, "из исходного CSV"],
  ["Февраль", "Накладные расходы", "Связь", 1820, "из исходного CSV"],
  ["Февраль", "Комиссия платформы", "20%", 229500, "из исходного CSV"],
  ["Март", "Переменное вознаграждение", "4-6% по сделкам", 68000, "мартовский блок справа"],
  ["Март", "Закупка лидов", "Лиды", 160000, "мартовский блок справа"],
  ["Март", "Мероприятия и амбассадоры", "Мероприятия 11.03 и 26.03", 24000, "2 платежа по 12 000"],
];

function csvParse(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];
    if (ch === '"' && inQuotes && next === '"') {
      cell += '"';
      i++;
    } else if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (ch === "," && !inQuotes) {
      row.push(cell);
      cell = "";
    } else if ((ch === "\n" || ch === "\r") && !inQuotes) {
      if (ch === "\r" && next === "\n") i++;
      row.push(cell);
      if (row.some((value) => value.trim() !== "")) rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += ch;
    }
  }
  if (cell || row.length) {
    row.push(cell);
    if (row.some((value) => value.trim() !== "")) rows.push(row);
  }
  return rows;
}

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
  const startCol = match[1];
  const startRow = Number(match[2]);
  const endCol = colName(startCol.charCodeAt(0) - 64 + rows[0].length - 1);
  const endRow = startRow + rows.length - 1;
  sheet.getRange(`${startCell}:${endCol}${endRow}`).values = rows;
}

function styleHeader(range) {
  range.format = {
    fill: "#17324D",
    font: { color: "#FFFFFF", bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#B8C2CC" },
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

await fs.mkdir(outputDir, { recursive: true });
const workbook = Workbook.create();

const dashboard = workbook.worksheets.getOrAdd("Резюме", { renameFirstIfOnlyNewSpreadsheet: true });
const summary = workbook.worksheets.add("Свод по месяцам");
const sales = workbook.worksheets.add("Сделки");
const expenses = workbook.worksheets.add("Расходы");
const assumptions = workbook.worksheets.add("Допущения");
const source = workbook.worksheets.add("Исходник CSV");

for (const sheet of [dashboard, summary, sales, expenses, assumptions, source]) {
  sheet.showGridLines = false;
}

addTitle(dashboard, "Юнит-экономика сотрудника отдела продаж: Андрей Егоров", "Данные очищены из исходного CSV. Основной фокус: сколько денег принесено отделу и сколько затрат зафиксировано на сотрудника/канал продаж.", 10);
dashboard.getRange("A4:J4").values = [["Период", "Кол-во сделок", "Оборот продаж", "Доход отдела", "Расходы на сотрудника", "Маркетинг и операционные", "Всего расходов", "Финансовый результат", "Расходы / доход отдела", "Комментарий"]];
styleHeader(dashboard.getRange("A4:J4"));
for (let i = 0; i < months.length; i++) {
  const r = 5 + i;
  dashboard.getRange(`A${r}`).values = [[months[i]]];
  dashboard.getRange(`B${r}`).formulas = [[`COUNTIF('Сделки'!$A$5:$A$22,A${r})`]];
  dashboard.getRange(`C${r}`).formulas = [[`SUMIF('Сделки'!$A$5:$A$22,A${r},'Сделки'!$C$5:$C$22)`]];
  dashboard.getRange(`D${r}`).formulas = [[`SUMIF('Сделки'!$A$5:$A$22,A${r},'Сделки'!$E$5:$E$22)`]];
  dashboard.getRange(`E${r}`).formulas = [[`SUMIFS('Расходы'!$D$5:$D$32,'Расходы'!$A$5:$A$32,A${r},'Расходы'!$B$5:$B$32,"Фиксированное вознаграждение")+SUMIFS('Расходы'!$D$5:$D$32,'Расходы'!$A$5:$A$32,A${r},'Расходы'!$B$5:$B$32,"Переменное вознаграждение")`]];
  dashboard.getRange(`F${r}`).formulas = [[`SUMIFS('Расходы'!$D$5:$D$32,'Расходы'!$A$5:$A$32,A${r})-E${r}`]];
  dashboard.getRange(`G${r}`).formulas = [[`E${r}+F${r}`]];
  dashboard.getRange(`H${r}`).formulas = [[`D${r}-G${r}`]];
  dashboard.getRange(`I${r}`).formulas = [[`IFERROR(G${r}/D${r},0)`]];
  dashboard.getRange(`J${r}`).values = [[i === 3 ? "В марте в исходнике нет фиксированной ЗП/налогов; отражены только найденные расходы." : ""]];
}
dashboard.getRange("A9").values = [["Итого"]];
dashboard.getRange("B9").formulas = [["SUM(B5:B8)"]];
dashboard.getRange("C9:H9").formulas = [["SUM(C5:C8)", "SUM(D5:D8)", "SUM(E5:E8)", "SUM(F5:F8)", "SUM(G5:G8)", "SUM(H5:H8)"]];
dashboard.getRange("I9").formulas = [["IFERROR(G9/D9,0)"]];
dashboard.getRange("J9").values = [["Итог по нормализованным строкам расходов"]];
styleBody(dashboard.getRange("A5:J9"));
dashboard.getRange("A9:J9").format = { fill: "#EAF1F7", font: { bold: true, color: "#17324D" }, borders: { preset: "outside", style: "thin", color: "#9EB2C7" } };
setMoney(dashboard.getRange("C5:H9"));
dashboard.getRange("I5:I9").format.numberFormat = "0.0%";
dashboard.getRange("J5:J9").format.wrapText = true;
dashboard.getRange("A4:J9").format.rowHeightPx = 28;

dashboard.getRange("A12:B12").values = [["Ключевые выводы", "Значение"]];
styleHeader(dashboard.getRange("A12:B12"));
dashboard.getRange("A13:B17").values = [
  ["Оборот продаж, принесенный сотрудником", null],
  ["Доход отдела по модели 25%", null],
  ["Все найденные расходы", null],
  ["Финансовый результат", null],
  ["Рентабельность по доходу отдела", null],
];
dashboard.getRange("B13:B17").formulas = [["C9"], ["D9"], ["G9"], ["H9"], ["IFERROR(H9/D9,0)"]];
styleBody(dashboard.getRange("A13:B17"));
dashboard.getRange("A13:A17").format.font.bold = true;
setMoney(dashboard.getRange("B13:B16"));
dashboard.getRange("B17").format.numberFormat = "0.0%";
dashboard.getRange("A12:B17").format.rowHeightPx = 28;

dashboard.charts.add("ColumnClustered", {
  title: "Доход отдела и расходы по месяцам",
  titleTextStyle: { fontSize: 14, bold: true },
  categories: months,
  series: [
    { name: "Доход отдела", values: [1972500, 412500, 1295000, 375000] },
    { name: "Всего расходов", values: [949416.04, 757136, 790816, 252000] },
  ],
  hasLegend: true,
  legend: { position: "bottom" },
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 120 },
  yAxis: { title: { text: "руб." }, majorGridlines: { visible: true } },
  dataLabels: { showValue: false },
  from: { row: 11, col: 3 },
  extent: { widthPx: 650, heightPx: 330 },
});

dashboard.getRange("A20:J23").values = [
  ["Примечания к чтению", "", "", "", "", "", "", "", "", ""],
  ["1. Доход отдела рассчитан как 25% от чека по каждой сделке, как указано в исходной таблице.", "", "", "", "", "", "", "", "", ""],
  ["2. В расходах оставлены только строки, которые удалось однозначно отнести к месяцу и типу затрат.", "", "", "", "", "", "", "", "", ""],
  ["3. Исходные итоги расходов/прибыли из CSV сохранены в листе «Исходник CSV», но не использованы там, где подпись или месяц неоднозначны.", "", "", "", "", "", "", "", "", ""],
];
dashboard.getRange("A20:J20").merge();
dashboard.getRange("A21:J21").merge();
dashboard.getRange("A22:J22").merge();
dashboard.getRange("A23:J23").merge();
dashboard.getRange("A20").format = { fill: "#F3F6FA", font: { bold: true, color: "#17324D" } };
dashboard.getRange("A21:A23").format = { fill: "#F8FAFC", font: { color: "#455466" }, wrapText: true };

dashboard.getRange("A:A").format.columnWidthPx = 180;
dashboard.getRange("B:B").format.columnWidthPx = 105;
dashboard.getRange("C:H").format.columnWidthPx = 130;
dashboard.getRange("I:I").format.columnWidthPx = 130;
dashboard.getRange("J:J").format.columnWidthPx = 230;

addTitle(summary, "Помесячная сводка", "Здесь собрана расчетная управленческая таблица: сделки, доход отдела, расходы и результат по месяцам.", 9);
summary.getRange("A4:I4").values = [["Месяц", "Кол-во сделок", "Оборот продаж", "Доход отдела", "Расходы на сотрудника", "Маркетинг и операционные", "Всего расходов", "Результат", "Расходы / доход"]];
styleHeader(summary.getRange("A4:I4"));
for (let i = 0; i < months.length; i++) {
  const r = 5 + i;
  summary.getRange(`A${r}`).values = [[months[i]]];
  summary.getRange(`B${r}:I${r}`).formulas = [[`'Резюме'!B${r}`, `'Резюме'!C${r}`, `'Резюме'!D${r}`, `'Резюме'!E${r}`, `'Резюме'!F${r}`, `'Резюме'!G${r}`, `'Резюме'!H${r}`, `'Резюме'!I${r}`]];
}
summary.getRange("A9").values = [["Итого"]];
summary.getRange("B9:I9").formulas = [["'Резюме'!B9", "'Резюме'!C9", "'Резюме'!D9", "'Резюме'!E9", "'Резюме'!F9", "'Резюме'!G9", "'Резюме'!H9", "'Резюме'!I9"]];
styleBody(summary.getRange("A5:I9"));
summary.getRange("A9:I9").format = { fill: "#EAF1F7", font: { bold: true, color: "#17324D" }, borders: { preset: "outside", style: "thin", color: "#9EB2C7" } };
setMoney(summary.getRange("C5:H9"));
summary.getRange("I5:I9").format.numberFormat = "0.0%";
summary.freezePanes.freezeRows(4);
summary.getRange("A:A").format.columnWidthPx = 130;
summary.getRange("B:B").format.columnWidthPx = 100;
summary.getRange("C:H").format.columnWidthPx = 140;
summary.getRange("I:I").format.columnWidthPx = 120;

addTitle(sales, "Сделки", "Нормализованный список продаж из исходного файла. Доход отдела считается по ставке в строке.", 6);
const salesHeader = [["Месяц", "Клиент / участник", "Чек", "Ставка дохода отдела", "Доход отдела", "Комментарий"]];
writeMatrix(sales, "A4", [...salesHeader, ...salesRows]);
styleHeader(sales.getRange("A4:F4"));
styleBody(sales.getRange(`A5:F${4 + salesRows.length}`));
setMoney(sales.getRange(`C5:C${4 + salesRows.length}`));
setMoney(sales.getRange(`E5:E${4 + salesRows.length}`));
sales.getRange(`D5:D${4 + salesRows.length}`).format.numberFormat = "0%";
sales.getRange("B:B").format.columnWidthPx = 260;
sales.getRange("A:A").format.columnWidthPx = 110;
sales.getRange("C:E").format.columnWidthPx = 130;
sales.getRange("F:F").format.columnWidthPx = 190;
sales.freezePanes.freezeRows(4);

addTitle(expenses, "Расходы", "Расходы сгруппированы по понятным категориям: фиксированное вознаграждение, переменная часть, лиды, мероприятия, накладные и комиссия платформы.", 5);
const expenseHeader = [["Месяц", "Категория", "Статья", "Сумма", "Комментарий"]];
writeMatrix(expenses, "A4", [...expenseHeader, ...expenseRows]);
styleHeader(expenses.getRange("A4:E4"));
styleBody(expenses.getRange(`A5:E${4 + expenseRows.length}`));
setMoney(expenses.getRange(`D5:D${4 + expenseRows.length}`));
expenses.getRange("A:A").format.columnWidthPx = 110;
expenses.getRange("B:B").format.columnWidthPx = 220;
expenses.getRange("C:C").format.columnWidthPx = 250;
expenses.getRange("D:D").format.columnWidthPx = 125;
expenses.getRange("E:E").format.columnWidthPx = 260;
expenses.freezePanes.freezeRows(4);

addTitle(assumptions, "Допущения и контроль качества", "Этот лист помогает быстро понять, какие числа были перенесены напрямую, а где потребовалась нормализация исходного CSV.", 5);
assumptions.getRange("A4:E4").values = [["Блок", "Что сделано", "Почему", "Риск", "Рекомендация"]];
styleHeader(assumptions.getRange("A4:E4"));
assumptions.getRange("A5:E10").values = [
  ["Продажи", "Сделки перенесены в длинный список", "В исходнике месяцы стоят горизонтальными блоками", "Низкий", "Дальше вести сделки в строках: месяц, клиент, чек, ставка"],
  ["Доход отдела", "Рассчитан как чек × 25%", "Такая ставка указана в исходной таблице", "Низкий", "Если ставка меняется, править колонку «Ставка дохода отдела»"],
  ["Переменная часть", "Суммы 4-6% перенесены из исходника", "В некоторых строках ставка 6%, поэтому сохранены готовые суммы", "Средний", "Добавить единую колонку со ставкой и формулой"],
  ["Март", "Учтены только найденные расходы: переменная часть, лиды и мероприятия", "Фиксированная ЗП/налоги за март в исходнике не указаны", "Средний", "Подтвердить, нужно ли добавить мартовскую ЗП и налоги"],
  ["Итоги из исходника", "Не использованы как база расчета, сохранены на листе «Исходник CSV»", "Часть итогов стоит в неоднозначных местах и повторяется", "Средний", "После подтверждения логики можно заменить нормализованные расходы утвержденными итогами"],
  ["Доп. сумма 119 320", "Отнесена к январской закупке лидов как отдельная строка", "Строка находится в январском блоке без явной подписи", "Средний", "Подтвердить категорию этой суммы"],
];
styleBody(assumptions.getRange("A5:E10"));
assumptions.getRange("A:E").format.wrapText = true;
assumptions.getRange("A:A").format.columnWidthPx = 140;
assumptions.getRange("B:E").format.columnWidthPx = 250;
assumptions.getRange("A5:E10").format.rowHeightPx = 54;

const csvText = await fs.readFile(inputCsv, "utf8");
const rawRows = csvParse(csvText);
const maxCols = Math.max(...rawRows.map((row) => row.length));
const padded = rawRows.map((row) => [...row, ...Array(maxCols - row.length).fill("")]);
writeMatrix(source, "A1", padded);
source.getRange(`A1:${colName(maxCols)}1`).format = { fill: "#17324D", font: { color: "#FFFFFF", bold: true } };
source.getRange(`A1:${colName(maxCols)}${padded.length}`).format.wrapText = true;
source.getRange(`A:${colName(maxCols)}`).format.columnWidthPx = 120;
source.freezePanes.freezeRows(1);

const errorScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "final formula error scan",
});
console.log(errorScan.ndjson);

const dashboardCheck = await workbook.inspect({
  kind: "table",
  range: "Резюме!A4:J17",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 10,
});
console.log(dashboardCheck.ndjson);

await workbook.render({ sheetName: "Резюме", range: "A1:J23", scale: 1.5 });
await workbook.render({ sheetName: "Свод по месяцам", range: "A1:I9", scale: 1.5 });
await workbook.render({ sheetName: "Сделки", range: "A1:F22", scale: 1.2 });
await workbook.render({ sheetName: "Расходы", range: "A1:E32", scale: 1.2 });
await workbook.render({ sheetName: "Допущения", range: "A1:E10", scale: 1.2 });

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(outputPath);
