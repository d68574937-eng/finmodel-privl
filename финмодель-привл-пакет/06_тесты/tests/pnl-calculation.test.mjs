import assert from "node:assert/strict";

const months = ["Январь", "Февраль"];
const leadCategory = "Закупка лидов";

function sum(rows, selector) {
  return rows.reduce((total, row) => total + selector(row), 0);
}

function dealIncome(deal) {
  if (deal.club === "CFF") return 181000;
  return Number(deal.check || 0) * Number(deal.rate || 0);
}

function dealRevenue(deal) {
  if (deal.club === "CFF") return Number(deal.check || 0) || dealIncome(deal);
  return Number(deal.check || 0);
}

function buildPnlRows({ employees, deals, expenses, recurringExpenses, employeePlans }, period = "Все месяцы") {
  const periodMonths = period === "Все месяцы" ? months : [period];

  return employees.map((employee) => {
    const employeeDeals = deals.filter((deal) => deal.employee === employee && periodMonths.includes(deal.month));
    const oneTimeExpenses = expenses.filter((expense) => expense.employee === employee && periodMonths.includes(expense.month));
    const repeatedExpenses = recurringExpenses
      .filter((expense) => expense.employee === employee)
      .flatMap((expense) => periodMonths.map((month) => ({ ...expense, month })));
    const allExpenses = [...oneTimeExpenses, ...repeatedExpenses];
    const plans = employeePlans.filter((plan) => plan.employee === employee && periodMonths.includes(plan.month));

    const sales = employeeDeals.length;
    const companyRevenue = sum(employeeDeals, dealIncome);
    const actualReceipts = sum(employeeDeals, dealRevenue);
    const totalExpenses = sum(allExpenses, (expense) => Number(expense.amount || 0));
    const leadExpenses = sum(allExpenses.filter((expense) => expense.category === leadCategory), (expense) => Number(expense.amount || 0));
    const leads = sum(plans, (plan) => Number(plan.leads || 0));
    const planSales = sum(plans, (plan) => Number(plan.planSales || 0));

    return {
      employee,
      sales,
      companyRevenue,
      actualReceipts,
      totalExpenses,
      grossProfit: companyRevenue - leadExpenses,
      netProfit: companyRevenue - totalExpenses,
      roi: totalExpenses ? (companyRevenue - totalExpenses) / totalExpenses : null,
      margin: companyRevenue ? (companyRevenue - totalExpenses) / companyRevenue : null,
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

const rows = buildPnlRows({
  employees: ["Анна"],
  deals: [
    { employee: "Анна", month: "Январь", club: "CF", check: 400000, rate: 0.25 },
    { employee: "Анна", month: "Январь", club: "CFF", check: 500000, rate: 0.25 },
  ],
  expenses: [
    { employee: "Анна", month: "Январь", category: "Закупка лидов", amount: 30000 },
    { employee: "Анна", month: "Январь", category: "Налоги и взносы", amount: 20000 },
  ],
  recurringExpenses: [
    { employee: "Анна", category: "Фиксированное вознаграждение", amount: 100000 },
  ],
  employeePlans: [
    { employee: "Анна", month: "Январь", planSales: 4, leads: 20 },
  ],
}, "Январь");

assert.deepEqual(rows[0], {
  employee: "Анна",
  sales: 2,
  companyRevenue: 281000,
  actualReceipts: 900000,
  totalExpenses: 150000,
  grossProfit: 251000,
  netProfit: 131000,
  roi: 131000 / 150000,
  margin: 131000 / 281000,
  averageCheck: 450000,
  saleCost: 75000,
  cpl: 1500,
  leadPayback: 281000 / 30000,
  conversion: 0.1,
  planSales: 4,
  factSales: 2,
  planCompletion: 0.5,
});

console.log("pnl calculation rules ok");
