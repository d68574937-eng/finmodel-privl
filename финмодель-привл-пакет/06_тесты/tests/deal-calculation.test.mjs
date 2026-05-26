import assert from "node:assert/strict";

const CF_RATE = 0.25;
const CFF_MEMBERSHIP_INCOME = 181000;

function dealIncome(deal) {
  if (deal.club === "CFF") {
    return CFF_MEMBERSHIP_INCOME;
  }

  return Number(deal.check || 0) * Number(deal.rate || CF_RATE);
}

function dealRevenue(deal) {
  if (deal.club === "CFF") {
    return Number(deal.check || 0) || dealIncome(deal);
  }

  return Number(deal.check || 0);
}

assert.equal(dealIncome({ club: "CF", check: 400000, rate: 0.25 }), 100000);
assert.equal(dealIncome({ club: "CFF", check: 400000, rate: 0.25 }), 181000);
assert.equal(dealRevenue({ club: "CFF", check: 400000 }), 400000);
assert.equal(dealRevenue({ club: "CFF", check: 0 }), 181000);

console.log("deal calculation rules ok");
