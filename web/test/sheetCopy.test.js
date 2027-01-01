// A made-up Sheet in the old app's layout.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { lendingView } from '../src/data/calc.js';
import { defaultData } from '../src/data/constants.js';
import { compareCopy, planCopy } from '../src/data/sheetCopy.js';
import { createStore } from '../src/data/store.js';

const head = ['ID', 'Date', 'Type', 'Category', 'Amount', 'Account', 'Description', 'Notes', 'Cashback?', 'Cashback Amount', 'Linked Tx ID', 'Month', 'Created At'];
const tx = (id, date, type, category, amount, account, description, link = '', at = `${date} 10:00:00`) => [id, date, type, category, amount, account, description, '', 'No', 0, link, date.slice(0, 7), at];
const sheets = {
  Transactions: [head,
    tx('TX00001', '2026-08-01', 'Expense', 'Food Orders', 250, 'HDFC Bank', 'Swiggy'),
    tx('TX00001', '2026-08-02', 'Expense', 'Pet Care', '1,200.50', 'HDFC Bank', 'Vet'),
    tx('TX00003', '2026-08-03', 'Transfer', '', 5000, 'SBI', 'To own account'),
    tx('TX00004', '2026-08-04', 'Lend', 'Personal Lend', 3000, 'Cash', 'Lent to A'),
    tx('TX00005', '2026-09-04', 'Recover', 'Lend Recovery', 1000, 'Cash', 'A paid', 'TX00004'),
    tx('TX00006', '2026-09-05', 'Expense', 'Cafe & Snacks', 40, 'Union Bank', 'Chai', '', '2026-09-05 09:00:00'),
    tx('TX00007', '2026-09-05', 'Expense', 'Cafe & Snacks', 40, 'Union Bank', 'Chai', '', '2026-09-05 18:00:00'),
    ['', 'soon', 'Expense', '', 10, 'Cash', 'bad date'],
  ],
  'Lending Tracker': [['Linked TX ID', 'Person', 'Amount', 'Date Lent', 'Due Date', 'Notes', 'Status', 'Repaid Amount'], ['TX00004', 'A', 3000, '2026-08-04', '', '', 'Partial', 1500]],
  'Credit Card Tracker': [['Card Name', 'Bank', 'Credit Limit', 'Current Outstanding', 'Statement Date', 'Due Date', 'Last Payment', 'Reward Points'], ['HDFC Millennia', 'HDFC', 100000, 0, 15, 2, '', 10]],
  'Budget Settings': [['Monthly Budget', 60000], ['Alert', 80]],
  'Keyword Mapping': [['Keyword', 'Category', 'Type'], ['petshop', 'Pet Care', 'Expense']],
};
const empty = () => createStore({ ...defaultData(), transactions: [], lending: [] });
const copy = (store) => {
  const plan = planCopy(sheets, store.get(), store.has);
  store.copyIn(plan.writes);
  return plan;
};

test('The Sheet is copied with its totals, lending and doubles', () => {
  const store = empty();
  const plan = copy(store);
  const { report } = plan;
  assert.deepEqual([report.found, report.adding, report.repeatedIds, report.skipped.length], [7, 7, 1, 1]);
  assert.deepEqual([report.newCategories, report.newAccounts, report.doubles.length, report.doubles[0].exact], [['Pet Care'], [], 1, true]);
  const data = store.get();
  assert.equal(data.transactions.length, 7);
  assert.equal(data.transactions.filter((t) => t.toCheck && t.double).length, 2);
  assert.deepEqual(compareCopy(plan.entries, data.transactions).wrong, []);
  const [loan] = lendingView(data.lending, data.transactions);
  // 1,000 has its own entry and 500 came back before
  assert.deepEqual([loan.returnedPaise, loan.outstandingPaise, loan.status], [150000, 150000, 'Partial']);
  assert.equal(data.settings.monthlyBudgetPaise, 6000000);
  assert.equal(data.accounts.find((a) => a.id === 'millennia-hdfc').statementDay, 15);
  assert.ok(data.categories.find((c) => c.name === 'Pet Care').keywords.includes('petshop'));
});

test('Copying again adds nothing, even for an entry deleted here', () => {
  const store = empty();
  copy(store);
  store.deleteTransaction(store.get().transactions[0].id);
  const again = copy(store);
  assert.equal(again.report.adding, 0);
  assert.equal(store.get().transactions.length, 6);
});
