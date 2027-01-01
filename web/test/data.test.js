import { test } from 'node:test';
import assert from 'node:assert/strict';
import { filterHistory, historyTotals, homeSummary, lendingView, matchCategory, monthlyMatrix, spending } from '../src/data/calc.js';
import { CATEGORIES } from '../src/data/constants.js';
import { reviewRows } from '../src/data/review.js';
import { sampleData } from '../src/data/sample.js';
import { createStore } from '../src/data/store.js';

const TODAY = '2026-12-31';
const empty = () => createStore({ transactions: [], lending: [], accounts: [], categories: [], settings: { monthlyBudgetPaise: 100000, alertPercent: 80 } });
const entry = (type, amount, extra = {}) => ({ date: '2026-12-10', type, amountPaise: amount, accountId: 'sbi', ...extra });
const names = { category: (id) => id || '', account: (id) => id || '' };

function filled() {
  const store = empty();
  store.addTransaction(entry('Income', 5000));
  store.addTransaction(entry('Cashback', 100));
  store.addTransaction(entry('Expense', 900, { categoryId: 'groceries' }));
  store.addTransaction(entry('Investment', 700));
  store.addTransaction(entry('Transfer', 400, { toAccountId: 'cash' }));
  store.addTransaction(entry('Lend', 300, { person: 'A' }));
  return store;
}

test('Home counts like the current app', () => {
  const home = homeSummary(filled().get(), TODAY);
  assert.equal(home.spent, 900);
  assert.equal(home.income, 5000);
  assert.equal(home.cashback, 100);
  assert.equal(home.savings, 4100);
  assert.equal(home.invested, 700);
  assert.equal(home.lent, 300);
  assert.equal(home.status, 'On track');
});

test('History counts Income and Cashback as money in', () => {
  const store = filled();
  const list = filterHistory(store.get().transactions, { year: '2026' }, names);
  assert.deepEqual(historyTotals(list), { count: 6, in: 5100, out: 900 });
});

test('Monthly summary adds Recover to money in and leaves transfers out', () => {
  const store = filled();
  store.addTransaction(entry('Recover', 50));
  const matrix = monthlyMatrix(store.get().transactions, '2026', TODAY);
  assert.deepEqual(matrix.all, { in: 5150, out: 1900, count: 7 });
  assert.equal(matrix.monthKeys.length, 12);
});

test('A loan goes from Pending to Partial to Paid, and undo reopens it', () => {
  const store = empty();
  store.addTransaction(entry('Lend', 300, { person: 'A' }));
  const id = store.get().lending[0].id;
  const view = () => lendingView(store.get().lending, store.get().transactions)[0];
  assert.equal(view().status, 'Pending');
  store.addTransaction(entry('Recover', 100, { lendingId: id }));
  assert.equal(view().status, 'Partial');
  assert.equal(view().outstandingPaise, 200);
  const undo = store.addTransaction(entry('Recover', 200, { lendingId: id }));
  assert.equal(view().status, 'Paid');
  undo();
  assert.equal(view().status, 'Partial');
});

test('Deleting a Lend entry removes its loan, and undo brings both back', () => {
  const store = empty();
  store.addTransaction(entry('Lend', 300, { person: 'A' }));
  const undo = store.deleteTransaction(store.get().transactions[0].id);
  assert.equal(store.get().lending.length, 0);
  assert.equal(spending(store.get().transactions, { kind: 'all' }).total, 0);
  undo();
  assert.equal(store.get().lending.length, 1);
});

test('Editing a Lend entry updates the same loan; changing its type removes it', () => {
  const store = empty();
  store.addTransaction(entry('Lend', 300, { person: 'A', dueDate: '2027-01-15' }));
  const id = store.get().transactions[0].id;
  store.updateTransaction(id, entry('Lend', 500));
  assert.equal(store.get().lending.length, 1);
  assert.equal(store.get().lending[0].amountPaise, 500);
  assert.equal(store.get().lending[0].person, 'A');
  assert.equal(store.get().lending[0].dueDate, '2027-01-15');
  store.updateTransaction(id, entry('Expense', 500));
  assert.equal(store.get().lending.length, 0);
});

test('The longest keyword wins', () => {
  const cats = [{ name: 'Short', active: true, type: 'Expense', keywords: ['amazon'] }, { name: 'Long', active: true, type: 'Expense', keywords: ['amazon prime'] }];
  assert.equal(matchCategory('AMAZON PRIME renewal', cats).name, 'Long');
  assert.equal(matchCategory('Swiggy order', CATEGORIES).name, 'Food Orders');
  assert.equal(matchCategory('something else', CATEGORIES), null);
});

test('Sample data has nothing dated in the future and has entries this month', () => {
  for (const day of ['2026-12-31', '2027-01-01']) {
    const data = sampleData(day);
    assert.ok(data.transactions.every((t) => t.date <= day));
    assert.ok(data.transactions.some((t) => t.month === day.slice(0, 7)));
    assert.ok(data.transactions.every((t) => Number.isInteger(t.amountPaise)));
  }
});

test('Import review marks duplicates and offers to join a move between accounts', () => {
  const store = empty();
  store.addTransaction(entry('Expense', 900, { accountId: 'hdfc-bank' }));
  store.addTransaction(entry('Expense', 500));
  const rows = reviewRows([
    { date: '2026-12-10', direction: 'out', amountPaise: 900, description: 'SWIGGY' },
    { date: '2026-12-10', direction: 'out', amountPaise: 900, description: 'SWIGGY' },
    { date: '2026-12-10', direction: 'in', amountPaise: 500, description: 'from own account' },
  ], 'hdfc-bank', { transactions: store.get().transactions, categories: CATEGORIES });
  assert.deepEqual(rows.map((r) => r.duplicate), [true, false, false]);
  assert.equal(rows[0].include, false);
  assert.equal(rows[1].categoryId, 'food-orders');
  assert.equal(rows[2].pair.accountId, 'sbi');
});

function recorded() {
  const written = [];
  const store = createStore({ settings: { monthlyBudgetPaise: 100000, alertPercent: 80 } }, (writes) => written.push(...writes));
  return { store, written };
}

test('Deleting writes a deleted mark, never a removal, and undo writes the entry back', () => {
  const { store, written } = recorded();
  store.addTransaction(entry('Expense', 900));
  const id = store.get().transactions[0].id;
  const undo = store.deleteTransaction(id);
  assert.equal(written.at(-1).doc.deleted, true);
  assert.equal(store.get().transactions.length, 0);
  undo();
  assert.equal(written.at(-1).doc.deleted, false);
  assert.equal(store.get().transactions.length, 1);
});

test('Undoing an add marks the new records deleted, loan included', () => {
  const { store, written } = recorded();
  const undo = store.addTransaction(entry('Lend', 300, { person: 'A' }));
  written.length = 0;
  undo();
  assert.deepEqual(written.map((w) => [w.collection, w.doc.deleted]), [['transactions', true], ['lending', true]]);
  assert.equal(store.get().transactions.length + store.get().lending.length, 0);
});

test('Records from the database are shown but not written back', () => {
  const { store, written } = recorded();
  store.receive('transactions', [{ id: 'a', ...entry('Expense', 1), deleted: false }, { id: 'b', ...entry('Expense', 2), deleted: true }]);
  assert.deepEqual(store.get().transactions.map((t) => t.id), ['a']);
  assert.equal(written.length, 0);
});

test('Importing the same bank reference twice keeps one entry', () => {
  const { store } = recorded();
  const row = { ...entry('Expense', 900), bankRef: 'S88/12' };
  store.importTransactions([row]);
  store.importTransactions([row]);
  assert.equal(store.get().transactions.length, 1);
});

test('Nothing written has an undefined value, which Firestore would refuse', () => {
  const { store, written } = recorded();
  store.addTransaction(entry('Recover', 5, { lendingId: undefined }));
  store.addTransaction(entry('Lend', 5, { person: undefined, dueDate: undefined }));
  store.setBudget(5);
  store.addAccount('New Bank');
  written.forEach((w) => Object.entries(w.doc).forEach(([key, value]) => assert.notEqual(value, undefined, `${w.collection}.${key}`)));
});
