// All statements here are made up.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import * as XLSX from 'xlsx';
import { cardSummary, matchCategory } from '../src/data/calc.js';
import { CATEGORIES, defaultData } from '../src/data/constants.js';
import { decryptOffice } from '../src/data/officeDecrypt.js';
import { reviewRows, toEntries } from '../src/data/review.js';
import { parseDate, readBhimRows, readPdfText, readSheetRows } from '../src/data/statements.js';
import { createStore } from '../src/data/store.js';

const brief = (rows) => rows.map((r) => [r.date, r.direction, r.amountPaise / 100, r.description]);

test('Dates are read day first, and nonsense is refused', () => {
  assert.equal(parseDate('05/04/26'), '2026-04-05');
  assert.equal(parseDate('05-04-2026 10:11:12'), '2026-04-05');
  assert.equal(parseDate('28-APR-25'), '2025-04-28');
  assert.equal(parseDate('15 Dec 2026'), '2026-12-15');
  assert.equal(parseDate(46388), '2027-01-01');
  assert.equal(parseDate('31/02/2026'), null);
  assert.equal(parseDate('Page 1 of 2'), null);
});

test('HDFC bank PDF: the balance tells money in from money out', () => {
  const text = 'Opening Balance 10,000.00 02/12/26 UPI-SWIGGY 0000433212345678 02/12/26 450.00 9,550.00 '
    + '03/12/26 UPI-FRIEND 0000433277777777 03/12/26 700.00 10,250.00 04/12/26 ATM CASH 04/12/26 500.00 0.00 9,750.00';
  assert.deepEqual(brief(readPdfText('hdfc-bank', text)), [
    ['2026-12-02', 'out', 450, 'UPI-SWIGGY'], ['2026-12-03', 'in', 700, 'UPI-FRIEND'], ['2026-12-04', 'out', 500, 'ATM CASH'],
  ]);
});

test('Union, SBI, card and wallet PDFs', () => {
  assert.deepEqual(brief(readPdfText('union-bank', '04-12-2026 S12345678 UPIAB/4332/DR/ZOMATO LTD/HDFC 320.00 (Dr) 5,000.00 (Cr)')),
    [['2026-12-04', 'out', 320, 'ZOMATO LTD']]);
  assert.deepEqual(brief(readPdfText('sbi', '11/12/2026 11/12/2026 UPI/DR/MEDPLUS - 500.00 - 4,500.00 12/12/2026 12/12/2026 INTEREST CREDIT - - 120.00 4,620.00')),
    [['2026-12-11', 'out', 500, 'UPI/DR/MEDPLUS'], ['2026-12-12', 'in', 120, 'INTEREST CREDIT']]);
  const card = readPdfText('millennia-hdfc', '05/12/2026| 10:11 CREDIT CARD PAYMENT + C 12,000.00 l 08/12/2026| 19:45 NETFLIX C 649.00 l ');
  assert.deepEqual(card.map((r) => [r.direction, r.kind]), [['in', 'payment'], ['out', null]]);
  const icici = readPdfText('sapphiro-icici', '13/12/2026 11223344556 AMAZON SELLER 25 1,499.00 14/12/2026 11223344557 BBPS PAYMENT RECEIVED 5,000.00 CR');
  assert.deepEqual(icici.map((r) => [r.amountPaise / 100, r.direction, r.kind]), [[1499, 'out', null], [5000, 'in', 'payment']]);
  const old = readPdfText('amazon-icici', '28-APR-25 75503725119034460308797 MAXLIFE MUMBAI IN 0.00 15,000.00');
  assert.deepEqual(brief(old), [['2025-04-28', 'out', 15000, 'MAXLIFE MUMBAI IN']]);
  const wallet = readPdfText('amazon-pay', 'Wallet ₹770 Paid on Uber Amazon Pay Balance 15 Dec 2026, 09:10 PM - ₹240 On-hold for a ride Amazon Pay Balance 17 Dec 2026, 11:30 AM - ₹99');
  assert.deepEqual(brief(wallet), [['2026-12-15', 'out', 240, 'Paid on Uber']]);
});

test('Spreadsheet columns are found by their headings, or the old fixed places', () => {
  const rows = [['My statement'], ['Txn Date', 'Value Date', 'Description', 'Ref No', 'Debit', 'Credit'], ['18/12/2026', '18/12/2026', 'BLINKIT', 'R1', '820.00', '']];
  assert.deepEqual(brief(readSheetRows('sbi', rows)), [['2026-12-18', 'out', 820, 'BLINKIT']]);
  const bare = [['02/12/26', 'DMART', '000000', '02/12/26', '1,250.00', '', '5']];
  const [row] = readSheetRows('hdfc-bank', bare);
  assert.deepEqual([row.amountPaise, row.direction, row.bankRef], [125000, 'out', null]);
});

test('BHIM: failed and repeated payments are left out', () => {
  const cells = (ref, status) => ['20/12/2026', '', '', '', '', 'shop@upi (Chai Point)', ref, '', '45.00', 'DR', status];
  assert.deepEqual(brief(readBhimRows([cells('T1', 'SUCCESS'), cells('T1', 'SUCCESS'), cells('T2', 'FAILED')])), [['2026-12-20', 'out', 45, 'Chai Point']]);
});

test('A password-locked Excel file opens with the right password only', async () => {
  const box = XLSX.CFB.read(new Uint8Array(fs.readFileSync(new URL('./locked-sample.xlsx', import.meta.url))), { type: 'array' });
  const info = new Uint8Array(XLSX.CFB.find(box, '/EncryptionInfo').content);
  const pack = new Uint8Array(XLSX.CFB.find(box, '/EncryptedPackage').content);
  await assert.rejects(decryptOffice(info, pack, 'wrong'), (e) => e.wrongPassword === true);
  const book = XLSX.read(await decryptOffice(info, pack, 'xlpass-₹1'), { type: 'array' });
  const rows = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, raw: true, defval: '' });
  assert.deepEqual(brief(readSheetRows('sbi', rows)), [['2026-12-18', 'out', 820, 'UPI/DR/BLINKIT'], ['2026-12-19', 'in', 300, 'UPI/CR/REFUND FROM SHOP']]);
});

test('Short keywords must stand alone', () => {
  assert.equal(matchCategory('CHOCOLATE ROOM', CATEGORIES), null);
  assert.equal(matchCategory('PREMIUM CURRENT CHARGE', CATEGORIES), null);
  assert.equal(matchCategory('UPI-OLA-ride', CATEGORIES).id, 'transport-uber-auto');
  assert.equal(matchCategory('UBERINDIA', CATEGORIES).id, 'transport-uber-auto');
});

const filled = () => createStore({ ...defaultData(), transactions: [], lending: [] });
const line = (direction, amount, description, extra = {}) => ({ date: '2026-12-05', direction, amountPaise: amount, description, bankRef: null, kind: null, ...extra });
const save = (store, rows) => {
  const { add, change } = toEntries(rows);
  store.importTransactions(add);
  change.forEach((c) => store.updateTransaction(c.id, c.patch));
};
const review = (store, rows, account) => reviewRows(rows, account, store.get());

test('A card bill paid from the bank is one Transfer, whichever statement comes first', () => {
  const store = filled();
  const bank = review(store, [line('out', 1200000, 'CREDIT CARD BILL PAYMENT MILLENNIA')], 'hdfc-bank');
  assert.deepEqual([bank[0].type, bank[0].otherAccountId], ['Transfer', 'millennia-hdfc']);
  save(store, bank);
  // the card dates it two days later
  const card = review(store, [line('in', 1200000, 'PAYMENT RECEIVED', { date: '2026-12-07', kind: 'payment' })], 'millennia-hdfc');
  assert.equal(card[0].duplicate, true);
  assert.equal(store.get().transactions.length, 1);
});

test('A guessed card is corrected by that card’s statement', () => {
  const store = filled();
  save(store, review(store, [line('out', 500000, 'CRED CLUB')], 'hdfc-bank'));
  const card = review(store, [line('in', 500000, 'BBPS PAYMENT RECEIVED', { kind: 'payment' })], 'amazon-icici');
  assert.equal(card[0].join, true);
  save(store, card);
  const [only] = store.get().transactions;
  assert.equal(store.get().transactions.length, 1);
  assert.deepEqual([only.accountId, only.toAccountId, only.toCheck], ['hdfc-bank', 'amazon-icici', false]);
});

test('Types come from the statement and the keywords', () => {
  const rows = review(filled(), [
    line('out', 200000, 'NACH mutual fund SIP'), line('in', 15000, 'CASHBACK', { kind: 'cashback' }),
    line('in', 8500000, 'SALARY NOV'), line('out', 999, 'RK TRADERS'), line('out', 5000, 'UPI LITE TOPUP'),
  ], 'hdfc-bank');
  assert.deepEqual(rows.map((r) => [r.type, r.categoryId, r.toCheck]), [
    ['Investment', 'mutual-fund', false], ['Cashback', 'cashback-rewards', false], ['Income', 'salary', false],
    ['Expense', 'miscellaneous', true], ['Transfer', null, true],
  ]);
  assert.equal(rows[4].otherAccountId, 'upi-lite');
});

test('Importing a file again adds nothing, but two same payments in one file are both kept', () => {
  const store = filled();
  const file = [line('out', 1000, 'CHAI', { bankRef: 'R1' }), line('out', 1000, 'CHAI', { bankRef: 'R1' })];
  save(store, review(store, file, 'sbi'));
  assert.equal(store.get().transactions.length, 2);
  const again = review(store, file, 'sbi');
  assert.deepEqual(again.map((r) => r.include), [false, false]);
  // ticking a repeat keeps both
  save(store, [{ ...again[0], include: true }]);
  assert.equal(store.get().transactions.length, 3);
});

test('Older data gets the new keywords and keeps your own', () => {
  const start = defaultData();
  start.settings.keywordsVersion = 1;
  start.categories = start.categories.map((c) => (c.id === 'flights' ? { ...c, keywords: ['indigo', 'mine'] } : c));
  const store = createStore({ ...start, transactions: [], lending: [] });
  store.upgrade();
  const flights = store.get().categories.find((c) => c.id === 'flights');
  assert.ok(flights.keywords.includes('mine') && flights.keywords.includes('spicejet'));
  assert.equal(store.get().settings.keywordsVersion, 2);
});

test('Card figures run from the last statement day', () => {
  const card = { id: 'c', statementDay: 15, dueDay: 2, limitPaise: 100000 };
  const tx = (type, amount, date, extra = {}) => ({ type, amountPaise: amount, date, month: date.slice(0, 7), accountId: 'c', ...extra });
  const s = cardSummary(card, [tx('Expense', 90000, '2026-12-14'), tx('Expense', 30000, '2026-12-20'), tx('Recover', 5000, '2026-12-21'),
    tx('Transfer', 90000, '2026-12-18', { accountId: 'bank', toAccountId: 'c' })], '2027-01-01');
  assert.deepEqual([s.statement, s.spent, s.used, s.due, s.lastPayment.date], ['2026-12-15', 25000, 0.25, '2027-01-02', '2026-12-18']);
});
