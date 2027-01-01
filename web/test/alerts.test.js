// Made-up emails in the banks' wording. No real names, numbers or amounts.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { entriesFromAlerts, parseAlert, plainText } from '../src/data/alerts.js';
import { defaultData } from '../src/data/constants.js';

const HDFC = 'HDFC Bank InstaAlerts <alerts@hdfcbank.bank.in>';
const upi = 'Dear Customer,<br>Rs.250.00 is debited from your account ending 1111 towards VPA shop@okbank (SWIGGY) on 05-01-27. <p>UPI transaction reference no.: 123456789012.</p>';

test('reads each kind of alert', () => {
  const cases = [
    [HDFC, upi, ['hdfc', 'account', '1111', '2027-01-05', 'out', 25000, 'SWIGGY', '123456789012']],
    [HDFC, 'Rs.99.50 has been debited from your RuPay Credit Card (ending 2222) Paid to 99@ybl Date: 06-01-27 UPI Transaction Reference Number: 999999999999', ['hdfc', 'card', '2222', '2027-01-06', 'out', 9950, '99@ybl', '999999999999']],
    [HDFC, 'Rs. 1,234.00 has been debited from your HDFC Bank Credit Card ending 2222 towards GOOGLE PLAY on 07 Jan, 2027 at 10:00:00.', ['hdfc', 'card', '2222', '2027-01-07', 'out', 123400, 'GOOGLE PLAY', null]],
    [HDFC, 'Rs.80.00 is debited from your HDFC Bank Debit Card ending 3333 at PYU*Eternal Limited on 08 Jan, 2027 at 10:00:00.', ['hdfc', 'account', '3333', '2027-01-08', 'out', 8000, 'PYU*Eternal Limited', null]],
    [HDFC, 'You have received a credit in your HDFC Bank account. Details of the transaction: Amount received: INR 1,00,000.00 Account: XX1111 Date: 09-JAN-2027 Reference Details: NEFT Cr-ACME LTD Available Balance: INR 5.00', ['hdfc', 'account', '1111', '2027-01-09', 'in', 10000000, 'NEFT Cr-ACME LTD', null]],
    ['credit_cards@icici.bank.in', 'Your ICICI Bank Credit Card XX4444 has been used for a transaction of INR 500.00 on Jan 10, 2027 at 12:00:00. Info: WWW.AMAZON.IN. The Available Credit Limit on your card is INR 1.00', ['icici', 'card', '4444', '2027-01-10', 'out', 50000, 'WWW.AMAZON.IN', null]],
    ['onlinesbicard@sbicard.com', 'Rs.75.25 spent on your SBI Credit Card ending 5555 at CAFE on 11/01/27. Trxn. not done by you?', ['sbicard', 'card', '5555', '2027-01-11', 'out', 7525, 'CAFE', null]],
    ['cbsalerts.sbi@alerts.sbi.bank.in', 'Your A/C XXXXX666666 has credit for UPI/REVERSAL/123456789012/0000 of Rs 10.00 on 12/01/27. Avl Bal Rs 20.00.-SBI', ['sbi', 'account', '6666', '2027-01-12', 'in', 1000, 'UPI/REVERSAL/123456789012/0000', '123456789012']],
  ];
  cases.forEach(([from, text, want]) => {
    const a = parseAlert(from, text);
    assert.deepEqual([a.bank, a.on, a.last4, a.row.date, a.row.direction, a.row.amountPaise, a.row.description, a.row.bankRef], want);
  });
});

test('ignores OTPs and other senders', () => {
  assert.equal(parseAlert(HDFC, '123456 is the OTP for the transaction of INR 900.00 at SHOP using your HDFC Bank Card ending 2222.'), null);
  assert.equal(parseAlert('someone@example.com', upi), null);
  assert.equal(plainText('<style>p{}</style><p>A&nbsp;&amp;\n B</p>'), 'A & B');
});

const data = () => ({ ...defaultData(), transactions: [] });

test('makes an entry to check, once', () => {
  const messages = [{ id: 'm1', from: HDFC, text: upi }, { id: 'm2', from: HDFC, text: upi }];
  const { entries } = entriesFromAlerts(messages, data(), 1);
  assert.equal(entries.length, 1);
  assert.deepEqual([entries[0].type, entries[0].accountId, entries[0].categoryId, entries[0].source, entries[0].toCheck, entries[0].month],
    ['Expense', 'hdfc-bank', 'food-orders', 'email', true, '2027-01']);
});

test('skips a payment already typed in, but keeps two alike from email', () => {
  const debit = 'Rs.80.00 is debited from your HDFC Bank Debit Card ending 3333 at CHAI on 08 Jan, 2027 at 10:00:00.';
  const two = [{ id: 'a', from: HDFC, text: debit }, { id: 'b', from: HDFC, text: debit }];
  assert.equal(entriesFromAlerts(two, data(), 1).entries.length, 2);
  const typed = { ...data(), transactions: [{ id: 't', date: '2027-01-08', type: 'Expense', accountId: 'hdfc-bank', amountPaise: 8000, source: 'manual' }] };
  assert.deepEqual(entriesFromAlerts(two, typed, 1).entries.map((e) => e.id), ['email-b']);
});

test('a card is used only once its last four digits are known', () => {
  const message = [{ id: 'c', from: 'onlinesbicard@sbicard.com', text: 'Rs.75.00 spent on your SBI Credit Card ending 5555 at CAFE on 11/01/27.' }];
  assert.deepEqual(entriesFromAlerts(message, data(), 1), { entries: [], unknown: [{ bank: 'sbicard', last4: '5555' }] });
  const known = data();
  known.accounts = [...known.accounts, { id: 'sbi-card', name: 'SBI Card', kind: 'card', last4: '5555' }];
  assert.equal(entriesFromAlerts(message, known, 1).entries[0].accountId, 'sbi-card');
});
