// Turns a bank's alert email into a statement row, then into an entry marked "to check".
// Used by the Gmail script in web/email/; it reuses the rules of statement import.
import { reviewRows, toEntries } from './review.js';
import { monthOf } from './calc.js';
import { slug } from './constants.js';

export const SENDERS = {
  'alerts@hdfcbank.bank.in': 'hdfc',
  'credit_cards@icici.bank.in': 'icici',
  'onlinesbicard@sbicard.com': 'sbicard',
  'cbsalerts.sbi@alerts.sbi.bank.in': 'sbi',
};

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const iso = (y, m, d) => `${y < 100 ? 2000 + y : y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
const month = (name) => MONTHS.indexOf(name.slice(0, 3).toLowerCase()) + 1;

// the banks write dates four ways, all day before month except "Dec 31, 2026"
function date(text) {
  let m = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (m) return iso(Number(m[3]), Number(m[2]), Number(m[1]));
  m = text.match(/^(\d{1,2})[ -]([A-Za-z]{3,})[, -]+(\d{4})$/);
  if (m) return iso(Number(m[3]), month(m[2]), Number(m[1]));
  m = text.match(/^([A-Za-z]{3,}) (\d{1,2}), (\d{4})$/);
  return m ? iso(Number(m[3]), month(m[1]), Number(m[2])) : null;
}

const AMT = '(?:Rs\\.?|INR) ?([\\d,]+(?:\\.\\d+)?)';
const DMY = '(\\d{2}[-/]\\d{2}[-/]\\d{2,4})';
const re = (source) => new RegExp(source.replace('AMT', AMT).replace('DMY', DMY), 'i');

// one shape for each kind of alert. Anything else (OTPs, notices, statements) matches none.
const SHAPES = [
  { bank: 'hdfc', on: 'account', out: true, find: re('AMT is debited from your account ending (\\d{4}) towards VPA (\\S+)(?: \\(([^)]*)\\))? on DMY'),
    read: (m) => ({ amount: m[1], last4: m[2], to: m[4] || m[3], when: m[5] }) },
  { bank: 'hdfc', on: 'card', out: true, find: re('AMT has been debited from your RuPay Credit Card \\(ending (\\d{4})\\) Paid to (.+?) Date: DMY'),
    read: (m) => ({ amount: m[1], last4: m[2], to: m[3], when: m[4] }) },
  { bank: 'hdfc', on: 'card', out: true, find: re('AMT has been debited from your HDFC Bank Credit Card ending (\\d{4}) towards (.+?) on (\\d{1,2} [A-Za-z]{3}, \\d{4})'),
    read: (m) => ({ amount: m[1], last4: m[2], to: m[3], when: m[4] }) },
  { bank: 'hdfc', on: 'account', out: true, find: re('AMT is debited from your HDFC Bank Debit Card ending (\\d{4}) at (.+?) on (\\d{1,2} [A-Za-z]{3}, \\d{4})'),
    read: (m) => ({ amount: m[1], last4: m[2], to: m[3], when: m[4] }) },
  { bank: 'hdfc', on: 'account', out: false, find: re('credit in your HDFC Bank account.*?Amount received: AMT Account: XX(\\d{4}) Date: (\\d{2}-[A-Za-z]{3}-\\d{4}) Reference Details: (.+?) Available Balance'),
    read: (m) => ({ amount: m[1], last4: m[2], when: m[3], to: m[4] }) },
  { bank: 'icici', on: 'card', out: true, find: re('ICICI Bank Credit Card XX(\\d{4}) has been used for a transaction of AMT on ([A-Za-z]{3} \\d{1,2}, \\d{4}) at [\\d:]+\\. Info: (.+?)(?:\\. The Available|\\.?$)'),
    read: (m) => ({ last4: m[1], amount: m[2], when: m[3], to: m[4] }) },
  { bank: 'sbicard', on: 'card', out: true, find: re('AMT spent on your SBI Credit Card ending (\\d{4}) at (.+?) on DMY'),
    read: (m) => ({ amount: m[1], last4: m[2], to: m[3], when: m[4] }) },
  // SBI words money in and out the same way; only the "credit" form has been seen so far
  { bank: 'sbi', on: 'account', find: re('Your A/C X+(\\d+) has (credit|debit) (?:for|by) (.+?) of AMT on DMY'),
    read: (m) => ({ last4: m[1].slice(-4), out: m[2].toLowerCase() === 'debit', to: m[3], amount: m[4], when: m[5] }) },
];

/** The text of an HTML email, on one line. */
export function plainText(html) {
  const names = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', rsquo: "'", '#39': "'", '#8377': '₹' };
  return String(html)
    .replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&(#?\w+);/g, (all, name) => names[name] ?? ' ')
    .replace(/[\s\u00a0\u200b\u200c]+/g, ' ')
    .trim();
}

/** What an alert says, or null if it is not an alert about money moving. */
export function parseAlert(from, text) {
  const address = String(from).match(/<([^>]+)>/)?.[1] || String(from);
  const bank = SENDERS[address.trim().toLowerCase()];
  if (!bank) return null;
  const line = plainText(text);
  for (const shape of SHAPES) {
    const match = shape.bank === bank && line.match(shape.find);
    if (!match) continue;
    const found = shape.read(match);
    const when = date(found.when);
    const amountPaise = Math.round(Number(found.amount.replace(/,/g, '')) * 100);
    if (!when || !(amountPaise > 0)) return null;
    const out = found.out ?? shape.out;
    const upi = line.match(/UPI (?:transaction )?reference (?:no\.?|number):? ?(\d{8,})/i) || found.to.match(/UPI\/\w+\/(\d{8,})/i);
    return {
      bank, on: shape.on, last4: found.last4,
      row: {
        date: when, direction: out ? 'out' : 'in', amountPaise, description: found.to.trim().slice(0, 120),
        bankRef: upi ? upi[1] : null, kind: !out && /revers|refund/i.test(found.to) ? 'refund' : null,
      },
    };
  }
  return null;
}

// a bank has one savings account here; a card is known only by its last four digits
const SAVINGS = { hdfc: 'hdfc-bank', sbi: 'sbi' };

export function accountFor(alert, accounts) {
  if (alert.on === 'account') return accounts.find((a) => a.id === SAVINGS[alert.bank])?.id || null;
  return accounts.find((a) => a.kind === 'card' && a.last4 === alert.last4)?.id || null;
}

/**
 * messages: [{id, from, text}], oldest first. data: {accounts, categories, transactions}.
 * Gives the entries to create, and the alerts for cards the app does not know yet.
 */
export function entriesFromAlerts(messages, data, now = Date.now()) {
  const groups = new Map();
  const unknown = [];
  messages.forEach((message) => {
    const alert = parseAlert(message.from, message.text);
    if (!alert) return;
    const accountId = accountFor(alert, data.accounts);
    if (!accountId) { unknown.push({ bank: alert.bank, last4: alert.last4 }); return; }
    const list = groups.get(accountId) || [];
    // two emails about one UPI payment count once
    if (alert.row.bankRef && list.some((r) => r.bankRef === alert.row.bankRef && r.amountPaise === alert.row.amountPaise)) return;
    groups.set(accountId, [...list, { ...alert.row, messageId: message.id }]);
  });

  const entries = [];
  groups.forEach((rows, accountId) => {
    // an entry you typed or imported counts as the same payment; one made from another email does not
    const transactions = data.transactions.filter((t) => t.source !== 'email' || (t.bankRef && rows.some((r) => r.bankRef === t.bankRef)));
    reviewRows(rows, accountId, { ...data, transactions }).filter((r) => !r.duplicate).forEach((r) => {
      const [entry] = toEntries([{ ...r, include: true, pair: null, join: false }]).add;
      const { again, ...fields } = entry;
      const id = r.bankRef ? slug(`${fields.accountId}-${r.bankRef}-${r.date}-${r.amountPaise}`) : `email-${r.messageId}`;
      entries.push({
        id, ...fields, month: monthOf(fields.date), note: '', cashbackPaise: 0, lendingId: null,
        source: 'email', toCheck: true, deleted: false, createdAt: now, updatedAt: now,
      });
    });
  });
  return { entries, unknown };
}
