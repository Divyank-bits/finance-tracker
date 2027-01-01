// Checks on statement rows before they are saved.
import { matchCategory, live } from './calc.js';
import { INWARD } from './constants.js';

/** The types a row can be, by which way the money went. */
export const CHOICES = {
  out: ['Expense', 'Investment', 'Lend', 'Transfer'],
  in: ['Income', 'Cashback', 'Recover', 'Transfer'],
};
const USUAL = {
  Expense: 'miscellaneous', Income: 'other-income', Cashback: 'cashback-rewards', Recover: 'refunds',
  Investment: 'other-investment', Lend: 'personal-lend',
};
// words that show money moving between your own accounts
const MOVE = /credit ?card ?(bill|payment)|\bcard ?bill\b|\bcc ?(bill|payment|pay)\b|\bcred[ .@-]?club\b|billdesk.*card|autopay.*card|upi ?lite/i;

/** A first guess at the other account of a Transfer. */
export function otherAccount(text, accountId, direction, accounts) {
  const others = accounts.filter((a) => a.id !== accountId);
  const has = (id) => others.find((a) => a.id === id)?.id;
  const bank = has('hdfc-bank') || others.find((a) => a.kind === 'bank')?.id || others[0]?.id || null;
  if (/upi ?lite/i.test(text) && accountId !== 'upi-lite') return has('upi-lite') || bank;
  if (direction === 'in') return bank;
  if (/sapphiro/i.test(text)) return has('sapphiro-icici') || bank;
  if (/millennia/i.test(text)) return has('millennia-hdfc') || bank;
  if (/amazon/i.test(text)) return has('amazon-icici') || bank;
  if (/icici/i.test(text)) return has('sapphiro-icici') || bank;
  if (/hdfc/i.test(text) && accountId !== 'hdfc-bank') return has('millennia-hdfc') || bank;
  return others.find((a) => a.kind === 'card')?.id || bank;
}

/** The category, and whether it had to be guessed, for a row of a given type. */
export function categoryFor(type, text, categories) {
  if (type === 'Transfer') return { categoryId: null, guessed: false };
  const found = matchCategory(text, categories, type);
  if (found) return { categoryId: found.id, guessed: false };
  // a cashback or a refund is plain from the statement itself
  return { categoryId: USUAL[type], guessed: type !== 'Cashback' && type !== 'Recover' };
}

function typeOf(row, text, categories) {
  if (row.kind === 'payment' || (!row.kind && MOVE.test(text))) return 'Transfer';
  if (row.kind === 'cashback') return 'Cashback';
  if (row.kind === 'refund') return 'Recover';
  const allowed = CHOICES[row.direction].filter((type) => type !== 'Transfer' && type !== 'Lend');
  const found = matchCategory(text, categories.filter((c) => allowed.includes(c.type)));
  return found?.type || (row.direction === 'in' ? 'Income' : 'Expense');
}

const daysApart = (a, b) => Math.abs(Date.parse(a) - Date.parse(b)) / 86400000;

/**
 * rows: [{date, direction: 'out' | 'in', amountPaise, description, bankRef, kind}]
 * Adds a type and category, marks rows already in the app, and rows that are the other half of a
 * move between your own accounts.
 */
export function reviewRows(rows, accountId, { transactions, categories, accounts = [] }) {
  const used = new Set();
  const mine = live(transactions);

  // is this entry the same money, on this account, going the same way?
  const onThisSide = (t, row) => (row.direction === 'out'
    ? t.accountId === accountId && !INWARD.includes(t.type)
    : (t.accountId === accountId && INWARD.includes(t.type)) || (t.type === 'Transfer' && t.toAccountId === accountId));

  return rows.map((row, i) => {
    const text = `${row.description} ${row.fullText || ''}`;
    const type = typeOf(row, text, categories);
    const moves = type === 'Transfer';

    const free = mine.filter((t) => !used.has(t.id) && t.amountPaise === row.amountPaise);
    const same = free.find((t) => row.bankRef && t.bankRef === row.bankRef && (t.accountId === accountId || t.toAccountId === accountId))
      || free.find((t) => t.date === row.date && onThisSide(t, row))
      // the two banks can date a transfer differently
      || free.find((t) => t.type === 'Transfer' && onThisSide(t, row) && daysApart(t.date, row.date) <= 3);
    if (same) used.add(same.id);

    // the same amount on another account: the other half of a move between your own accounts
    const near = (t) => (moves ? daysApart(t.date, row.date) <= 3 : t.date === row.date);
    const opposite = row.direction === 'in' ? 'Expense' : 'Income';
    const pair = same ? null : free.find((t) => !used.has(t.id) && near(t) && (
      (t.type === opposite && t.accountId !== accountId)
      // or a transfer whose other end was only guessed
      || (moves && t.type === 'Transfer' && t.toCheck && (row.direction === 'in' ? t.toAccountId !== accountId && t.accountId !== accountId : t.accountId !== accountId && t.toAccountId !== accountId))
    )) || null;
    if (pair) used.add(pair.id);

    const { categoryId, guessed } = categoryFor(type, text, categories);
    return {
      ...row, key: i, type, accountId, categoryId,
      otherAccountId: moves ? otherAccount(text, accountId, row.direction, accounts) : null,
      toCheck: moves ? true : guessed,
      duplicate: Boolean(same),
      pair,
      join: moves && Boolean(pair),
      include: !same,
    };
  });
}

/** The changes for the ticked rows: entries to add, and older entries to turn into Transfers. */
export function toEntries(rows) {
  const add = [];
  const change = [];
  rows.filter((r) => r.include).forEach((r) => {
    if (r.pair && r.join) {
      // where the money left and where it arrived, taking this row's side from the statement
      const theirs = r.pair.type === 'Transfer' && r.direction === 'out' ? r.pair.toAccountId : r.pair.accountId;
      const from = r.direction === 'out' ? r.accountId : theirs;
      const to = r.direction === 'out' ? theirs : r.accountId;
      change.push({ id: r.pair.id, patch: { type: 'Transfer', accountId: from, toAccountId: to, categoryId: null, toCheck: false } });
      return;
    }
    const moves = r.type === 'Transfer';
    add.push({
      date: r.date, type: r.type, amountPaise: r.amountPaise, description: r.description, bankRef: r.bankRef || null,
      categoryId: moves ? null : r.categoryId,
      accountId: moves && r.direction === 'in' ? r.otherAccountId : r.accountId,
      toAccountId: moves ? (r.direction === 'in' ? r.accountId : r.otherAccountId) : null,
      toCheck: r.toCheck,
      again: r.duplicate, // ticked although it looked like a repeat: keep both
    });
  });
  return { add, change };
}
