// Every total on every screen is worked out here from the entries.
// The counting rules are the current app's.
import { INVESTMENT_CATEGORIES, INWARD } from './constants.js';

export const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

const pad = (n) => String(n).padStart(2, '0');
export const dateString = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
export const monthOf = (date) => date.slice(0, 7);

export function addMonths(month, n) {
  const [y, m] = month.split('-').map(Number);
  const d = new Date(y, m - 1 + n, 1);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
}

export const rupees = (paise) => (paise < 0 ? '−₹' : '₹') + Math.round(Math.abs(paise) / 100).toLocaleString('en-IN');

export const live = (txs) => txs.filter((t) => !t.deleted);

const total = (list) => list.reduce((sum, t) => sum + t.amountPaise, 0);
const ofType = (list, ...types) => list.filter((t) => types.includes(t.type));

function sumBy(list, key) {
  const out = {};
  list.forEach((t) => { out[t[key]] = (out[t[key]] || 0) + t.amountPaise; });
  return out;
}

export const ranked = (map) => Object.entries(map).sort((a, b) => b[1] - a[1]);

/** Each loan with what has come back, from the Recover entries that point to it. */
export function lendingView(lending, txs) {
  const back = sumBy(ofType(live(txs), 'Recover').filter((t) => t.lendingId), 'lendingId');
  return lending.map((loan) => {
    // earlierPaise: came back before this app, with no entry of its own
    const returnedPaise = (back[loan.id] || 0) + (loan.earlierPaise || 0);
    const paid = loan.closed || returnedPaise >= loan.amountPaise;
    return {
      ...loan,
      returnedPaise,
      outstandingPaise: paid ? 0 : loan.amountPaise - returnedPaise,
      status: paid ? 'Paid' : returnedPaise > 0 ? 'Partial' : 'Pending',
    };
  });
}

export function homeSummary({ transactions, lending, settings }, today) {
  const month = monthOf(today);
  const mine = live(transactions).filter((t) => t.month === month);
  const expenses = ofType(mine, 'Expense');
  const spent = total(expenses);
  const income = total(ofType(mine, 'Income'));
  const budget = settings.monthlyBudgetPaise;
  const percent = budget ? Math.round((spent / budget) * 100) : 0;
  const [y, m, d] = today.split('-').map(Number);
  return {
    month,
    spent,
    budget,
    percent,
    status: percent >= 100 ? 'Over budget' : percent >= settings.alertPercent ? 'Running low' : 'On track',
    remaining: budget - spent,
    daysToGo: new Date(y, m, 0).getDate() - d,
    income,
    cashback: total(ofType(mine, 'Cashback')),
    savings: income - spent,
    invested: total(ofType(mine, 'Investment')),
    lent: lendingView(lending, transactions).reduce((sum, l) => sum + l.outstandingPaise, 0),
    topCategories: ranked(sumBy(expenses, 'categoryId')).slice(0, 5),
    byAccount: ranked(sumBy(expenses, 'accountId')),
    investedBy: ranked(sumBy(ofType(mine, 'Investment'), 'categoryId')),
  };
}

export function filterHistory(txs, { year, month, accountId, type, query }, names) {
  const q = (query || '').trim().toLowerCase();
  return live(txs)
    .filter((t) => !year || t.date.startsWith(year))
    .filter((t) => !month || t.date.slice(5, 7) === month)
    .filter((t) => !accountId || t.accountId === accountId || t.toAccountId === accountId)
    .filter((t) => !type || t.type === type)
    .filter((t) => !q || [t.description, names.category(t.categoryId), names.account(t.accountId), String(t.amountPaise / 100)]
      .join(' ').toLowerCase().includes(q))
    .sort((a, b) => b.date.localeCompare(a.date) || b.createdAt - a.createdAt);
}

export const historyTotals = (list) => ({
  count: list.length,
  in: total(ofType(list, 'Income', 'Cashback')),
  out: total(ofType(list, 'Expense')),
});

const cell = () => ({ in: 0, out: 0, count: 0 });

function addToCell(c, t) {
  c.count += 1;
  if (INWARD.includes(t.type)) c.in += t.amountPaise;
  else if (t.type !== 'Transfer') c.out += t.amountPaise;
}

/** Months against accounts for one year. */
export function monthlyMatrix(txs, year, today) {
  const cells = {}, months = {}, accounts = {}, lastEntry = {};
  const all = cell();
  live(txs).filter((t) => t.date.startsWith(year)).forEach((t) => {
    const key = `${t.month}|${t.accountId}`;
    addToCell((cells[key] ||= cell()), t);
    addToCell((months[t.month] ||= cell()), t);
    addToCell((accounts[t.accountId] ||= cell()), t);
    addToCell(all, t);
    if (t.date > (lastEntry[t.accountId] || '')) lastEntry[t.accountId] = t.date;
  });
  // months that have not happened yet are left out unless something is dated there
  let last = year < today.slice(0, 4) ? 12 : Number(today.slice(5, 7));
  Object.keys(months).forEach((m) => { last = Math.max(last, Number(m.slice(5))); });
  return { cells, months, accounts, all, lastEntry, monthKeys: Array.from({ length: last }, (_, i) => `${year}-${pad(i + 1)}`) };
}

/** range: {kind: 'month', value: 'YYYY-MM'} | {kind: 'year', value: 'YYYY'} | {kind: 'from', value: 'YYYY-MM'} | {kind: 'all'} */
export function inRange(t, range) {
  if (range.kind === 'month') return t.month === range.value;
  if (range.kind === 'year') return t.date.startsWith(range.value);
  if (range.kind === 'from') return t.month >= range.value;
  return true;
}

export function spending(txs, range) {
  const list = ofType(live(txs), 'Expense').filter((t) => inRange(t, range));
  return { total: total(list), byCategory: ranked(sumBy(list, 'categoryId')), byAccount: ranked(sumBy(list, 'accountId')) };
}

export function monthTrend(txs, today, count = 6) {
  const mine = live(txs);
  return Array.from({ length: count }, (_, i) => {
    const month = addMonths(monthOf(today), i - count + 1);
    const list = mine.filter((t) => t.month === month);
    return { month, expense: total(ofType(list, 'Expense')), income: total(ofType(list, 'Income')) };
  });
}

export function investmentTrend(txs, today, count = 6) {
  const list = ofType(live(txs), 'Investment');
  return Array.from({ length: count }, (_, i) => {
    const month = addMonths(monthOf(today), i - count + 1);
    const mine = list.filter((t) => t.month === month);
    const by = sumBy(mine, 'categoryId');
    return { month, total: total(mine), parts: INVESTMENT_CATEGORIES.filter((c) => by[c.id]).map((c) => ({ id: c.id, name: c.name, paise: by[c.id] })) };
  });
}

// short words like "ola" or "emi" must stand alone, or they match inside "chocolate" and "premium"
function appears(word, text) {
  if (word.length > 4) return text.includes(word);
  const safe = word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`\\b${safe}${word.length > 3 ? '' : '\\b'}`).test(text);
}

/** The longest keyword that appears in the text wins. */
export function matchCategory(description, categories, type) {
  const text = description.toLowerCase();
  let best = null, length = 0;
  categories.filter((c) => c.active && (!type || c.type === type)).forEach((c) => {
    c.keywords.forEach((k) => {
      const word = k.trim().toLowerCase();
      if (word && word.length > length && appears(word, text)) { best = c; length = word.length; }
    });
  });
  return best;
}

// a day of the month, or the month's last day if it is shorter
const dayIn = (month, day) => {
  const [y, m] = month.split('-').map(Number);
  return `${month}-${pad(Math.min(day, new Date(y, m, 0).getDate()))}`;
};

/** What a credit card's page shows, worked out from its entries. */
export function cardSummary(card, txs, today) {
  const month = monthOf(today);
  const mine = live(txs);
  let statement = null;
  if (card.statementDay) {
    statement = dayIn(month, card.statementDay);
    if (statement > today) statement = dayIn(addMonths(month, -1), card.statementDay);
  }
  const since = mine.filter((t) => t.date <= today && (statement ? t.date > statement : t.month === month));
  const onCard = since.filter((t) => t.accountId === card.id);
  const spent = total(ofType(onCard, 'Expense', 'Investment', 'Lend')) - total(ofType(onCard, 'Recover', 'Cashback'));
  let due = null;
  if (card.dueDay) {
    due = dayIn(month, card.dueDay);
    if (due < today) due = dayIn(addMonths(month, 1), card.dueDay);
  }
  const payments = mine.filter((t) => t.type === 'Transfer' && t.toAccountId === card.id).sort((a, b) => b.date.localeCompare(a.date));
  return {
    statement,
    due,
    spent,
    used: card.limitPaise ? Math.max(0, spent) / card.limitPaise : 0,
    cashback: total(mine.filter((t) => t.type === 'Cashback' && t.accountId === card.id && t.month === month)),
    lastPayment: payments[0] || null,
  };
}
