// Turns the old app's Google Sheet (downloaded as .xlsx) into this app's records.
// Nothing here writes: planCopy says what would be saved and what looks doubled.
import { live, monthOf } from './calc.js';
import { TYPES, slug } from './constants.js';
import { parseDate } from './statements.js';

const text = (v) => String(v ?? '').trim();
const same = (a, b) => text(a).toLowerCase() === text(b).toLowerCase();
const paise = (v) => Math.round((typeof v === 'number' ? v : Number(text(v).replace(/[₹,\s]/g, ''))) * 100);

// the Sheet keeps times in Indian time
function moment(v) {
  if (typeof v === 'number' && v > 20000) return Math.round((v - 25569) * 86400000 - 19800000);
  const t = Date.parse(`${text(v).replace(' ', 'T')}+05:30`);
  return Number.isNaN(t) ? null : t;
}

/** A tab's rows as objects keyed by heading (lower case), with the row number in the Sheet. */
function table(sheets, name) {
  const rows = sheets[name] || [];
  const head = (rows[0] || []).map((h) => text(h).toLowerCase());
  return rows.slice(1)
    .map((cells, i) => ({ row: i + 2, ...Object.fromEntries(head.map((h, j) => [h, cells[j]])) }))
    .filter((r) => head.some((h) => text(r[h]) !== ''));
}

const USUAL = {
  Expense: 'miscellaneous', Income: 'other-income', Cashback: 'cashback-rewards', Recover: 'refunds',
  Investment: 'other-investment', Lend: 'personal-lend',
};

/**
 * sheets: {tab name: rows}. data: what the app has now. has(collection, id): also true for deleted records.
 */
export function planCopy(sheets, data, has) {
  if (!sheets.Transactions) throw new Error('This file has no Transactions tab. Download the whole Sheet as Excel and choose that.');
  const writes = [];
  const put = (collection, doc) => writes.push({ collection, id: doc.id, doc });
  const accounts = data.accounts.map((a) => ({ ...a }));
  const categories = data.categories.map((c) => ({ ...c }));
  const changed = new Set(); // accounts and categories to write
  const newAccounts = [];
  const newCategories = [];
  const nextOrder = (list) => Math.max(0, ...list.map((x) => x.order ?? 0)) + 1;

  const accountFor = (value) => {
    const name = text(value) || 'Not given';
    let found = accounts.find((a) => same(a.name, name)) || accounts.find((a) => same(a.short, name));
    if (!found) {
      found = { id: slug(name) || 'account', name, short: name, kind: 'bank', active: true, openingPaise: 0, order: nextOrder(accounts) };
      accounts.push(found);
      changed.add(found);
      newAccounts.push(name);
    }
    return found;
  };
  const addCategory = (name, type, extra = {}) => {
    let id = slug(name) || 'category';
    while (categories.some((c) => c.id === id)) id = `${id}-${slug(type)}`;
    const made = { id, name, type, icon: '💸', active: true, keywords: [], order: nextOrder(categories), ...extra };
    categories.push(made);
    changed.add(made);
    newCategories.push(name);
    return made;
  };
  const categoryFor = (value, type) => {
    const name = text(value);
    if (!name) return USUAL[type];
    return (categories.find((c) => c.type === type && same(c.name, name)) || categories.find((c) => same(c.name, name)) || addCategory(name, type)).id;
  };

  table(sheets, 'Accounts').forEach((r) => { if (text(r['account name'] ?? r.account ?? r.name)) accountFor(r['account name'] ?? r.account ?? r.name); });
  (sheets.Categories || []).slice(1).forEach(([name, active, type, icon]) => {
    const kind = TYPES.find((t) => same(t, type)) || 'Expense';
    if (text(name) && kind !== 'Transfer' && !categories.some((c) => same(c.name, name))) {
      addCategory(text(name), kind, { icon: text(icon) || '💸', active: !same(active, 'no') });
    }
  });

  // ── entries ──
  const skipped = [];
  const entries = [];
  const seen = new Map();
  const oldIds = new Map();
  let monthDiffers = 0;
  table(sheets, 'Transactions').forEach((r) => {
    const date = parseDate(r.date);
    const type = TYPES.find((t) => same(t, r.type));
    const amountPaise = paise(r.amount);
    const why = !date ? 'the date cannot be read' : !type ? `unknown type "${text(r.type)}"` : !(amountPaise > 0) ? 'no amount' : '';
    if (why) { skipped.push({ row: r.row, why, description: text(r.description) }); return; }

    const oldId = text(r.id);
    oldIds.set(oldId, (oldIds.get(oldId) || 0) + 1);
    const created = moment(r['created at']);
    // the Sheet reuses IDs, so the time it was added tells entries apart; copying again adds nothing twice
    const key = slug(`sheet-${oldId || 'row'}-${created ?? `${date}-${amountPaise}`}`);
    const n = (seen.get(key) || 0) + 1;
    seen.set(key, n);
    // the Sheet may turn its Month text into a date
    const month = typeof r.month === 'number' ? parseDate(r.month)?.slice(0, 7) : text(r.month).slice(0, 7);
    if (month && month !== monthOf(date)) monthDiffers += 1;

    entries.push({
      id: n > 1 ? `${key}-${n}` : key, date, month: monthOf(date), type, amountPaise,
      accountId: accountFor(r.account).id, toAccountId: null,
      categoryId: type === 'Transfer' ? null : categoryFor(r.category, type),
      description: text(r.description), note: text(r.notes), cashbackPaise: paise(r['cashback amount']) || 0,
      lendingId: null, source: 'sheet', bankRef: null, toCheck: false, deleted: false,
      createdAt: created ?? Date.parse(`${date}T00:00:00+05:30`),
      oldId, oldLink: text(r['linked tx id']), row: r.row,
    });
  });

  // ── lending ──
  const loans = [];
  const taken = new Set();
  let unlinked = 0;
  table(sheets, 'Lending Tracker').forEach((r) => {
    const amountPaise = paise(r.amount);
    const link = text(r['linked tx id']);
    const person = text(r.person) || 'Not named';
    const date = parseDate(r['date lent']);
    if (!(amountPaise > 0)) { skipped.push({ row: r.row, why: 'lending row with no amount', description: person }); return; }
    const free = entries.filter((t) => t.type === 'Lend' && !taken.has(t.id) && link && t.oldId === link);
    const tx = free.find((t) => t.amountPaise === amountPaise && t.date === date) || free.find((t) => t.amountPaise === amountPaise) || free[0] || null;
    if (tx) taken.add(tx.id);
    else unlinked += 1;
    const loan = {
      id: slug(`sheet-loan-${person}-${date}-${amountPaise}-${r.row}`), txId: tx?.id || null, person, amountPaise,
      date: date || tx?.date || '', dueDate: parseDate(r['due date']) || '', note: text(r.notes),
      closed: same(r.status, 'paid'), deleted: false,
    };
    if (tx) tx.lendingId = loan.id;
    loans.push({ loan, repaid: paise(r['repaid amount']) || 0, link });
  });
  entries.filter((t) => t.type === 'Recover' && t.oldLink).forEach((t) => {
    const lent = entries.filter((e) => e.type === 'Lend' && e.oldId === t.oldLink && e.lendingId && e.date <= t.date).sort((a, b) => b.date.localeCompare(a.date))[0];
    if (lent) t.lendingId = lent.lendingId;
  });
  loans.forEach(({ loan, repaid }) => {
    // money the Sheet says came back without its own entry
    const recorded = entries.filter((t) => t.type === 'Recover' && t.lendingId === loan.id).reduce((n, t) => n + t.amountPaise, 0);
    loan.earlierPaise = Math.max(0, repaid - recorded);
    if (!has('lending', loan.id)) put('lending', loan);
  });

  // ── doubles: flagged, never removed ──
  const fresh = entries.filter((t) => !has('transactions', t.id));
  const typedHere = live(data.transactions).filter((t) => t.source !== 'sheet');
  const groups = new Map();
  [...entries, ...typedHere].forEach((t) => {
    const key = `${t.date}|${t.type}|${t.amountPaise}|${t.accountId}`;
    groups.set(key, [...(groups.get(key) || []), t]);
  });
  const doubles = [...groups.values()].filter((g) => g.length > 1).map((g) => ({
    exact: new Set(g.map((t) => text(t.description).toLowerCase())).size < g.length,
    items: g,
  }));
  doubles.forEach((g) => g.items.forEach((t) => { if (t.source === 'sheet') Object.assign(t, { toCheck: true, double: true }); }));
  fresh.forEach(({ row, oldLink, ...doc }) => put('transactions', doc));

  // ── budget, cards, keywords ──
  let budgetPaise = null;
  (sheets['Budget Settings'] || []).forEach(([label, value]) => {
    if (/budget/i.test(text(label)) && !/alert|%|updated/i.test(text(label)) && paise(value) > 0 && budgetPaise === null) budgetPaise = paise(value);
  });
  // only if the budget here is still the starting one
  if (budgetPaise && data.settings.monthlyBudgetPaise === 7000000 && budgetPaise !== 7000000) {
    put('settings', { ...data.settings, id: 'app', monthlyBudgetPaise: budgetPaise });
  }

  const day = (v) => {
    if (typeof v === 'number' && v >= 1 && v <= 31) return Math.round(v);
    const date = parseDate(v);
    if (date) return Number(date.slice(8));
    const n = parseInt(text(v), 10);
    return n >= 1 && n <= 31 ? n : null;
  };
  table(sheets, 'Credit Card Tracker').forEach((r) => {
    const name = text(r['card name']).toLowerCase();
    const word = ['sapphiro', 'millennia', 'amazon'].find((w) => name.includes(w));
    const card = accounts.find((a) => a.kind === 'card' && (same(a.name, name) || (word && a.name.toLowerCase().includes(word))));
    if (!card) return;
    // fill only what is empty here
    const from = { limitPaise: paise(r['credit limit']) || 0, statementDay: day(r['statement date']), dueDay: day(r['due date']), rewardPoints: Math.round(Number(r['reward points']) || 0) };
    Object.entries(from).forEach(([field, value]) => {
      if (value && !card[field]) { card[field] = value; changed.add(card); }
    });
  });

  const known = new Set(categories.flatMap((c) => c.keywords || []));
  let keywords = 0;
  table(sheets, 'Keyword Mapping').forEach((r) => {
    const word = text(r.keyword).toLowerCase();
    const category = categories.find((c) => same(c.name, r.category));
    // the Sheet's 'Transfer' words (hdfc, payment…) would catch nearly everything
    if (!word || !category || known.has(word) || same(r.category, 'transfer') || same(r.type, 'transfer')) return;
    known.add(word);
    category.keywords = [...(category.keywords || []), word];
    changed.add(category);
    keywords += 1;
  });
  accounts.filter((a) => changed.has(a)).forEach((a) => put('accounts', a));
  categories.filter((c) => changed.has(c)).forEach((c) => put('categories', c));

  return {
    writes,
    entries,
    report: {
      found: entries.length,
      adding: fresh.length,
      loans: loans.length,
      unlinked,
      skipped,
      doubles,
      repeatedIds: [...oldIds.values()].filter((n) => n > 1).length,
      monthDiffers,
      newAccounts,
      newCategories,
      keywords,
    },
  };
}

/** Compares count and total for every month, account and type: the Sheet against the app. */
export function compareCopy(entries, transactions) {
  const here = new Map(transactions.map((t) => [t.id, t]));
  const sum = (list) => {
    const out = new Map();
    list.forEach((t) => {
      const key = `${monthOf(t.date)}|${t.accountId}|${t.type}`;
      const [count, total] = out.get(key) || [0, 0];
      out.set(key, [count + 1, total + t.amountPaise]);
    });
    return out;
  };
  const sheet = sum(entries);
  const app = sum(entries.map((t) => here.get(t.id)).filter(Boolean));
  const wrong = [...sheet].filter(([key, [count, total]]) => app.get(key)?.[0] !== count || app.get(key)?.[1] !== total).map(([key]) => key);
  return { checked: new Set([...sheet.keys()].map((k) => k.split('|').slice(0, 2).join('|'))).size, wrong };
}

/** Reads every tab of the downloaded file. */
export async function readBook(buffer) {
  const XLSX = await import('xlsx');
  const book = XLSX.read(new Uint8Array(buffer), { type: 'array', raw: true });
  return Object.fromEntries(book.SheetNames.map((name) => [name, XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1, raw: true, defval: '' })]));
}
