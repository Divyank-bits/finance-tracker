// The app's data and the rules for changing it.
// Every change is a list of records to write, handed to `persist` (Firestore, or nothing in the demo).
import { KEYWORDS_VERSION, defaultData, slug } from './constants.js';
import { monthOf } from './calc.js';

const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const LISTS = ['transactions', 'lending', 'accounts', 'categories'];

export function createStore(initial = {}, persist = () => {}) {
  // `all` keeps deleted records too; `view` is what the screens see.
  const all = { settings: initial.settings || null };
  LISTS.forEach((name) => { all[name] = new Map((initial[name] || []).map((r) => [r.id, r])); });
  let view;
  const listeners = new Set();
  let clock = 0;
  const tick = () => { clock = Math.max(Date.now(), clock + 1); return clock; };

  const byOrder = (a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name);
  const publish = () => {
    view = { settings: all.settings };
    LISTS.forEach((name) => { view[name] = [...all[name].values()].filter((r) => !r.deleted); });
    view.accounts.sort(byOrder);
    view.categories.sort(byOrder);
    listeners.forEach((fn) => fn());
  };
  publish();

  const read = (w) => (w.collection === 'settings' ? all.settings : all[w.collection].get(w.id));
  const put = (writes) => {
    writes.forEach((w) => {
      if (w.collection === 'settings') all.settings = w.doc;
      else all[w.collection].set(w.id, w.doc);
    });
    publish();
    persist(writes);
  };
  // Saves the changes and returns a function that puts things back.
  const commit = (writes) => {
    const before = writes.map((w) => read(w));
    put(writes);
    return () => put(writes.map((w, i) => ({
      ...w, doc: before[i] ? { ...before[i], updatedAt: tick() } : { ...w.doc, deleted: true, updatedAt: tick() },
    })));
  };
  const write = (collection, doc) => ({ collection, id: doc.id, doc: { ...doc, updatedAt: tick() } });

  /** Keeps the lending list in step with a Lend entry. */
  const lendingFor = (tx, person, dueDate) => {
    const old = all.lending.get(tx.lendingId);
    if (tx.type !== 'Lend') {
      // the entry used to be the loan itself, so the loan goes with it
      const writes = old && old.txId === tx.id && !old.deleted ? [write('lending', { ...old, deleted: true })] : [];
      return { writes, lendingId: tx.type === 'Recover' ? tx.lendingId || null : null };
    }
    const own = old && old.txId === tx.id ? old : null;
    const loan = {
      id: own?.id || newId(), txId: tx.id, person: (person ?? own?.person ?? '').trim() || tx.description,
      amountPaise: tx.amountPaise, date: tx.date, dueDate: dueDate ?? own?.dueDate ?? '', note: tx.note, closed: own?.closed || false, earlierPaise: own?.earlierPaise || 0, deleted: false,
    };
    return { writes: [write('lending', loan)], lendingId: loan.id };
  };

  const build = (input, existing) => {
    const { person, dueDate, ...fields } = input;
    const tx = {
      id: newId(), toAccountId: null, categoryId: null, description: '', note: '', cashbackPaise: 0,
      lendingId: null, source: 'manual', bankRef: null, toCheck: false, deleted: false,
      createdAt: tick(), ...existing, ...fields,
    };
    tx.month = monthOf(tx.date);
    if (tx.type !== 'Transfer') tx.toAccountId = null;
    else tx.categoryId = null;
    const linked = lendingFor(tx, person, dueDate);
    tx.lendingId = linked.lendingId;
    return [write('transactions', tx), ...linked.writes];
  };

  return {
    get: () => view,
    subscribe(fn) {
      listeners.add(fn);
      return () => listeners.delete(fn);
    },
    /** Takes records that came from the database. Nothing is written back. */
    receive(collection, docs) {
      if (collection === 'settings') all.settings = docs[0] || all.settings;
      else docs.forEach((doc) => all[collection].set(doc.id, doc));
      publish();
    },
    /** True if the record exists, even if it was deleted. */
    has: (collection, id) => all[collection].has(id),
    /** Saves the records planned by the Sheet copy. */
    copyIn(writes) {
      put(writes.map((w) => ({ ...w, doc: { ...w.doc, updatedAt: tick() } })));
    },
    addTransaction(input) {
      return commit(build(input));
    },
    updateTransaction(id, input) {
      return commit(build(input, all.transactions.get(id)));
    },
    deleteTransaction(id) {
      const gone = all.transactions.get(id);
      const writes = [write('transactions', { ...gone, deleted: true })];
      const loan = gone.type === 'Lend' ? all.lending.get(gone.lendingId) : null;
      if (loan) writes.push(write('lending', { ...loan, deleted: true }));
      return commit(writes);
    },
    /** Saves rows from the import review as one change. */
    importTransactions(rows) {
      const inThisFile = new Map();
      return commit(rows.flatMap(({ again, ...row }) => {
        // the same bank reference always gets the same ID, so it cannot be saved twice
        let id = newId();
        if (row.bankRef) {
          const base = slug(`${row.accountId}-${row.bankRef}-${row.date}-${row.amountPaise}`);
          // one statement can repeat a reference; those are separate payments
          let n = (inThisFile.get(base) || 0) + 1;
          id = n === 1 ? base : `${base}-${n}`;
          while (again && all.transactions.has(id)) { n += 1; id = `${base}-${n}`; }
          inThisFile.set(base, n);
        }
        return build({ ...row, id, source: 'import', deleted: false });
      }));
    },
    setBudget(paise) {
      commit([{ collection: 'settings', id: 'app', doc: { ...all.settings, monthlyBudgetPaise: paise, updatedAt: tick() } }]);
    },
    /** Adds or changes a category. Returns false if the name is empty or taken. */
    saveCategory(input) {
      const old = input.id ? all.categories.get(input.id) : null;
      const name = (input.name ?? old?.name ?? '').trim();
      const type = input.type || old?.type;
      if (!name || view.categories.some((c) => c.id !== old?.id && c.type === type && c.name.toLowerCase() === name.toLowerCase())) return false;
      let id = old?.id || slug(name) || newId();
      if (!old && all.categories.has(id)) id = `${id}-${newId()}`;
      const order = Math.max(0, ...view.categories.map((c) => c.order ?? 0)) + 1;
      commit([write('categories', { active: true, icon: '💸', keywords: [], order, ...old, ...input, id, name, type })]);
      return true;
    },
    /** Changes an account, or adds one. Returns false if the name is empty or taken. */
    saveAccount(input) {
      const old = input.id ? all.accounts.get(input.id) : null;
      const name = (input.name ?? old?.name ?? '').trim();
      if (!name || view.accounts.some((a) => a.id !== old?.id && a.name.toLowerCase() === name.toLowerCase())) return false;
      let id = old?.id || slug(name) || newId();
      if (!old && all.accounts.has(id)) id = `${id}-${newId()}`;
      const order = Math.max(0, ...view.accounts.map((a) => a.order ?? 0)) + 1;
      const short = old && old.name === name ? old.short : name;
      commit([write('accounts', { kind: 'bank', active: true, openingPaise: 0, order, ...old, ...input, id, name, short })]);
      return true;
    },
    /** Gives existing data the built-in keywords added since it was made. Removes nothing. */
    upgrade() {
      if (!all.settings || !view.categories.length || all.settings.keywordsVersion >= KEYWORDS_VERSION) return;
      const writes = defaultData().categories.flatMap((start) => {
        const mine = all.categories.get(start.id);
        const more = mine ? start.keywords.filter((k) => !mine.keywords.includes(k)) : [];
        return more.length ? [write('categories', { ...mine, keywords: [...mine.keywords, ...more] })] : [];
      });
      commit([...writes, { collection: 'settings', id: 'app', doc: { ...all.settings, keywordsVersion: KEYWORDS_VERSION, updatedAt: tick() } }]);
    },
    addAccount(name) {
      const clean = name.trim();
      if (!clean || view.accounts.some((a) => a.name.toLowerCase() === clean.toLowerCase())) return false;
      const order = Math.max(0, ...view.accounts.map((a) => a.order ?? 0)) + 1;
      commit([write('accounts', { id: slug(clean) || newId(), name: clean, short: clean, kind: 'bank', active: true, openingPaise: 0, order })]);
      return true;
    },
  };
}
