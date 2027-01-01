import { useEffect, useRef, useState } from 'react';
import { lendingView, rupees } from '../data/calc.js';
import { INWARD, TYPES } from '../data/constants.js';
import { useTheme } from '../themes/index.js';
import { Chips as ChipRow, Hold } from '../ui/widgets.jsx';

const Chips = ({ title, ...props }) => (
  <div>
    {title && <div className="label" style={{ marginBottom: 4 }}>{title}</div>}
    <div className="chips" style={{ overflowX: 'auto', scrollbarWidth: 'none', margin: '-5px -16px', padding: '0 9px' }}>
      <ChipRow label={title || 'Type'} {...props} />
    </div>
  </div>
);

export default function Add({ app, id }) {
  const { data, names, today, go, say, store } = app;
  const { scenes } = useTheme();
  const editing = data.transactions.find((t) => t.id === id && !t.deleted);
  const oldLoan = data.lending.find((l) => l.id === editing?.lendingId);

  const categoriesFor = (type) => data.categories.filter((c) => c.active && c.type === type);
  const [form, setForm] = useState(() => ({
    type: editing?.type || 'Expense',
    accountId: editing?.accountId || data.accounts[0].id,
    // a copied transfer may not say where it went; leave that empty
    toAccountId: editing?.type === 'Transfer' ? editing.toAccountId : data.accounts[2].id,
    categoryId: editing?.categoryId || categoriesFor('Expense')[0].id,
    amount: editing ? String(editing.amountPaise / 100) : '',
    date: editing?.date || today,
    description: editing?.description || '',
    note: editing?.note || '',
    person: editing?.type === 'Lend' ? oldLoan?.person || '' : '',
    dueDate: editing?.type === 'Lend' ? oldLoan?.dueDate || '' : '',
    lendingId: editing?.type === 'Recover' ? editing.lendingId : null,
  }));
  const put = (change) => setForm((f) => ({ ...f, ...change }));
  const bind = (key) => ({ value: form[key], onChange: (e) => put({ [key]: e.target.value }) });

  const [saving, setSaving] = useState(false);
  const timer = useRef(null);
  useEffect(() => () => clearTimeout(timer.current), []);

  const categories = categoriesFor(form.type);
  const openLoans = lendingView(data.lending, data.transactions).filter((l) => l.status !== 'Paid' || l.id === form.lendingId);
  const inward = INWARD.includes(form.type);
  const amount = parseFloat(form.amount) || 0;

  const setType = (type) => put({ type, categoryId: categoriesFor(type)[0]?.id || null, lendingId: null });
  const pickLoan = (loanId) => {
    const loan = openLoans.find((l) => l.id === loanId);
    const lentFrom = data.transactions.find((t) => t.id === loan.txId)?.accountId;
    put({ lendingId: loan.id, amount: String(loan.outstandingPaise / 100), description: `${loan.person} paid back`, accountId: lentFrom || form.accountId });
  };

  const submit = () => {
    if (saving) return;
    if (amount <= 0) return say('Enter an amount first');
    if (!form.date) return say('Choose a date first');
    if (form.type === 'Transfer' && form.toAccountId === form.accountId) return say('Choose two different accounts');
    const categoryId = form.type === 'Transfer' ? null : form.categoryId;
    const input = {
      type: form.type, accountId: form.accountId, toAccountId: form.toAccountId, categoryId,
      amountPaise: Math.round(amount * 100), date: form.date, note: form.note,
      description: form.description.trim() || names.category(categoryId) || form.type,
      lendingId: form.type === 'Recover' && categoryId === 'lend-recovery' ? form.lendingId : null,
      ...(form.type === 'Lend' ? { person: form.person, dueDate: form.dueDate } : {}),
    };
    if (editing) input.toCheck = false; // saving it yourself is checking it
    if (editing) input.lendingId = form.type === 'Lend' ? editing.lendingId : input.lendingId;
    setSaving(true);
    // saved at once; the theme's drawing only delays the change of screen
    const undo = editing ? store.updateTransaction(editing.id, input) : store.addTransaction(input);
    timer.current = setTimeout(() => {
      const into = ['Income', 'Cashback', 'Recover'].includes(input.type);
      if (!editing && (into || input.type === 'Expense')) app.setSpent({ paise: input.amountPaise, into });
      go(editing ? 'history' : 'home');
      say(editing ? 'Transaction updated' : 'Transaction added!', `${input.description} · ${rupees(input.amountPaise)}`, undo, { picture: input.type === 'Recover' ? 'loan-returned' : 'entry-saved' });
    }, 1100);
    return undefined;
  };

  const markChecked = () => {
    const undo = store.updateTransaction(editing.id, { toCheck: false, double: false });
    say('Marked as checked', editing.description, undo);
  };

  const remove = () => {
    const undo = store.deleteTransaction(editing.id);
    timer.current = setTimeout(() => {
      go('history');
      say(`${editing.description} deleted`, rupees(editing.amountPaise), undo);
    }, 450);
  };

  const toName = form.type === 'Transfer' ? names.short(form.toAccountId) : names.category(form.categoryId);
  const headerDate = new Date(`${today}T00:00`).toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short' });

  return (
    <scenes.Add title={editing ? 'Edit' : 'Add'} note={headerDate}
      check={editing?.toCheck && (
        <section className="card" style={{ flex: 'none' }}>
          <div style={{ fontWeight: 800 }}>{editing.double ? 'This may be a double.' : 'This entry needs a check.'}</div>
          <div className="sub" style={{ marginBottom: 10 }}>Once it is right, mark it as checked.</div>
          <button type="button" className="pill" onClick={markChecked}>Mark as checked</button>
        </section>
      )}
      types={<Chips items={TYPES.map((t) => ({ value: t, label: t === 'Investment' ? 'Invest' : t }))} value={form.type} onChange={setType} />}
      amount={{
        paise: amount * 100, inward, saving, from: names.short(form.accountId), to: toName,
        input: { value: form.amount, onChange: (e) => put({ amount: e.target.value.replace(/[^0-9.]/g, '').slice(0, 9) }), inputMode: 'decimal', placeholder: '0', 'aria-label': 'Amount' },
      }}
      choices={(
        <>
          <Chips title={form.type === 'Transfer' ? 'From account' : 'Account'} items={data.accounts.map((a) => ({ value: a.id, label: a.short }))} value={form.accountId} onChange={(accountId) => put({ accountId })} />
          {form.type === 'Transfer' && <Chips title="To account" items={data.accounts.map((a) => ({ value: a.id, label: a.short }))} value={form.toAccountId} onChange={(toAccountId) => put({ toAccountId })} />}
          {categories.length > 0 && <Chips key={form.type} title="Category" items={categories.map((c) => ({ value: c.id, label: `${c.icon} ${c.name}` }))} value={form.categoryId} onChange={(categoryId) => put({ categoryId })} />}
          {form.type === 'Recover' && form.categoryId === 'lend-recovery' && openLoans.length > 0 && (
            <Chips title="Who paid back?" items={openLoans.map((l) => ({ value: l.id, label: `${l.person} ${rupees(l.outstandingPaise || l.amountPaise)}` }))} value={form.lendingId || ''} onChange={pickLoan} />
          )}
        </>
      )}
      form={(
        <>
          {form.type === 'Lend' && (
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 10 }}>
              <label className="label">Person<input className="field" {...bind('person')} placeholder="Who borrowed?" /></label>
              <label className="label">Due date<input className="field" type="date" {...bind('dueDate')} /></label>
            </div>
          )}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 10 }}>
            <label className="label">Date<input className="field" type="date" {...bind('date')} /></label>
            <label className="label">Description<input className="field" {...bind('description')} placeholder="Swiggy dinner" /></label>
          </div>
          <label className="label">Notes (optional)<input className="field" {...bind('note')} /></label>
          <div style={{ display: 'grid', gap: 10, gridTemplateColumns: editing ? '1fr 1fr' : '1fr' }}>
            <button type="button" className="button" onClick={submit} style={{ height: 56, borderRadius: 16, fontSize: 20, padding: 0 }}>{saving ? 'Saving…' : editing ? 'Save Changes' : 'Add Transaction'}</button>
            {editing && <Hold onHold={remove} />}
          </div>
        </>
      )} />
  );
}
