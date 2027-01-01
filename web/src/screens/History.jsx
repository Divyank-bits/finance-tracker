import { useState } from 'react';
import { MONTH_NAMES, addMonths, dateString, filterHistory, historyTotals, monthOf, rupees } from '../data/calc.js';
import { INWARD, TYPES } from '../data/constants.js';
import { useTheme } from '../themes/index.js';
import { Moment } from '../ui/parts.jsx';
import { EntryRow } from '../ui/widgets.jsx';

const PAGE = 100;

function dayName(date, today) {
  if (date === today) return 'Today';
  const d = new Date(`${today}T00:00`);
  d.setDate(d.getDate() - 1);
  if (date === dateString(d)) return 'Yesterday';
  return new Date(`${date}T00:00`).toLocaleDateString('en-IN', { weekday: 'long', day: 'numeric', month: 'short' });
}

// The filters are kept while you go to edit an entry and come back.
let saved = null;

export default function History({ app }) {
  const { data, names, today, go, say, store } = app;
  const { scenes } = useTheme();
  const [filter, setFilterState] = useState(() => saved || { year: today.slice(0, 4), month: today.slice(5, 7), accountId: '', type: '', query: '' });
  const [open, setOpen] = useState(null);
  const [limit, setLimit] = useState(PAGE);
  const setFilter = (change) => {
    saved = { ...filter, ...change };
    setFilterState(saved);
    setLimit(PAGE);
    setOpen(null);
  };

  const list = filterHistory(data.transactions, filter, names);
  const totals = historyTotals(list);
  const thisYear = Number(today.slice(0, 4));
  const firstYear = Math.min(thisYear, ...data.transactions.map((t) => Number(t.date.slice(0, 4))));
  const years = Array.from({ length: thisYear - firstYear + 1 }, (_, i) => String(thisYear - i));
  const lastMonth = addMonths(monthOf(today), -1);

  const remove = (t) => {
    const undo = store.deleteTransaction(t.id);
    say(`${t.description} deleted`, rupees(t.amountPaise), undo);
  };

  let bend = 1, lastDay = '';
  const flip = () => { const b = bend; bend = -bend; return b; };

  return (
    <scenes.Screen page="history" title="History" note={`${totals.count} ${totals.count === 1 ? 'entry' : 'entries'}`}>
        <div className="columns">
        <div className="col side">
        <div className="filters">
        <div style={{ padding: '4px 16px 0', position: 'relative', zIndex: 2 }}>
          <input className="field" value={filter.query} onChange={(e) => setFilter({ query: e.target.value })} placeholder="Search Swiggy, rent, SBI…" aria-label="Search entries" />
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginTop: 4 }}>
            <select className="field" aria-label="Month" value={filter.month} onChange={(e) => setFilter({ month: e.target.value })}>
              <option value="">All months</option>
              {MONTH_NAMES.map((m, i) => <option key={m} value={String(i + 1).padStart(2, '0')}>{m}</option>)}
            </select>
            <select className="field" aria-label="Year" value={filter.year} onChange={(e) => setFilter({ year: e.target.value })}>
              <option value="">All years</option>
              {years.map((y) => <option key={y} value={y}>{y}</option>)}
            </select>
          </div>
        </div>
        <div className="row-scroll" style={{ padding: '8px 16px 0' }}>
          {[{ id: '', short: 'All accounts' }, ...data.accounts].map((a) => (
            <button key={a.id} type="button" className="pill" aria-pressed={filter.accountId === a.id} onClick={() => setFilter({ accountId: a.id })}>{a.short}</button>
          ))}
        </div>
        <div className="row-scroll" style={{ padding: '8px 16px 0' }}>
          {['', ...TYPES].map((type) => (
            <button key={type} type="button" className="pill" aria-pressed={filter.type === type} onClick={() => setFilter({ type })}>{type || 'All'}</button>
          ))}
        </div>
        <div style={{ display: 'flex', justifyContent: 'space-between', padding: '10px 18px 30px', fontSize: 17, fontWeight: 800 }}>
          <span className="money-in">In +{rupees(totals.in)}</span>
          <span>Spent −{rupees(totals.out)}</span>
        </div>
        </div>
        </div>
        <div className="col list">
        {list.slice(0, limit).map((t, i) => {
          const newDay = t.date !== lastDay;
          lastDay = t.date;
          const delay = `${Math.min(i * 0.05, 0.6)}s`;
          const inward = INWARD.includes(t.type);
          const label = t.type === 'Transfer' ? `To ${names.short(t.toAccountId) || 'another account'}` : names.category(t.categoryId) || t.type;
          return (
            <div key={t.id}>
              {newDay && <scenes.DaySign name={dayName(t.date, today)} first={!i} bend={flip()} delay={delay} />}
              <scenes.Entry paise={t.amountPaise} inward={inward} bend={flip()} delay={delay}>
                  <EntryRow rowId={t.id} name={t.description} open={open === t.id} onOpenChange={(on) => setOpen((now) => (on ? t.id : now === t.id ? null : now))} onEdit={() => go('add', t.id)} onDelete={() => remove(t)}>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 18, fontWeight: 700, lineHeight: 1.2, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.description}</div>
                      <div className="sub" style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.toCheck ? 'To check · ' : ''}{label} · {names.short(t.accountId)}</div>
                    </div>
                    <div style={{ fontSize: 22, fontWeight: 800, letterSpacing: -0.5, color: inward ? 'var(--money-in)' : 'var(--ink)' }}>{inward ? '+' : t.type === 'Transfer' ? '' : '−'}{rupees(t.amountPaise)}</div>
                  </EntryRow>
              </scenes.Entry>
            </div>
          );
        })}

        {list.length > limit && (
          <div style={{ padding: 16 }}><button type="button" className="button" style={{ width: '100%' }} onClick={() => setLimit(limit + PAGE)}>Show more</button></div>
        )}
        {!list.length && (
          <div className="nothing" style={{ margin: '4px 18px', fontSize: 18, fontWeight: 700 }}>
            <Moment name="nothing-found" />
            <p>Nothing here. Try another month, account or type.</p>
            {filter.month === today.slice(5, 7) && (
              <button type="button" className="button" onClick={() => setFilter({ year: lastMonth.slice(0, 4), month: lastMonth.slice(5) })}>See last month</button>
            )}
          </div>
        )}
        {list.length > 0 && list.length <= limit && <scenes.HistoryEnd bend={-bend} />}
        </div>
        </div>
    </scenes.Screen>
  );
}
