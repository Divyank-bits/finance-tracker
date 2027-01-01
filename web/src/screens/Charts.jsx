import { useState } from 'react';
import { MONTH_NAMES, addMonths, investmentTrend, monthOf, monthTrend, rupees, spending } from '../data/calc.js';
import { useTheme } from '../themes/index.js';
import { Amount, Segment, Trend } from '../ui/widgets.jsx';

const RANGES = [{ value: 'month', label: 'Month' }, { value: '3', label: '3 mo' }, { value: '6', label: '6 mo' }, { value: 'year', label: 'Year' }, { value: 'all', label: 'All' }];

// ₹13,020 → ₹13k, so six months fit side by side on a phone
const short = (paise) => (paise >= 100000 ? `₹${Math.round(paise / 10000) / 10}k` : rupees(paise));

const monthLabel = (month) => `${MONTH_NAMES[Number(month.slice(5)) - 1]} ${month.slice(0, 4)}`;

export default function Charts({ app }) {
  const { data, names, today } = app;
  const { scenes, words } = useTheme();
  const [kind, setKind] = useState('month');
  const [month, setMonth] = useState(monthOf(today));
  const [year, setYear] = useState(today.slice(0, 4));
  const trend = monthTrend(data.transactions, today, 6);
  const [picked, setPicked] = useState(5);

  const range = kind === 'month' ? { kind, value: month }
    : kind === 'year' ? { kind, value: year }
    : kind === 'all' ? { kind }
    : { kind: 'from', value: addMonths(monthOf(today), 1 - Number(kind)) };
  const spent = spending(data.transactions, range);

  // at most six parts: the biggest five and the rest together
  const parts = spent.byCategory.length > 6
    ? [...spent.byCategory.slice(0, 5).map(([id, v]) => [names.category(id), v]), ['Others', spent.byCategory.slice(5).reduce((s, [, v]) => s + v, 0)]]
    : spent.byCategory.map(([id, v]) => [names.category(id), v]);
  const biggestAccount = spent.byAccount[0]?.[1] || 1;
  const investments = investmentTrend(data.transactions, today, 6);
  // the orchard opens on the newest month that has something in it
  const [plot, setPlot] = useState(null);
  const grown = investments.reduce((found, m, i) => (m.total ? i : found), investments.length - 1);
  const open = investments[plot ?? grown];
  const invested = investments.reduce((sum, m) => sum + m.total, 0);
  const categories = data.categories.filter((c) => c.type === 'Investment');
  const color = (id) => `var(--invest-${(categories.findIndex((c) => c.id === id) % 6) + 1})`;
  const biggestInvest = Math.max(1, ...investments.map((m) => m.total));

  const stepper = (label, back, forward) => (
    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 12, padding: '0 16px' }}>
      <button type="button" className="pill" aria-label="Earlier" onClick={back}>‹</button>
      <strong style={{ fontSize: 22, fontWeight: 800, minWidth: 130, textAlign: 'center' }}>{label}</strong>
      <button type="button" className="pill" aria-label="Later" onClick={forward}>›</button>
    </div>
  );

  return (
    <scenes.Screen page="charts" kind="stack" title="Charts" note={words.chartsNote}>
        <div className="columns">
        <div className="col">
        <div style={{ padding: '0 16px' }}>
          <Segment items={RANGES} value={kind} onChange={setKind} label="Time to show" />
        </div>
        {kind === 'month' && stepper(monthLabel(month), () => setMonth(addMonths(month, -1)), () => setMonth(addMonths(month, 1)))}
        {kind === 'year' && stepper(year, () => setYear(String(Number(year) - 1)), () => setYear(String(Number(year) + 1)))}

        <section className="card" style={{ flex: 'none', margin: '0 16px', padding: '14px 0', overflow: 'hidden' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', padding: '0 16px' }}>
            <h2 className="h2">{words.spending[0]}<br />{words.spending[1]}</h2>
            <Amount paise={spent.total} size={36} />
          </div>
          <scenes.SpendingChart parts={parts} total={spent.total} />
        </section>

        </div>
        <div className="col">
        <section className="trend">
          <Trend data={trend.map((m) => ({ value: Math.round(m.expense / 100), label: MONTH_NAMES[Number(m.month.slice(5)) - 1] }))}
            index={picked} onIndexChange={setPicked} formatValue={(v) => `₹${Math.round(v).toLocaleString('en-IN')}`}
            unit={`spent · ${rupees(trend[picked]?.income || 0)} came in`} />
        </section>

        {spent.byAccount.length > 0 && (
          <section className="card" style={{ margin: '0 16px' }}>
            <h2 className="h2">Spent from each account</h2>
            {spent.byAccount.map(([id, paise], i) => (
              <div key={id} style={{ marginTop: 12 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontWeight: 800 }}>
                  <span style={{ fontSize: 15 }}>{names.short(id)}</span><span style={{ fontSize: 17 }}>{rupees(paise)}</span>
                </div>
                <scenes.AccountBar share={paise / biggestAccount} index={i} />
              </div>
            ))}
          </section>
        )}

        </div>
        <div className="col" style={{ width: 'auto', flex: '1 1 100%', maxWidth: 804 }}>
        <section className="card" style={{ margin: '0 16px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', gap: 10 }}>
            <div>
              <h2 className="h2">{words.invested}</h2>
              <div className="sub">Invested, last 6 months</div>
            </div>
            <strong style={{ fontSize: 26 }}>{rupees(invested)}</strong>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(6, minmax(0, 1fr))', gap: 4, marginTop: 10 }}>
            {investments.map((m, i) => (
              <button key={m.month} type="button" aria-pressed={m === open} onClick={() => setPlot(i)}
                style={{ border: `2px solid ${m === open ? 'var(--line)' : 'transparent'}`, borderRadius: 12, background: m === open ? 'var(--paper)' : 'transparent', color: 'var(--ink)', font: 'inherit', padding: '2px 0 6px', cursor: 'pointer' }}>
                <scenes.Plant share={m.total / biggestInvest} index={i} />
                <div style={{ fontSize: 13, fontWeight: 700 }}>{MONTH_NAMES[Number(m.month.slice(5)) - 1]}</div>
                <div style={{ fontSize: 14, fontWeight: 800 }}>{short(m.total)}</div>
              </button>
            ))}
          </div>
          {open.total ? open.parts.map((p) => (
            <div key={p.id} style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 8, fontSize: 16, fontWeight: 700 }}>
              <span aria-hidden="true" style={{ width: 12, height: 12, borderRadius: '50%', background: color(p.id) }} />
              <span style={{ flex: 1 }}>{p.name}</span><span>{rupees(p.paise)}</span>
            </div>
          )) : <p style={{ margin: '10px 0 0', fontWeight: 700 }}>Nothing planted in {monthLabel(open.month)} yet.</p>}
        </section>
        </div>
        </div>
    </scenes.Screen>
  );
}
