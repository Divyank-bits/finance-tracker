import { useState } from 'react';
import { MONTH_NAMES, addMonths, investmentTrend, monthOf, monthTrend, rupees, spending } from '../data/calc.js';
import { Tree, WaveHeader } from '../ui/parts.jsx';
import { Counter, RiverSegment, RiverTrend } from '../ui/river.jsx';

const RANGES = [{ value: 'month', label: 'Month' }, { value: '3', label: '3 mo' }, { value: '6', label: '6 mo' }, { value: 'year', label: 'Year' }, { value: 'all', label: 'All' }];
const INVEST_COLORS = ['#1F6B3A', '#3C9152', '#8DB255', '#B5652B', '#B8327A', '#1A4FC4'];

// ₹13,020 → ₹13k, so six months fit side by side on a phone
const short = (paise) => (paise >= 100000 ? `₹${Math.round(paise / 10000) / 10}k` : rupees(paise));

const monthLabel = (month) => `${MONTH_NAMES[Number(month.slice(5)) - 1]} ${month.slice(0, 4)}`;

export default function Charts({ app }) {
  const { data, names, today } = app;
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

  // at most six streams: the biggest five and the rest together
  const parts = spent.byCategory.length > 6
    ? [...spent.byCategory.slice(0, 5).map(([id, v]) => [names.category(id), v]), ['Others', spent.byCategory.slice(5).reduce((s, [, v]) => s + v, 0)]]
    : spent.byCategory.map(([id, v]) => [names.category(id), v]);
  let y = 78;
  const streams = parts.map(([name, paise], i) => {
    const w = Math.max(3, (paise / spent.total) * 120), at = y + w / 2, to = 23 + i * 46;
    y += w;
    const d = `M-12 ${at.toFixed(1)}C90 ${at.toFixed(1)} 80 ${to} 164 ${to}`;
    return { name, paise, top: i * 46, d, w: Math.min(w, 38) + 0.8, bank: Math.min(w, 38) + 9 };
  });

  const biggestAccount = spent.byAccount[0]?.[1] || 1;
  const investments = investmentTrend(data.transactions, today, 6);
  // the orchard opens on the newest month that has something in it
  const [plot, setPlot] = useState(null);
  const grown = investments.reduce((found, m, i) => (m.total ? i : found), investments.length - 1);
  const open = investments[plot ?? grown];
  const invested = investments.reduce((sum, m) => sum + m.total, 0);
  const categories = data.categories.filter((c) => c.type === 'Investment');
  const color = (id) => INVEST_COLORS[categories.findIndex((c) => c.id === id) % INVEST_COLORS.length];
  const biggestInvest = Math.max(1, ...investments.map((m) => m.total));

  const stepper = (label, back, forward) => (
    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 12, padding: '0 16px' }}>
      <button type="button" className="pill" aria-label="Earlier" onClick={back}>‹</button>
      <strong style={{ fontSize: 22, fontWeight: 800, minWidth: 130, textAlign: 'center' }}>{label}</strong>
      <button type="button" className="pill" aria-label="Later" onClick={forward}>›</button>
    </div>
  );

  return (
    <>
      <WaveHeader title="Charts" note="Where the water goes" />
      <div className="scroll stack" style={{ padding: '102px 0 20px', gap: 18 }}>
        <div className="columns">
        <div className="col">
        <div style={{ padding: '0 16px' }}>
          <RiverSegment items={RANGES} value={kind} onChange={setKind} label="Time to show" />
        </div>
        {kind === 'month' && stepper(monthLabel(month), () => setMonth(addMonths(month, -1)), () => setMonth(addMonths(month, 1)))}
        {kind === 'year' && stepper(year, () => setYear(String(Number(year) - 1)), () => setYear(String(Number(year) + 1)))}

        <section className="card" style={{ flex: 'none', margin: '0 16px', padding: '14px 0', overflow: 'hidden' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', padding: '0 16px' }}>
            <h2 className="h2">Spending by<br />category</h2>
            <Counter value={Math.round(spent.total / 100)} locale="en-IN" prefix="₹" fontSize={36} fontWeight={800} textColor="#17205C" motionBlur={false} />
          </div>
          {!streams.length && (
            <div style={{ textAlign: 'center', padding: '12px 16px 0', fontWeight: 700 }}>
              {/* an empty river bed, with the boat resting on it */}
              <svg width="220" height="70" viewBox="0 0 220 70" fill="none" strokeLinecap="round" aria-hidden="true">
                <path d="M8 50C60 30 120 68 212 44" stroke="#F3B944" strokeWidth="26" />
                <path d="M30 46l14 4M92 50l18 2M150 52l12-3" stroke="#C98A1B" strokeWidth="3" />
                <path d="M100 38h34l-6 10h-22z" fill="#FFF8E3" stroke="#17205C" strokeWidth="2.5" strokeLinejoin="round" />
                <path d="M117 38V14l15 20h-15" fill="#D8402B" stroke="#17205C" strokeWidth="2" strokeLinejoin="round" />
              </svg>
              <div>Dry river bed. Nothing spent in this time.</div>
            </div>
          )}
          {streams.length > 0 && (
            <div style={{ position: 'relative', height: Math.max(streams.length * 46, 210), marginTop: 10 }}>
              <svg width="390" height="276" viewBox="0 0 390 276" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
                {streams.map((s) => <path key={`bank-${s.name}`} d={s.d} stroke="#F3B944" strokeLinecap="round" strokeWidth={s.bank} />)}
                {streams.map((s, i) => (
                  <g key={s.name}>
                    <path d={s.d} stroke={i % 2 ? '#2F68DD' : '#1A4FC4'} strokeLinecap="round" strokeWidth={s.w} />
                    <path d={s.d} stroke="#9CC3FF" strokeWidth="2.5" strokeDasharray="16 44" strokeLinecap="round" style={{ animation: `flow ${1.8 + i * 0.25}s linear infinite` }} />
                  </g>
                ))}
              </svg>
              {streams.map((s) => (
                <div key={s.name} style={{ position: 'absolute', left: 184, right: 14, top: s.top, height: 46, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                  <span style={{ fontSize: 14, fontWeight: 700, lineHeight: 1.1 }}>{s.name}</span>
                  <span style={{ fontSize: 17, fontWeight: 800 }}>{rupees(s.paise)}</span>
                </div>
              ))}
            </div>
          )}
        </section>

        </div>
        <div className="col">
        <section>
          <RiverTrend data={trend.map((m) => ({ value: Math.round(m.expense / 100), label: MONTH_NAMES[Number(m.month.slice(5)) - 1] }))}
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
                {/* a channel of water: as long as the share of the biggest account */}
                <div aria-hidden="true" style={{ height: 18, borderRadius: 9, background: '#F3B944', padding: 3, boxSizing: 'border-box', marginTop: 4 }}>
                  <svg width="100%" height="12" style={{ display: 'block', width: `${Math.max(6, (paise / biggestAccount) * 100)}%`, borderRadius: 6, background: '#1A4FC4' }}>
                    <line x1="0" y1="6" x2="100%" y2="6" stroke="#9CC3FF" strokeWidth="2.5" strokeDasharray="16 44" strokeLinecap="round" style={{ animation: `flow ${1.8 + i * 0.25}s linear infinite` }} />
                  </svg>
                </div>
              </div>
            ))}
          </section>
        )}

        </div>
        <div className="col" style={{ width: 'auto', flex: '1 1 100%', maxWidth: 804 }}>
        <section className="card" style={{ margin: '0 16px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', gap: 10 }}>
            <div>
              <h2 className="h2">Your orchard</h2>
              <div className="sub">Invested, last 6 months</div>
            </div>
            <strong style={{ fontSize: 26 }}>{rupees(invested)}</strong>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(6, minmax(0, 1fr))', gap: 4, marginTop: 10 }}>
            {investments.map((m, i) => (
              <button key={m.month} type="button" aria-pressed={m === open} onClick={() => setPlot(i)}
                style={{ border: `2px solid ${m === open ? '#17205C' : 'transparent'}`, borderRadius: 12, background: m === open ? '#FFF8E3' : 'transparent', color: '#17205C', font: 'inherit', padding: '2px 0 6px', cursor: 'pointer' }}>
                <svg width="100%" height="70" viewBox="0 0 48 70" aria-hidden="true" style={{ display: 'block', overflow: 'visible' }}>
                  <ellipse cx="24" cy="63" rx="22" ry="5" fill="#C98A1B" />
                  {m.total
                    ? <Tree x={24} y={62} scale={0.5 + Math.sqrt(m.total / biggestInvest) * 0.75} delay={i * 0.3} />
                    : <path d="M24 62v-9m0 2q-8 0-9-7q8-1 9 7q1-8 9-7q-1 7-9 7" stroke="#1F6B3A" strokeWidth="2" fill="#3C9152" />}
                </svg>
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
      </div>
    </>
  );
}
