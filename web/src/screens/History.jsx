import { useRef, useEffect, useState } from 'react';
import { MONTH_NAMES, addMonths, dateString, filterHistory, historyTotals, monthOf, rupees } from '../data/calc.js';
import { INWARD, TYPES } from '../data/constants.js';
import { Boat, Fish, WaveHeader } from '../ui/parts.jsx';
import { RiverRow } from '../ui/river.jsx';

const PAGE = 100;

// the river bends one way, then the other, so the rows join up
function riverPath(h, bend) {
  const a = 42 + bend, b = 42 - bend;
  return `M${a} -1V0C${a} ${h / 2} ${b} ${h / 2} ${b} ${h}V${h + 1}`;
}
const bank = (path) => path.replace(' -1V0', ' 0').replace(/V\d+$/, '');

function dayName(date, today) {
  if (date === today) return 'Today';
  const d = new Date(`${today}T00:00`);
  d.setDate(d.getDate() - 1);
  if (date === dateString(d)) return 'Yesterday';
  return new Date(`${date}T00:00`).toLocaleDateString('en-IN', { weekday: 'long', day: 'numeric', month: 'short' });
}

// The filters are kept while you go to edit an entry and come back.
let saved = null;

// the river opens into a lake with a shore all round, drawn to the width it has;
// its mouth is as wide as the river itself (35) and opens out gradually
function RiverLake({ mouth }) {
  const box = useRef(null);
  const [width, setWidth] = useState(390);
  useEffect(() => {
    const watch = new ResizeObserver(([entry]) => setWidth(Math.max(260, Math.round(entry.contentRect.width))));
    watch.observe(box.current);
    return () => watch.disconnect();
  }, []);
  const w = width - 5;
  const left = mouth - 17.5, right = mouth + 17.5;
  // from the river's right bank, along the far shore, round the end, back along the near shore
  const shore = `M${right} 0C${right} 26 ${mouth + 34} 40 ${mouth + 68} 40C${w * 0.46} 48 ${w * 0.57} 28 ${w * 0.72} 38S${w - 50} 34 ${w - 22} 56`
    + `C${w + 2} 78 ${w - 8} 118 ${w - 46} 136C${w * 0.74} 164 ${w * 0.62} 134 ${w * 0.47} 152S${w * 0.2} 168 52 148`
    + `C16 132 3 108 5 84C7 56 ${left} 42 ${left} 0`;
  return (
    <div ref={box} style={{ position: 'relative', height: 176, marginTop: -1 }}>
      <svg width={width} height="176" fill="none" strokeLinecap="round" aria-hidden="true" style={{ display: 'block', overflow: 'visible' }}>
        <path d={shore} fill="#1A4FC4" stroke="#FFE7A6" strokeWidth="9" strokeLinecap="butt" paintOrder="stroke" />
        {/* the current carries on from the river into the lake */}
        <path d={`M${mouth} 0C${mouth} 40 ${mouth + 18} 66 ${mouth + 74} 66`} stroke="#9CC3FF" strokeWidth="3" strokeDasharray="14 20" style={{ animation: 'flow34 1.3s linear infinite' }} />
        {[[140, 0.76, 66, 1.9], [104, 0.88, 96, 2.6], [76, 0.66, 124, 2.2]].map(([from, to, y, seconds]) => (
          <line key={y} x1={from} y1={y} x2={w * to} y2={y} stroke="#9CC3FF" strokeWidth="3" strokeDasharray="16 44" style={{ animation: `flow ${seconds}s linear infinite` }} />
        ))}
        {[0, 1.5].map((delay) => (
          <ellipse key={delay} cx="58" cy="96" rx="34" ry="12" stroke="#9CC3FF" strokeWidth="2" style={{ transformBox: 'fill-box', transformOrigin: 'center', opacity: 0, animation: `ripple 3s ${delay}s ease-out infinite` }} />
        ))}
      </svg>
      <Boat style={{ position: 'absolute', left: w - 80, top: 74 }} />
      <Fish style={{ left: '40%', top: 102 }} />
    </div>
  );
}

export default function History({ app }) {
  const { data, names, today, go, say, store } = app;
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

  let bend = 10, lastDay = '', riverEnd = 42;
  const flip = () => { const b = bend; bend = -bend; return b; };

  return (
    <>
      <WaveHeader title="History" note={`${totals.count} ${totals.count === 1 ? 'entry' : 'entries'}`} />
      <div className="scroll" style={{ paddingTop: 98 }}>
        <div className="columns">
        <div className="col side">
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
        <div className="col list">
        {list.slice(0, limit).map((t, i) => {
          const newDay = t.date !== lastDay;
          lastDay = t.date;
          const head = newDay ? riverPath(44, flip()) : null;
          const turn = flip();
          const path = riverPath(68, turn);
          riverEnd = 42 - turn;
          const inward = INWARD.includes(t.type);
          const width = Math.max(4, Math.min(20, 5 + 4.4 * Math.log10(Math.max(1, t.amountPaise / 10000))));
          const delay = `${Math.min(i * 0.05, 0.6)}s`;
          const label = t.type === 'Transfer' ? `To ${names.short(t.toAccountId) || 'another account'}` : names.category(t.categoryId) || t.type;
          return (
            <div key={t.id}>
              {head && (
                <div style={{ position: 'relative', height: 44, animation: `slide .45s ${delay} ease both` }}>
                  <svg width="390" height="44" viewBox="0 0 390 44" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
                    <path d={bank(head)} stroke="#FFE7A6" strokeWidth="44" strokeLinecap={i ? 'butt' : 'round'} />
                    <path d={head} stroke="#1A4FC4" strokeWidth="35" strokeLinecap={i ? 'butt' : 'round'} />
                    <path d="M6 13Q42 2 78 13V34Q42 23 6 34Z" fill="#B5652B" />
                    <path d="M17 12V29M27 9V27M37 8V25M47 8V25M57 9V27M67 12V29" stroke="#7A3E16" strokeWidth="2.5" />
                    <path d="M6 11Q42 0 78 11M6 35Q42 24 78 35" stroke="#7A3E16" strokeWidth="4" strokeLinecap="round" />
                  </svg>
                  <h2 style={{ position: 'absolute', left: 92, top: 12, margin: 0, fontSize: 20, fontWeight: 800, lineHeight: 1.1 }}>{dayName(t.date, today)}</h2>
                </div>
              )}
              <div style={{ position: 'relative', height: 68, animation: `slide .45s ${delay} ease both` }}>
                <svg width="390" height="68" viewBox="0 0 390 68" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
                  <path d={bank(path)} stroke="#FFE7A6" strokeWidth="44" />
                  <path d="M42 26C66 26 70 40 104 38" stroke="#FFE7A6" strokeWidth={width + 8} strokeLinecap="round" />
                  <path d={path} stroke="#1A4FC4" strokeWidth="35" />
                  <path d="M42 26C66 26 70 40 104 38" stroke="#1A4FC4" strokeWidth={width} strokeLinecap="round" />
                  <path d={path} stroke="#9CC3FF" strokeWidth="3" strokeDasharray="14 20" strokeLinecap="round" style={{ animation: 'flow34 1.3s linear infinite' }} />
                  <path d="M50 27C68 28 72 40 104 38" stroke="#9CC3FF" strokeWidth="2.5" strokeDasharray="10 24" strokeLinecap="round" style={{ animation: `flow34 1.1s linear infinite ${inward ? 'reverse' : 'normal'}` }} />
                </svg>
                <div style={{ position: 'absolute', left: 110, right: 8, top: 9 }}>
                  <RiverRow rowId={t.id} name={t.description} open={open === t.id} onOpenChange={(on) => setOpen((now) => (on ? t.id : now === t.id ? null : now))} onEdit={() => go('add', t.id)} onDelete={() => remove(t)}>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 18, fontWeight: 700, lineHeight: 1.2, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.description}</div>
                      <div className="sub" style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.toCheck ? 'To check · ' : ''}{label} · {names.short(t.accountId)}</div>
                    </div>
                    <div style={{ fontSize: 22, fontWeight: 800, letterSpacing: -0.5, color: inward ? '#0A5231' : '#17205C' }}>{inward ? '+' : t.type === 'Transfer' ? '' : '−'}{rupees(t.amountPaise)}</div>
                  </RiverRow>
                </div>
              </div>
            </div>
          );
        })}

        {list.length > limit && (
          <div style={{ padding: 16 }}><button type="button" className="button" style={{ width: '100%' }} onClick={() => setLimit(limit + PAGE)}>Show more</button></div>
        )}
        {!list.length && (
          <div style={{ margin: '4px 18px', fontSize: 18, fontWeight: 700 }}>
            <p>Nothing here. Try another month, account or type.</p>
            {filter.month === today.slice(5, 7) && (
              <button type="button" className="button" onClick={() => setFilter({ year: lastMonth.slice(0, 4), month: lastMonth.slice(5) })}>See last month</button>
            )}
          </div>
        )}
        {list.length > 0 && (
          <>
            {list.length <= limit && <RiverLake mouth={riverEnd} />}
          </>
        )}
        </div>
        </div>
      </div>
    </>
  );
}
