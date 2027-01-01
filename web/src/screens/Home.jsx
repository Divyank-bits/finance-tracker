import { useRef, useState } from 'react';
import { MONTH_NAMES, homeSummary, rupees } from '../data/calc.js';
import { INWARD } from '../data/constants.js';
import { Drizzle, HomeBanks, HomeBoat, HomeLife, SpendBoat } from '../ui/scenery.jsx';
import RiverWater from '../ui/RiverWater.jsx';
import { HOME_FOAM, HOME_RIVERS } from '../ui/waterways.js';
import { Counter } from '../ui/river.jsx';
import { Fish } from '../ui/parts.jsx';
import ShinyText from '../reactbits/ShinyText.jsx';

const TRIBUTARY_TOPS = [196, 312, 420, 522];
const LONG_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

const Amount = ({ paise, size, color = '#17205C' }) => (
  <Counter value={Math.round(Math.abs(paise) / 100)} locale="en-IN" prefix={paise < 0 ? '−₹' : '₹'} fontSize={size} fontWeight={800} textColor={color} motionBlur={false} />
);

export default function Home({ app }) {
  const { data, names, today } = app;
  const home = homeSummary(data, today);
  const scroller = useRef(null);
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);

  // four streams on the drawing: the biggest accounts, the rest together
  const streams = home.byAccount.length > 4
    ? [...home.byAccount.slice(0, 3).map(([id, v]) => [names.short(id), v]), ['Other accounts', home.byAccount.slice(3).reduce((s, [, v]) => s + v, 0)]]
    : home.byAccount.map(([id, v]) => [names.short(id), v]);
  // the more of this month's money is left, the higher the lake; it never drops below its label
  const lake = 666 - 72 * (home.income > 0 ? Math.max(0, Math.min(1, home.savings / home.income)) : 0);
  const biggest = home.topCategories[0]?.[1] || 1;
  const month = LONG_MONTHS[Number(home.month.slice(5)) - 1];

  // On a tablet or computer the drawing fills the height and the lake runs the whole width;
  // the details sit beside the river if there is room, otherwise below it.
  const { wide, mainWidth, height } = app.size;
  const tall = wide ? Math.min(height / 772, 1.35) : 1;
  const beside = wide && mainWidth - 390 * tall >= 340;
  const zoom = !wide || beside ? tall : Math.min(1.15, mainWidth / 600);
  const sceneWidth = wide ? Math.ceil(mainWidth / zoom) : 390;
  const sceneHeight = beside ? Math.max(772, Math.ceil(height / zoom)) : 772;
  const recent = wide ? [...data.transactions].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6) : [];

  const scene = (
      <div className="scene" style={{ position: 'relative', width: sceneWidth, height: sceneHeight, zoom, overflow: 'hidden' }}>
        <HomeBanks />
        <RiverWater width={sceneWidth} height={sceneHeight} rivers={HOME_RIVERS} foam={HOME_FOAM} foamTop={62} foamBottom={702} lake={lake} />
        <HomeLife />
        <HomeBoat />
        <Fish style={{ left: wide ? sceneWidth * 0.66 : 268, top: lake + 44 }} />
        {/* spent past the budget: a drizzle on the river */}
        {home.remaining < 0 && !still && <Drizzle width={sceneWidth} height={sceneHeight} lake={lake} />}
        {app.spent && !still && <SpendBoat into={app.spent.into} label={`${app.spent.into ? '+' : ''}${rupees(app.spent.paise)}`} onDone={() => app.setSpent(null)} />}

        <div style={{ position: 'absolute', left: 18, top: 20 }}>
          <h1 style={{ margin: 0, fontSize: 17, fontWeight: 700 }}>{month}, spent so far</h1>
          <div style={{ margin: '4px 0 8px', letterSpacing: -2 }}><Amount paise={home.spent} size={68} /></div>
          <div style={{ fontSize: 17, fontWeight: 700 }}>{home.remaining >= 0 ? `${rupees(home.remaining)} left of ${rupees(home.budget)}` : `${rupees(-home.remaining)} over ${rupees(home.budget)}`}</div>
          <div style={{ fontSize: 15, fontWeight: 600 }}>{home.daysToGo ? `${home.daysToGo} days to go` : 'Last day of the month'} · {home.percent}% used</div>
          <div style={{ fontSize: 15, fontWeight: 800 }}>{home.status}</div>
        </div>
        <div style={{ position: 'absolute', left: 275, top: 14, width: 86, textAlign: 'center', color: '#fff' }}>
          <div style={{ fontSize: 14, fontWeight: 700 }}>Money in</div>
          <div style={{ fontSize: 20, fontWeight: 800, lineHeight: 1.1 }}>{rupees(home.income)}</div>
        </div>
        {streams.map(([name, paise], i) => (
          <div key={name} style={{ position: 'absolute', left: 18, top: TRIBUTARY_TOPS[i] }}>
            <div style={{ fontSize: 15, fontWeight: 700, lineHeight: 1.2 }}>{name}</div>
            <div style={{ letterSpacing: -0.5 }}><Amount paise={paise} size={33} /></div>
          </div>
        ))}
        <div style={{ position: 'absolute', left: 18, top: 688, color: '#fff' }}>
          <div style={{ fontSize: 16, fontWeight: 700 }}>{home.savings >= 0 ? 'Still in your lake (savings)' : 'Spent more than came in'}</div>
          <div style={{ letterSpacing: -1, fontSize: 46, fontWeight: 800, lineHeight: 1.15 }}><ShinyText text={rupees(Math.abs(home.savings))} color="#ffffff" shineColor="#FFC933" speed={1.8} delay={2.5} shineWidth={30} /></div>
        </div>
        {!wide && <button type="button" className="pill" onClick={() => scroller.current.scrollTo({ top: 772, behavior: 'smooth' })} style={{ position: 'absolute', right: 14, top: 718, background: '#FFF8E3' }}>More ↓</button>}
      </div>
  );

  const details = (
    <>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8, gridColumn: '1 / -1' }}>
          {[['Cashback saved', home.cashback], ['Invested', home.invested], ['Money lent', home.lent]].map(([label, paise]) => (
            <div key={label} className="card" style={{ padding: '10px 8px', textAlign: 'center' }}>
              <div style={{ fontSize: 22, fontWeight: 800 }}>{rupees(paise)}</div>
              <div className="sub">{label}</div>
            </div>
          ))}
        </div>
        <section className="card">
          <h2 className="h2">Top categories</h2>
          {home.topCategories.map(([id, paise]) => (
            <div key={id} style={{ marginTop: 10 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 17, fontWeight: 700 }}>
                <span>{names.icon(id)} {names.category(id)}</span><span>{rupees(paise)}</span>
              </div>
              <div style={{ height: 10, borderRadius: 5, background: '#FFF8E3', marginTop: 3 }}>
                <div style={{ height: 10, borderRadius: 5, background: '#1A4FC4', width: `${Math.max(4, (paise / biggest) * 100)}%`, transformOrigin: 'left', animation: 'rise .5s ease both' }} />
              </div>
            </div>
          ))}
          {!home.topCategories.length && <p style={{ fontWeight: 700 }}>No spending in {MONTH_NAMES[Number(home.month.slice(5)) - 1]} yet.</p>}
        </section>
        {wide && (
          <section className="card">
            <h2 className="h2">Latest entries</h2>
            {recent.map((t) => (
              <div key={t.id} style={{ display: 'flex', justifyContent: 'space-between', gap: 10, marginTop: 10, fontSize: 17, fontWeight: 700 }}>
                <span style={{ minWidth: 0 }}>
                  <span style={{ display: 'block', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.description}</span>
                  <span className="sub">{Number(t.date.slice(8))} {MONTH_NAMES[Number(t.date.slice(5, 7)) - 1]} · {names.short(t.accountId)}</span>
                </span>
                <span className={INWARD.includes(t.type) ? 'money-in' : ''} style={{ whiteSpace: 'nowrap' }}>{INWARD.includes(t.type) ? '+' : t.type === 'Transfer' ? '' : '−'}{rupees(t.amountPaise)}</span>
              </div>
            ))}
            {!recent.length && <p style={{ fontWeight: 700 }}>Nothing added yet.</p>}
            <button type="button" className="button quiet" style={{ marginTop: 12 }} onClick={() => app.go('history')}>All entries</button>
          </section>
        )}
    </>
  );

  if (beside) {
    // the panel stays above the lake's highest level
    return (
      <div className="scroll">
        {scene}
        <div className="home-panel" style={{ position: 'absolute', left: 390 * zoom + 24, right: 24, top: 24, maxHeight: 560 * zoom - 24 }}>{details}</div>
      </div>
    );
  }
  return (
    <div className="scroll" ref={scroller}>
      {scene}
      {wide
        ? <div className="home-panel" style={{ padding: 20 }}>{details}</div>
        : <div style={{ background: '#1A4FC4', padding: '16px 16px 22px', display: 'flex', flexDirection: 'column', gap: 12 }}>{details}</div>}
    </div>
  );
}
