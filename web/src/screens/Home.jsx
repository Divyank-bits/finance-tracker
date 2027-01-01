import { useEffect } from 'react';
import { MONTH_NAMES, homeSummary, rupees } from '../data/calc.js';
import { INWARD } from '../data/constants.js';
import { useTheme } from '../themes/index.js';

const LONG_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// the month in which this device last heard that the budget is used up
const TOLD = 'over-budget-told';
function firstTime(month) {
  try {
    if (localStorage.getItem(TOLD) === month) return false;
    localStorage.setItem(TOLD, month);
    return true;
  } catch {
    return false;
  }
}

/** Works out the sums; the theme draws them. */
export default function Home({ app }) {
  const { data, names, today, say } = app;
  const { scenes, picture } = useTheme();
  const home = homeSummary(data, today);

  // four places on the drawing: the biggest accounts, the rest together
  const accounts = home.byAccount.length > 4
    ? [...home.byAccount.slice(0, 3).map(([id, v]) => [names.short(id), v]), ['Other accounts', home.byAccount.slice(3).reduce((s, [, v]) => s + v, 0)]]
    : home.byAccount.map(([id, v]) => [names.short(id), v]);
  const biggest = home.topCategories[0]?.[1] || 1;
  const recent = [...data.transactions].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6);

  // said once a month, by themes that have a picture for it
  const over = home.remaining < 0 && Boolean(picture('over-budget'));
  useEffect(() => {
    if (over && firstTime(home.month)) say('You are over budget', `${rupees(-home.remaining)} over, ${home.daysToGo ? `${home.daysToGo} days to go` : 'last day of the month'}`, undefined, { picture: 'over-budget', wait: true });
  }, [over]);

  const tiles = (
    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8, gridColumn: '1 / -1' }}>
      {[['Cashback saved', home.cashback], ['Invested', home.invested], ['Money lent', home.lent]].map(([label, paise]) => (
        <div key={label} className="card" style={{ padding: '10px 8px', textAlign: 'center' }}>
          <div style={{ fontSize: 22, fontWeight: 800 }}>{rupees(paise)}</div>
          <div className="sub">{label}</div>
        </div>
      ))}
    </div>
  );
  const categories = (
    <section className="card">
      <h2 className="h2">Top categories</h2>
      {home.topCategories.map(([id, paise]) => (
        <div key={id} style={{ marginTop: 10 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 17, fontWeight: 700 }}>
            <span>{names.icon(id)} {names.category(id)}</span><span>{rupees(paise)}</span>
          </div>
          <div style={{ height: 10, borderRadius: 5, background: 'var(--track)', marginTop: 3 }}>
            <div style={{ height: 10, borderRadius: 5, background: 'var(--chart)', width: `${Math.max(4, (paise / biggest) * 100)}%`, transformOrigin: 'left', animation: 'rise .5s ease both' }} />
          </div>
        </div>
      ))}
      {!home.topCategories.length && <p style={{ fontWeight: 700 }}>No spending in {MONTH_NAMES[Number(home.month.slice(5)) - 1]} yet.</p>}
    </section>
  );
  const latest = (
    <section className="card">
      <h2 className="h2">Latest entries</h2>
      {recent.map((t) => (
        <div key={t.id} className="latest-row" style={{ display: 'flex', justifyContent: 'space-between', gap: 10, marginTop: 10, fontSize: 17, fontWeight: 700 }}>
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
  );

  return (
    <scenes.Home home={home} month={LONG_MONTHS[Number(home.month.slice(5)) - 1]} accounts={accounts} tiles={tiles} categories={categories} latest={latest}
      spent={app.spent} onSpentShown={() => app.setSpent(null)} />
  );
}
