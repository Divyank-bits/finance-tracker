// The works street at night. Ten gas lamps and the gauge are the budget; each lamp is a tenth of it.
import { useContext, useEffect, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import { Stage } from '../../../ui/parts.jsx';
import { Amount } from '../../../ui/widgets.jsx';
import { Art, Board, Gauge } from './art.jsx';

const VIEWS = { phone: [390, 746], wide: [1080, 800] };
const lamps = (left) => Math.min(10, Math.ceil(left * 10 - 0.001));

// the lamps are lit once each time the app is opened
let opened = false;

function Street({ size, style, lit, before, over, still }) {
  const [lighting, setLighting] = useState(() => !opened && !still && !over && lit > 0);
  const [ready, setReady] = useState(false);
  useEffect(() => { opened = true; }, []);
  if (over) return <div className="street" style={style}><Art name={`${size}-over`} /><i className="furnace" /></div>;
  return (
    <div className="street" style={style}>
      {lighting && <Art name={`${size}-0`} />}
      <Art key={lit} name={`${size}-${lit}`} className={lighting ? (ready ? 'lighting' : 'unlit') : ''} onLoad={() => setReady(true)} onAnimationEnd={() => setLighting(false)} />
      {before > lit && <Art name={`${size}-${before}`} className="going-out" />}
    </div>
  );
}

const Tag = ({ name, paise, kind = '' }) => {
  const sum = rupees(paise);
  return <div className={`tag ${kind}${sum.length > 8 ? ' long' : ''}`}><span>{name}</span><b>{sum}</b></div>;
};

export default function Home({ home, month, accounts, tiles, categories, latest, spent, onSpentShown }) {
  const { wide, mainWidth, height } = useContext(Stage);
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  const over = home.remaining < 0, left = Math.max(0, Math.min(1, home.remaining / home.budget || 0));
  const trip = still || !spent ? null : spent;
  const before = trip && !trip.into ? Math.min(1, left + trip.paise / home.budget) : left;
  // the needle starts where it was, then moves
  const [shown, setShown] = useState(() => (still ? left : trip ? before : opened ? left : 0));
  useEffect(() => { setShown(left); }, [left]);

  const W = wide ? mainWidth : 390, MORE = 28, size = wide ? 'wide' : 'phone', [w, h] = VIEWS[size];
  const H = wide ? Math.max(600, Math.min(height - MORE, W * 0.86)) : Math.max(600, Math.min(790, height - 72 - MORE));
  const scale = Math.max(W / w, H / h);
  const street = { width: w * scale, height: h * scale, left: (W - w * scale) / 2, top: wide ? (H - h * scale) * 0.62 : 0 };
  const showLatest = wide && W >= 940;
  const sum = rupees(Math.round(Math.abs(home.remaining) / 100) * 100);
  const room = wide ? 392 : 306;
  const amount = Math.min(wide ? 74 : 60, Math.floor(room / ((sum.length + (over ? 0.8 : 0)) * 0.655)));
  const money = <><Tag name="Money in" paise={home.income} kind="good" /><Tag name={home.savings < 0 ? 'Short by' : 'Saved'} paise={Math.abs(home.savings)} kind={home.savings < 0 ? 'bad' : ''} /></>;

  return (
    <div className="scroll home-room">
      <div className={`street-home${over ? ' over' : ''}`} style={{ height: H }}>
        <Street size={size} style={street} lit={lamps(left)} before={lamps(before)} over={over} still={still} />
        <Board hung className="left-board">
          <div className="left-head"><h1>{over ? 'Over budget' : 'Left to spend'}</h1>{!over && <strong className={home.status === 'On track' ? 'fine' : 'low'}>{home.status}</strong>}</div>
          <div className="left-amount"><Amount paise={home.remaining} size={amount} color={over ? '#FF9A80' : '#F7EFDB'} /></div>
          <p><span>Spent {rupees(home.spent)} of {rupees(home.budget)}</span><span>{home.daysToGo ? `${home.daysToGo} days to go` : 'Last day'}</span></p>
        </Board>
        <div className="gauge-place" role="img" aria-label={`${Math.round(left * 100)}% of the budget left`}>
          <Gauge size={wide ? 186 : 154} share={shown}><b>{Math.round(left * 100)}%<small>left</small></b></Gauge>
        </div>
        {showLatest && <Board hung className="latest-board">{latest}</Board>}
        <div className="tags">
          {accounts.map(([name, paise]) => <Tag key={name} name={name} paise={paise} />)}
          {!accounts.length && <div className="tag quiet"><span>No spending in {month} yet</span></div>}
          {wide && money}
        </div>
        {trip && (
          <div className={`trip${trip.into ? ' into' : ''}`} aria-hidden="true" onAnimationEnd={(e) => { if (e.animationName === 'smoke-brass-trip') onSpentShown(); }}>
            {trip.into ? '+' : '−'}{rupees(trip.paise)}
          </div>
        )}
      </div>
      <div className="more-below">More below</div>
      <div className="inside home-more">
        {!wide && <div className="money-row">{money}</div>}
        {tiles}
        {categories}
        {(!wide || !showLatest) && latest}
      </div>
    </div>
  );
}
