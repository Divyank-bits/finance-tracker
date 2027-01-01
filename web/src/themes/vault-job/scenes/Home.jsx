// The open vault. Ten piles of gold are the budget; each pile is a tenth of it.
import { useContext, useEffect, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import { Stage } from '../../../ui/parts.jsx';
import { Amount } from '../../../ui/widgets.jsx';
import { Art } from './art.jsx';

// Where things stand in the two pictures, in the pictures' own pixels (each is saved twice as large).
const VIEWS = {
  phone: {
    width: 390, height: 746, floor: 596, lamp: [189.3, 152],
    door: [25.8, 255.4, 329, 329.6],
    shelves: [
      { x: [86.1, 157.6, 229.3, 301.3], y: [508, 492.2, 478.1, 458] },
      { x: [51.1, 122.1, 193.4, 265, 336.9], y: [440, 424.8, 410.7, 392] },
      { x: [87, 157.9, 229, 300.5], y: [373, 357.8, 343.9, 325] },
    ],
  },
  wide: {
    width: 1080, height: 800, floor: 626, lamp: [595.8, 52.5],
    door: [386.5, 190.5, 424.2, 423.3],
    shelves: [
      { x: [462.5, 552.3, 643.2, 735.2], y: [513, 493.1, 475.2, 450] },
      { x: [417.8, 507.2, 597.7, 689.3, 782], y: [428, 407.8, 389.9, 367] },
      { x: [462.3, 552.3, 643.5, 735.8], y: [342, 322.2, 304.3, 281] },
    ],
  },
};
const PILES = [0, 1, 2].flatMap((s) => Array.from({ length: s === 1 ? 4 : 3 }, (_, i) => [s, i]));

/** The part of the full vault to show: `gold` is 0 to 10 piles. A pile goes down one row of bars at a time. */
function goldPath(view, gold, scale) {
  return PILES.map(([s, i], n) => {
    const { x, y } = view.shelves[s], rows = Math.ceil(Math.max(0, Math.min(1, gold - n)) * 3 - 0.01);
    return rows ? `M${x[i] * scale} ${y[0] * scale}H${x[i + 1] * scale}V${y[rows] * scale}H${x[i] * scale}Z` : '';
  }).join('') || 'M0 0';
}

// the door opens once each time the app is opened
let opened = false;

function Vault({ size, scale, gold, before, over, still }) {
  const view = VIEWS[size], full = { width: view.width * scale, height: view.height * scale };
  const [opening, setOpening] = useState(() => !opened && !still);
  useEffect(() => { opened = true; }, []);
  const [x, y, w, h] = view.door;
  return (
    <div className={`vault-view${opening ? ' opening' : ''}`} style={full}>
      <Art name={`${size}-empty`} className={over ? 'dark' : ''} />
      {over ? <Art name={`${size}-alarm`} className="alarm" /> : (
        <>
          <Art name={`${size}-full`} style={{ clipPath: `path("${goldPath(view, gold, scale)}")` }} />
          {before > gold && <Art name={`${size}-full`} className="going" style={{ clipPath: `path("${goldPath(view, before, scale)}")` }} />}
          {gold > 0 && <Art name={`${size}-full`} style={{ clipPath: `inset(${view.floor * scale}px 0 0)`, opacity: gold / 10 }} />}
        </>
      )}
      {opening && (
        <>
          {size === 'wide' && <Art name="wide-shut" className="shut-side" />}
          <i className="shade" />
          <div className="round-door" style={{ left: x * scale, top: y * scale, width: w * scale, height: h * scale }} onAnimationEnd={(e) => { if (e.animationName === 'vault-job-door') setOpening(false); }}>
            <Art name={`${size}-door`} />
          </div>
        </>
      )}
    </div>
  );
}

const Gauge = ({ left }) => (
  <div className="gold-left" role="img" aria-label={`${Math.round(left * 100)}% of the budget left`}>
    <span>Gold left</span>
    <i>{Array.from({ length: 10 }, (_, i) => <u key={i} style={{ '--part': `${Math.max(0, Math.min(1, left * 10 - i)) * 100}%` }} />)}</i>
    <b>{Math.round(left * 100)}%</b>
  </div>
);

const Safe = ({ name, paise, kind = '' }) => {
  const sum = rupees(paise);
  return <div className={`safe ${kind}${sum.length > 9 ? ' long' : ''}`}><span>{name}</span><b>{sum}</b></div>;
};

export default function Home({ home, month, accounts, tiles, categories, latest, spent, onSpentShown }) {
  const { wide, mainWidth, height } = useContext(Stage);
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  const over = home.remaining < 0, left = Math.max(0, Math.min(1, home.remaining / home.budget || 0));
  const W = wide ? mainWidth : 390, MORE = 28, size = wide ? 'wide' : 'phone', view = VIEWS[size];
  const H = wide ? Math.max(600, Math.min(height - MORE, W * 0.86)) : Math.max(600, Math.min(784, height - 72 - MORE));
  const scale = wide ? Math.max(W / view.width, H / view.height) : 1;
  // on a narrow tablet the middle of the vault stays in sight
  const x = wide ? Math.min(0, Math.max(W - view.width * scale, W * 0.56 - 598 * scale)) : 0;
  const y = wide ? H - view.height * scale : Math.min(40, H - 706);
  const showLatest = wide && W >= 980;
  const trip = still || !spent ? null : spent;
  const before = trip && !trip.into ? Math.min(10, (left + trip.paise / home.budget) * 10) : 0;
  const money = <><Safe name="Money in" paise={home.income} kind="good" /><Safe name={home.savings < 0 ? 'Short by' : 'Saved'} paise={Math.abs(home.savings)} kind={home.savings < 0 ? 'bad' : ''} /></>;

  return (
    <div className="scroll room home-room">
      <div className={`vault-home${over ? ' over' : ''}`} style={{ height: H }}>
        <div className={`vault-place${y > 0 ? ' low' : ''}`} style={{ left: x, top: y }}>
          <Vault size={size} scale={scale} gold={over ? 0 : left * 10} before={before} over={over} still={still} />
        </div>
        <section className="plate left-plate">
          <div className="left-head"><h1>{over ? 'The alarm is on' : 'Left to spend'}</h1><strong className={home.status === 'On track' ? 'fine' : 'low-gold'}>{home.status}</strong></div>
          <div className="left-amount"><Amount paise={home.remaining} size={wide ? 54 : 44} color={over ? '#FF8E84' : '#F8C445'} /></div>
          <Gauge left={left} />
          <p><span>Spent {rupees(home.spent)} of {rupees(home.budget)}</span><span>{home.daysToGo ? `${home.daysToGo} days to go` : 'Last day'}</span></p>
        </section>
        {showLatest && <div className="plate latest-plate">{latest}</div>}
        <div className="safes">
          {accounts.map(([name, paise]) => <Safe key={name} name={name} paise={paise} />)}
          {!accounts.length && <div className="safe quiet"><span>No spending in {month} yet</span></div>}
          {wide && money}
        </div>
        {trip && (
          <div className={`trip${trip.into ? ' into' : ''}`} aria-hidden="true" style={{ left: x + view.lamp[0] * scale, top: y + view.floor * scale * 0.72 }} onAnimationEnd={(e) => { if (e.animationName.startsWith('vault-job-trip')) onSpentShown(); }}>
            {trip.into ? '+' : '−'}{rupees(trip.paise)}
          </div>
        )}
      </div>
      <div className="more-below">More below</div>
      <div className="inside home-more">
        {!wide && <div className="money-row">{money}</div>}
        {tiles}
        {categories}
        {wide && !showLatest && latest}
        {!wide && latest}
      </div>
    </div>
  );
}
