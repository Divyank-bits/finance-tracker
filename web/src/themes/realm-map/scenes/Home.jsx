// The kingdom on the table. Snow comes down the map as the budget is spent; ten candles are the money left.
import { useContext, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import { Stage } from '../../../ui/parts.jsx';
import { Amount } from '../../../ui/widgets.jsx';
import { Art, Candle, CandlePaint, FLAGS, Flag } from './art.jsx';

// Where things stand on the two map pictures, in the pictures' own pixels.
const MAPS = {
  phone: {
    width: 390, height: 556, top: 48, bottom: 538,
    castles: [[287.5, 145.5, 1.05], [113.6, 191.6, 1.02], [287.5, 316.2, 1], [165.4, 388.9, 0.95]],
    flags: [[287.5, 92.3, 1.05], [113.6, 127.2, 1.02], [287.5, 271.8, 1], [165.4, 333.6, 0.95]],
    granary: [298.6, 467.8, 0.95], ship: [61.8, 434.3, 0.72],
    road: 'M298 171C335 190 352 225 343 244S345 285 336 293S310 335 288 337', sail: 'M-40 434C-10 426 30 440 62 434',
  },
  wide: {
    width: 1034, height: 650, top: 56, bottom: 616,
    castles: [[212.4, 346.6, 1.45], [445.2, 218.6, 1.5], [647.6, 434.7, 1.35], [860.1, 267.4, 1.4]],
    flags: [[212.4, 273.7, 1.45], [445.2, 124, 1.5], [647.6, 375.3, 1.35], [860.1, 185.8, 1.4]],
    granary: [890.4, 517.9, 1.35], ship: [96, 542.4, 1], serpent: [227.6, 559.2],
    road: 'M445 254C480 275 512 285 526 310S560 350 577 382S620 440 648 461', sail: 'M320 590C250 575 170 550 96 542',
  },
};
// the order in which castles get an account, biggest first
const ORDER = [0, 1, 2, 3];

function Candles({ left, width, wide }) {
  const lit = left * 10, w = wide ? 15 : 13, tall = wide ? 48 : 26, base = wide ? 84 : 60, gap = width / 10;
  return (
    <svg className="candles" width={width} height={base + 8} viewBox={`0 0 ${width} ${base + 8}`} aria-hidden="true">
      <CandlePaint />
      {Array.from({ length: 10 }, (_, i) => {
        const burn = Math.max(0, Math.min(1, lit - i)), on = burn > 0.02;
        return (
          <g key={i} transform={`translate(${gap * (i + 0.5)} ${base})`}>
            <Candle width={w} height={on ? tall * (0.5 + 0.5 * burn) + [3, 0, 5, 2, 4, 1, 3, 0, 4, 2][i] : 7} lit={on} delay={-i * 0.37} />
          </g>
        );
      })}
    </svg>
  );
}

const Label = ({ at: [x, y], scale, name, amount, colour, className = '' }) => (
  <div className={`place ${className}`} style={{ left: x * scale, top: y * scale, borderTopColor: colour }}>
    <span>{name}</span><b>{amount}</b>
  </div>
);

function Map({ size, scale, home, accounts, spent, onSpentShown }) {
  const map = MAPS[size], over = home.remaining < 0;
  const used = Math.max(0, Math.min(1, home.spent / home.budget || 0));
  const line = map.top + used * (map.bottom - map.top);
  // the masks are twice as tall as the map, with their edge in the middle
  const edge = (y) => `${Math.max(0, 1 - y / map.height) * 100}%`;
  const full = { width: map.width * scale, height: map.height * scale };
  const [gx, gy, gs] = map.granary, [sx, sy, ss] = map.ship;
  const grain = home.savings > 0 ? Math.max(0.15, Math.min(1, home.savings / home.income)) * 13 : 0;
  const low = line > map.height * 0.76; // near the bottom the mark moves to the right, away from the ship
  return (
    <div className={`realm-map${over ? ' winter' : ''}`} style={full}>
      <div className="map-shadow" style={{ top: map.top * scale, bottom: (map.height - map.bottom) * scale }} />
      {over ? <Art name={`${size}-winter`} className="map" /> : (
        <>
          <Art name={`${size}-summer`} className="map" />
          {used > 0 && <Art name={`${size}-autumn`} className="map season" style={{ '--edge': edge(line + Math.min(62, 300 * used)) }} />}
          {used > 0 && <Art name={`${size}-snow`} className="map season" style={{ '--edge': edge(line) }} />}
        </>
      )}
      <div className="snowfall" aria-hidden="true" style={{ top: map.top * scale, height: (over ? map.bottom - map.top : Math.max(0, line - map.top)) * scale }}><i /><i /></div>

      {map.flags.map(([x, y, s], i) => <Flag key={x + y} arms={i} size={s * 1.08 * scale} style={{ left: (x - 2 * s) * scale, top: (y - 22 * s) * scale }} />)}
      <svg className="grain" aria-hidden="true" width={14 * gs * scale} height={15 * gs * scale} viewBox="-7 -14 14 15" style={{ left: (gx - 7 * gs) * scale, top: (gy - 14 * gs) * scale }}>
        {grain > 0 && <path d={`M-6 0V${-grain * 0.8}L0 ${-grain}L6 ${-grain * 0.75}V0Z`} fill="#E6B23C" />}
        <path d="M-6 0V-14H6V0Z" fill="none" stroke="#1C100A" strokeWidth="1.1" />
      </svg>
      <div className="ship" style={{ left: (sx - 35 * ss) * scale, top: (sy - 54 * ss) * scale, width: 70 * ss * scale }}><Art name="ship" /></div>
      {map.serpent && <Art name="serpent" className="serpent" style={{ left: (map.serpent[0] - 24) * scale, top: (map.serpent[1] - 38) * scale, width: 84 * scale }} />}

      {!over && <div className={`snow-mark${low ? ' low-mark' : ''}`} style={{ top: Math.max(map.top + 14, line) * scale }}><b>{Math.round(used * 100)}%</b> spent</div>}
      {accounts.map(([name, paise], i) => <Label key={name} at={map.castles[ORDER[i]]} scale={scale} name={name} amount={rupees(paise)} colour={FLAGS[i]} />)}
      <Label at={map.granary} scale={scale} name={home.savings < 0 ? 'Short by' : 'Saved'} amount={rupees(Math.abs(home.savings))} colour="#C4952F" className={home.savings < 0 ? 'bad' : ''} />
      <Label at={[Math.max(sx, 50 / scale), sy + 10]} scale={scale} name="Money in" amount={rupees(home.income)} colour="#A2362A" className="good" />

      {spent && (
        <div className="trip-box" aria-hidden="true" style={{ width: map.width, height: map.height, transform: `scale(${scale})` }}>
          <div className={`trip${spent.into ? ' into' : ''}`} style={{ offsetPath: `path("${spent.into ? map.sail : map.road}")` }} onAnimationEnd={(e) => { if (e.animationName === 'realm-trip') onSpentShown(); }}>
            <b>{spent.into ? '+' : '−'}{rupees(spent.paise)}</b>
            <Art name={spent.into ? 'ship' : 'cart'} />
          </div>
        </div>
      )}
    </div>
  );
}

export default function Home({ home, accounts, tiles, categories, latest, spent, onSpentShown }) {
  const { wide, mainWidth, height } = useContext(Stage);
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  const over = home.remaining < 0, left = Math.max(0, Math.min(1, home.remaining / home.budget || 0));
  const W = wide ? mainWidth : 390, MORE = 28;
  const size = wide ? 'wide' : 'phone', map = MAPS[size];
  const showLatest = wide && W >= 980;
  const room = wide ? height - MORE : Math.max(746, Math.min(790, height - 72 - MORE));
  // the map as big as fits below the board
  const scale = wide ? Math.min((W - 40) / map.width, Math.max(0.62, (room - 206) / (map.height - map.top)), 1.45) : 1;
  const top = wide ? 206 - map.top * scale : 190 + (room - 746) * 0.6;
  const H = Math.max(wide ? 0 : room, top + map.height * scale - (wide ? 8 : 0));
  const boardRight = wide ? 34 + 392 : 0, candleRoom = wide ? W - boardRight - (showLatest ? 34 + 290 : 34) - 36 : 342;

  return (
    <div className="scroll realm">
      <div className="realm-home" style={{ height: H }}>
        <section className="board left-board">
          <h1>{over ? 'Watch your purse' : 'Left to spend'}</h1>
          <div className="left-amount"><Amount paise={home.remaining} size={wide ? 58 : 45} color={over ? '#FFA48F' : '#F4E4BF'} /></div>
          <p>Spent {rupees(home.spent)} of {rupees(home.budget)}<br />{home.daysToGo ? `${home.daysToGo} days to go` : 'Last day'} · <strong className={home.status === 'On track' ? 'fine' : 'low'}>{home.status}</strong></p>
        </section>
        <div className="candle-row" style={wide ? { left: boardRight + 18, top: 100, width: Math.min(460, candleRoom), marginLeft: Math.max(0, (candleRoom - 460) / 2) } : { left: 24, top: 150 + (room - 746) * 0.35 }}>
          <Candles left={left} wide={wide} width={wide ? Math.min(460, candleRoom) : 342} />
        </div>
        {showLatest && <div className="board latest-board">{latest}</div>}
        <div style={{ position: 'absolute', left: (W - map.width * scale) / 2, top }}>
          <Map size={size} scale={scale} home={home} accounts={accounts} spent={still ? null : spent} onSpentShown={onSpentShown} />
        </div>
      </div>
      <div className="more-below">More below</div>
      <div className="wall home-more">
        {tiles}
        {categories}
        {wide && !showLatest && latest}
      </div>
    </div>
  );
}
