// Over the village. The water in the stone canal, and the house lights at night, are the money left this month.
import { useContext, useEffect, useRef, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import { Picture, Stage } from '../../../ui/parts.jsx';
import { Amount } from '../../../ui/widgets.jsx';
import { useTheme } from '../../index.js';
import { Eaves, Ripples, Sign, steady } from './art.jsx';

const PEEK = 30; // how much of the roof below shows, so it is clear there is more
const SKY = { day: ['#3F97DB', '#5CB2E6'], evening: ['#6E4A5E', '#D08A6A'], night: ['#0B1626', '#2B4268'] };
const isNight = () => { const hour = new Date().getHours(); return hour >= 19 || hour < 6; };

/** Finds pale house walls in the picture, so any village picture gets lights. Returns [x, y] as parts of its size. */
function findWalls(image) {
  const width = 405, height = Math.round((width * image.naturalHeight) / image.naturalWidth);
  const canvas = Object.assign(document.createElement('canvas'), { width, height });
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  ctx.drawImage(image, 0, 0, width, height);
  const { data } = ctx.getImageData(0, 0, width, height);
  const pale = (x, y) => {
    const at = (y * width + x) * 4, r = data[at], g = data[at + 1], b = data[at + 2];
    return r > 168 && g > 146 && b > 100 && r - b > 14 && r - b < 95;
  };
  // a wall is a small pale patch; streets and sky are pale for much longer
  const reach = (x, y, dx, dy) => { let n = 0; while (n < 10 && pale(x + dx * n, y + dy * n)) n += 1; return n; };
  const random = steady(3), walls = [];
  for (let y = Math.round(height * 0.42); y < height - 12; y += 3) {
    for (let x = 12; x < width - 12; x += 3) {
      if (!pale(x, y)) continue;
      const across = reach(x, y, 1, 0) + reach(x, y, -1, 0), down = reach(x, y, 0, 1) + reach(x, y, 0, -1);
      if (across > 2 && across < 11 && down > 2 && down < 10) walls.push([random(), x / width, y / height]);
    }
  }
  return walls.sort((a, b) => a[0] - b[0]).slice(0, 640).map(([, x, y]) => [x, y]);
}

function Lights({ src, width, share, style }) {
  const canvas = useRef(null);
  const [blink, setBlink] = useState([]);
  useEffect(() => {
    let gone = false;
    const image = new Image();
    image.onload = () => {
      if (gone || !canvas.current) return;
      const walls = findWalls(image), height = (width * image.naturalHeight) / image.naturalWidth;
      const scale = Math.min(2, window.devicePixelRatio || 1), ctx = canvas.current.getContext('2d');
      Object.assign(canvas.current, { width: width * scale, height: height * scale });
      canvas.current.style.height = `${height}px`;
      ctx.scale(scale, scale);
      const size = (y) => (0.5 + (y - 0.4) * 2) * (width / 1621);
      const lit = walls.slice(0, Math.round(walls.length * share));
      lit.forEach(([x, y]) => {
        const px = x * width, py = y * height, z = size(y), glow = ctx.createRadialGradient(px, py, 0, px, py, 8 * z);
        glow.addColorStop(0, 'rgba(255,194,90,.7)');
        glow.addColorStop(1, 'rgba(255,154,58,0)');
        ctx.fillStyle = glow;
        ctx.fillRect(px - 8 * z, py - 8 * z, 16 * z, 16 * z);
        ctx.fillStyle = '#FFE9A8';
        ctx.fillRect(px - 1.7 * z, py - 2.2 * z, 3.4 * z, 4.4 * z);
      });
      setBlink(lit.filter((_, i) => i % 18 === 0).map(([x, y]) => [x * width, y * height, 5 * size(y)]));
    };
    image.src = src;
    return () => { gone = true; };
  }, [src, width, share]);
  return (
    <div aria-hidden="true" style={style}>
      <canvas ref={canvas} style={{ display: 'block', width }} />
      {blink.map(([x, y, r], i) => <i key={i} className="blink" style={{ left: x - r, top: y - r, width: r * 2, height: r * 2, animationDelay: `${-i * 0.7}s` }} />)}
    </div>
  );
}

function Canal({ width, height, share, income, spent, onSpentShown }) {
  const random = steady(9), inner = width - 24, water = inner * share, mid = height / 2;
  const stones = [];
  for (let x = 0; x < width; x += 36 + random() * 30) stones.push(x);
  return (
    <div className="canal" style={{ width, height }}>
      <svg width={width} height={height} aria-hidden="true" style={{ position: 'absolute', inset: 0 }}>
        <rect width={width} height={height} fill="#C9BC9C" />
        <path d={`M0 1H${width}`} stroke="#4C4434" strokeWidth="2.5" />
        {stones.map((x) => <path key={x} d={`M${x} 0v11M${x + 14} ${height - 11}v11`} stroke="#8E8268" strokeWidth="2" />)}
        <clipPath id="canal-bed"><rect x="12" y="11" width={inner} height={height - 22} rx="6" /></clipPath>
        <g clipPath="url(#canal-bed)">
          <rect x="12" y="11" width={inner} height={height - 22} fill="#6E6450" />
          {Array.from({ length: Math.ceil(inner / 46) }, (_, i) => <ellipse key={i} cx={12 + i * 46 + random() * 20} cy={height - 20 - random() * 18} rx={7 + random() * 9} ry="5" fill="#857A62" />)}
          {share > 0 && (
            <g className="canal-water">
              <path d={`M0 0H${4 + water}q14 ${height * 0.25} 2 ${height * 0.5}t-4 ${height * 0.5}H0Z`} fill="var(--water)" />
              <Ripples x={12} y={8} width={Math.max(0, water - 30)} height={height - 20} count={Math.ceil(water / 34)} />
              {Array.from({ length: 9 }, (_, i) => <circle key={i} className="bob" cx={8 + water + random() * 8} cy={12 + (i * (height - 24)) / 8} r={4 + random() * 4} fill="var(--foam)" />)}
            </g>
          )}
        </g>
        <rect x="12" y="11" width={inner} height={height - 22} rx="6" fill="none" stroke="#4C4434" strokeWidth="2.5" />
      </svg>
      <span className={`canal-tag${share <= 0.1 ? ' low' : ''}`} style={{ left: 22 }}>{share > 0 ? `${Math.round(share * 100)}% left` : 'Dry'}</span>
      <span className="canal-tag" style={{ right: 22 }}>Money in {rupees(income)}</span>
      {spent && (
        <div className="canal-splash" aria-hidden="true" style={{ left: Math.max(70, Math.min(width - 70, 12 + water)), top: mid }} onAnimationEnd={(e) => { if (e.animationName === 'village-canal-tag-up') onSpentShown(); }}>
          <i /><i />
          <b>{spent.into ? '+' : '−'}{rupees(spent.paise)}</b>
        </div>
      )}
    </div>
  );
}

function Sky({ width, night, red, moon }) {
  const random = steady(77);
  if (!night) return null;
  const [x, y, r] = moon;
  return (
    <svg className="village-sky" width={width} height="300" aria-hidden="true">
      <radialGradient id="moon-glow"><stop offset="0" stopColor="#FFC25A" stopOpacity=".9" /><stop offset="1" stopColor="#FF9A3A" stopOpacity="0" /></radialGradient>
      {Array.from({ length: Math.round(width / 14) }, (_, i) => <circle key={i} cx={random() * width} cy={random() * 195} r={0.7 + random() * 1.1} fill="#FFF3D0" opacity={0.4 + random() * 0.6} />)}
      <circle cx={x} cy={y} r={r * 2.4} fill="url(#moon-glow)" opacity=".35" />
      <circle cx={x} cy={y} r={r} fill={red ? '#E5643F' : '#FFF3D0'} />
    </svg>
  );
}

// how the picture's colours change in the evening and at night
const TINTS = {
  evening: '.84 .14 0 0 .05 .1 .62 .02 0 .01 .05 .16 .42 0 .03 0 0 0 1 0',
  night: '.2 .1 .02 0 0 .08 .28 .05 0 .01 .08 .2 .3 0 .05 0 0 0 1 0',
};

export default function Home({ home, month, accounts, tiles, categories, latest, spent, onSpentShown }) {
  const { wide, mainWidth, height } = useContext(Stage);
  const src = useTheme().picture(wide ? 'village-large' : 'village');
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  const night = isNight(), over = home.remaining < 0;
  const time = night ? 'night' : over ? 'evening' : 'day';
  const share = Math.max(0, Math.min(1, home.remaining / home.budget || 0));

  const W = wide ? mainWidth : 390;
  const H = wide ? Math.max(640, height - PEEK) : Math.max(590, Math.min(960, height - 72 - PEEK));
  const canal = 78, bank = H - canal;
  const roomy = wide && W >= 1000, showLatest = wide && W >= 780;
  // the picture stands on the canal, and the sky fills what is above it
  const view = wide ? Math.max(W * 1.04, 1650 * (H / 800)) : 1540 * Math.max(0.76, Math.min(1.3, H / 745));
  const place = { position: 'absolute', width: view, left: W / 2 - view * (wide ? 0.51 : 0.4935), bottom: canal - (wide ? 36 : 13) };
  const spots = roomy
    ? [[0.084 * W, bank - 300], [0.26 * W, bank - 214], [0.617 * W, bank - 290], [0.82 * W, bank - 236]]
    : [[W / 2 - 181, bank - 184], [W / 2 + 21, bank - 184], [W / 2 - 181, bank - 86], [W / 2 + 21, bank - 86]];

  return (
    <div className="scroll village">
      <div className="village-home" style={{ height: H, background: `linear-gradient(${SKY[time][0]}, ${SKY[time][1]} ${wide ? 30 : 42}%)` }}>
        {time !== 'day' && <svg width="0" height="0" aria-hidden="true" style={{ position: 'absolute' }}><filter id="village-tint" colorInterpolationFilters="sRGB" x="0" y="0" width="1" height="1"><feColorMatrix values={TINTS[time]} /></filter></svg>}
        <Picture src={src} label={`Picture: ${wide ? 'village-large' : 'village'}`} className="village-far" style={{ ...place, filter: time === 'day' ? undefined : 'url(#village-tint)' }} />
        <Sky width={W} night={night} red={over} moon={wide ? [W * 0.52, 110, 28] : [338, 206, 14]} />
        {night && src && !over && <Lights src={src} width={view} share={Math.max(0.03, share)} style={place} />}
        {over && !night && !still && <div className="village-rain" aria-hidden="true" />}

        <Sign colour="red" roof={wide ? 38 : 30} className="left-sign" style={wide ? { left: 36, top: 62, width: 370, height: 176 } : { left: 22, top: 46, width: 346, height: 128 }}>
          <h1>{over ? 'Over your budget' : 'Left to spend'}</h1>
          <strong className={home.status === 'On track' ? 'money-in' : 'low'}>{home.status}</strong>
          <div className="left-amount"><Amount paise={Math.abs(home.remaining)} size={wide ? 68 : 50} /></div>
          <p>Spent {rupees(home.spent)} of {rupees(home.budget)} · {home.daysToGo ? `${home.daysToGo} days to go` : 'last day'}</p>
        </Sign>
        {accounts.map(([name, paise], i) => (
          <Sign key={name} colour={['gold', 'blue', 'red', 'green'][i]} roof={22} post={roomy ? 54 : 24} className="account-sign" style={{ left: Math.min(spots[i][0], W - 186), top: spots[i][1], width: roomy ? 172 : 160, height: 62 }}>
            <span>{name}</span>
            <b>{rupees(paise)}</b>
          </Sign>
        ))}
        {showLatest && <Sign colour="blue" roof={38} className="latest-sign" style={{ right: 36, top: 62, width: 350 }}>{latest}</Sign>}
        <Canal width={W} height={canal} share={share} income={home.income} spent={still ? null : spent} onSpentShown={onSpentShown} />
      </div>
      <Eaves colour="red" />
      <div className="wall home-more">
        {tiles}
        <section className="card saved">
          <h2 className="h2">{home.savings >= 0 ? `Saved in ${month}` : 'Spent more than came in'}</h2>
          <b>{rupees(Math.abs(home.savings))}</b>
        </section>
        {categories}
        {wide && !showLatest && latest}
      </div>
    </div>
  );
}
