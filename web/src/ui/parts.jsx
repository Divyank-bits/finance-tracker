import { createContext, useContext, useEffect, useMemo, useState } from 'react';
import { HeaderShore } from './scenery.jsx';
import RiverWater from './RiverWater.jsx';
import { HEADER_FOAM, HEADER_RIVERS, headerWater } from './waterways.js';

export const INK = '#17205C';
export const WATER = '#1A4FC4';

/**
 * One app at every width. Phones get the 390-wide design scaled to fit; tablets and
 * computers get a side menu and use the whole window. Sizes are in design pixels.
 */
function measure() {
  const wide = window.innerWidth >= 700 && window.innerHeight >= 500;
  if (!wide) {
    const zoom = Math.min(window.innerWidth / 390, 1.15);
    return { wide, zoom, width: 390, height: window.innerHeight / zoom, rail: 0, mainWidth: 390 };
  }
  const zoom = Math.max(0.88, Math.min(1.35, window.innerWidth / 1100, window.innerHeight / 820));
  const width = window.innerWidth / zoom;
  const rail = width < 1100 ? 88 : 210;
  return { wide, zoom, width, height: window.innerHeight / zoom, rail, mainWidth: width - rail };
}

export function useStageSize() {
  const [size, setSize] = useState(measure);
  useEffect(() => {
    const onResize = () => setSize(measure());
    window.addEventListener('resize', onResize);
    return () => window.removeEventListener('resize', onResize);
  }, []);
  return size;
}

export const Stage = createContext(null);

export function WaveHeader({ title, note, onBack }) {
  const { wide, mainWidth } = useContext(Stage);
  const width = wide ? Math.ceil(mainWidth) : 390;
  const water = useMemo(() => (wide ? headerWater(width) : null), [wide, width]);
  const side = wide ? 32 : 18;
  return (
    <header style={{ position: 'absolute', left: 0, top: 0, width, height: 92, zIndex: 3, color: '#fff' }}>
      {!wide && <HeaderShore />}
      <RiverWater width={width} height={92} rivers={wide ? water.rivers : HEADER_RIVERS} foam={wide ? water.foam : HEADER_FOAM} />
      <div style={{ position: 'absolute', left: side, right: side, top: 15, display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', zIndex: 2 }}>
        <h1 style={{ margin: 0, fontSize: onBack ? 28 : 36, fontWeight: 800, lineHeight: 1.1, letterSpacing: -0.5 }}>
          {onBack && <button type="button" onClick={onBack} aria-label="Back" style={{ border: 0, background: 'none', color: '#fff', font: 'inherit', padding: '0 10px 0 0' }}>‹</button>}
          {title}
        </h1>
        <div style={{ fontSize: 16, fontWeight: 700 }}>{note}</div>
      </div>
    </header>
  );
}

// a fish that jumps now and then; place it over water
export const Fish = ({ style, wait = -4 }) => (
  <span className="fish" aria-hidden="true" style={style}>
    <span className="fish-splash" style={{ left: -6, animationDelay: `${wait}s` }} />
    <span className="fish-splash landing" style={{ left: 38, animationDelay: `${wait}s` }} />
    <svg className="fish-body" width="26" height="16" viewBox="0 0 26 16" style={{ animationDelay: `${wait}s` }}>
      <path d="M8 8L1 2v12z" fill="#D8402B" />
      <ellipse cx="15" cy="8" rx="10" ry="6" fill="#FF8A5C" stroke="#17205C" strokeWidth="1.2" />
      <circle cx="20" cy="6.5" r="1.5" fill="#17205C" />
    </svg>
  </span>
);

export const Boat = ({ style }) => (
  <svg width="34" height="26" viewBox="0 0 34 26" aria-hidden="true" style={{ display: 'block', animation: 'rock 1.4s ease-in-out infinite alternate', ...style }}>
    <path d="M2 13H32L25 24H9Z" fill="#fff" stroke="#17205C" strokeWidth="1.5" />
    <path d="M17 1L26 13H8Z" fill="#FFD9D2" />
    <path d="M17 1V13" stroke="#D8402B" strokeWidth="1.5" />
  </svg>
);

export const House = ({ x, y, roof = '#D8402B' }) => (
  <g transform={`translate(${x} ${y})`}>
    <rect width="30" height="20" fill="#FFF6DC" />
    <rect x="11" y="7" width="9" height="13" fill={INK} />
    <path d="M-5 1L15 -15L35 1Z" fill={roof} stroke={roof} strokeWidth="3" />
  </g>
);

export const Tree = ({ x, y, scale = 1, delay = 0 }) => (
  <g transform={`translate(${x} ${y}) scale(${scale})`}>
    <path d="M0 0V-12" stroke="#7A3E16" strokeWidth="5" />
    <g style={{ transformOrigin: '0 0', animation: `sway 3.4s ${delay}s ease-in-out infinite alternate` }}>
      <circle cx="0" cy="-26" r="17" fill="#1F6B3A" />
      <circle cx="-6" cy="-31" r="6" fill="#3C9152" />
    </g>
  </g>
);

// The app's menu (same places as before), drawn in the River style.
const ICONS = {
  home: ['M3 12l2-2m0 0l7-7 7 7M5 10v10a1 1 0 001 1h3m10-11l2 2m-2-2v10a1 1 0 01-1 1h-3m-6 0a1 1 0 001-1v-4a1 1 0 011-1h2a1 1 0 011 1v4a1 1 0 001 1m-6 0h6'],
  history: ['M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2'],
  charts: ['M11 3.055A9.001 9.001 0 1020.945 13H11V3.055z', 'M20.488 9H15V3.512A9.025 9.025 0 0120.488 9z'],
  settings: ['M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z', 'M15 12a3 3 0 11-6 0 3 3 0 016 0z'],
};
const MENU = [['home', 'Home'], ['history', 'History'], ['add', 'Add'], ['charts', 'Charts'], ['settings', 'Settings']];

const Icon = ({ name }) => (
  <svg width="22" height="22" fill="none" stroke="currentColor" viewBox="0 0 24 24" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {ICONS[name].map((d) => <path key={d} d={d} />)}
  </svg>
);
const Plus = () => (
  <svg width="24" height="24" fill="none" stroke="currentColor" viewBox="0 0 24 24" strokeWidth="3" strokeLinecap="round" aria-hidden="true"><path d="M12 5v14M5 12h14" /></svg>
);

export function BottomNav({ page, go }) {
  return (
    <nav className="tabs">
      {MENU.map(([name, label]) => (
        <button key={name} type="button" className="tab" onClick={() => go(name)} aria-current={page === name ? 'page' : undefined} aria-label={name === 'add' ? 'Add transaction' : undefined}>
          {name === 'add' ? <span className="pond"><Plus /></span> : <><span className="tab-icon"><Icon name={name} /></span>{label}</>}
        </button>
      ))}
    </nav>
  );
}

export function SideNav({ page, go, compact }) {
  return (
    <nav className={compact ? 'rail compact' : 'rail'}>
      <div className="brand"><Boat style={{ animation: 'none' }} />{!compact && 'River'}</div>
      {MENU.map(([name, label]) => (
        <button key={name} type="button" className={name === 'add' ? 'rail-item rail-add' : 'rail-item'} onClick={() => go(name)} aria-current={page === name ? 'page' : undefined}>
          {name === 'add' ? <Plus /> : <Icon name={name} />}
          <span>{name === 'add' && !compact ? 'Add entry' : label}</span>
        </button>
      ))}
    </nav>
  );
}

export const Chevron = () => (
  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M9 18l6-6-6-6" /></svg>
);
