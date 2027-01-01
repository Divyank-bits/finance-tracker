import { createContext, useEffect, useState } from 'react';
import { useTheme } from '../themes/index.js';

/**
 * One app at every width. Phones get the 390-wide design scaled to fit; tablets and
 * computers get a side menu and use the whole window. Sizes are in design pixels.
 */
function measure(compactMenu) {
  const wide = window.innerWidth >= 700 && window.innerHeight >= 500;
  if (!wide) {
    const zoom = Math.min(window.innerWidth / 390, 1.15);
    return { wide, zoom, width: 390, height: window.innerHeight / zoom, rail: 0, mainWidth: 390 };
  }
  const zoom = Math.max(0.88, Math.min(1.35, window.innerWidth / 1100, window.innerHeight / 820));
  const width = window.innerWidth / zoom;
  const rail = compactMenu || width < 1100 ? 88 : 210;
  return { wide, zoom, width, height: window.innerHeight / zoom, rail, mainWidth: width - rail };
}

export function useStageSize(compactMenu) {
  const [size, setSize] = useState(() => measure(compactMenu));
  useEffect(() => {
    const onResize = () => setSize(measure(compactMenu));
    onResize();
    window.addEventListener('resize', onResize);
    return () => window.removeEventListener('resize', onResize);
  }, [compactMenu]);
  return size;
}

export const Stage = createContext(null);

/** A theme's picture. If the file is missing, a plain box with its name stands in. */
export function Picture({ src, label, ...props }) {
  const [missing, setMissing] = useState(null);
  if (!src || missing === src) return <span {...props} className={`picture-missing ${props.className || ''}`}>{label}</span>;
  return <img alt="" decoding="async" draggable="false" {...props} src={src} onError={() => setMissing(src)} />;
}

/** The theme's small picture for a special moment, or nothing if it has none. */
export function Moment({ name }) {
  const src = useTheme().picture(name);
  return src ? <Picture className="moment" src={src} label={name} /> : null;
}

// The app's menu: the same places in every theme.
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
  const { scenes } = useTheme();
  return (
    <nav className={compact ? 'rail compact' : 'rail'}>
      <div className="brand"><scenes.Brand compact={compact} /></div>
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
