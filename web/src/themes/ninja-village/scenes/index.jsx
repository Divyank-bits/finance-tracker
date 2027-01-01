// Everything the Ninja Village draws. Names: ../../names.js
import { useContext } from 'react';
import { Picture, Stage } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';
import { Eaves, Ripples, Roof, Sign, View } from './art.jsx';
import './village.css';

export { default as Home } from './Home.jsx';
export { DaySign, Entry, HistoryEnd } from './History.jsx';
export { AccountBar, Plant, SpendingChart } from './Charts.jsx';
export { AccountLevel, BudgetGauge, CardRack, ImportPicture, LoanMark } from './small.jsx';

// the part of the picture above each screen: [picture, across, down, width on a phone]
const PLACES = {
  history: { colour: 'gold', view: ['village', 0.4935, 1, 1000] },
  charts: { colour: 'blue', view: ['stone-faces', 0.36, 0.42, 620] },
  cards: { colour: 'red', view: ['village', 0.3, 0.86, 890] },
  import: { colour: 'green', view: ['village', 0.86, 0.72, 890] },
  categories: { colour: 'gold', view: ['village', 0.2, 0.68, 890] },
  summary: { colour: 'blue', view: ['village', 0.47, 0.45, 970] },
  settings: { colour: 'red', view: ['village', 0.16, 0.9, 890] },
  copy: { colour: 'green', view: ['village', 0.7, 0.9, 890] },
};

/** A strip of the village, the screen's name on a roofed sign, and the room below the eaves. */
export function Screen({ page, kind = '', title, note, onBack, children }) {
  const { wide, mainWidth } = useContext(Stage);
  const { colour, view: [slot, x, y, width] } = PLACES[page];
  const outside = page === 'history';
  return (
    <div className={`scroll village ${page}-page`}>
      <header className="strip">
        <View slot={slot} x={x} y={y} width={wide ? Math.max(mainWidth, width * 1.5) : width} />
        <Sign colour={colour} roof={wide ? 26 : 24} className="title-sign">
          {onBack && <button type="button" onClick={onBack} aria-label="Back"><svg width="14" height="22" viewBox="0 0 14 22" fill="none" stroke="currentColor" strokeWidth="3.4" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M11 2L2 11l9 9" /></svg></button>}
          <h1>{title}</h1>
        </Sign>
        {note && <div className="strip-note">{note}</div>}
      </header>
      {!outside && <Eaves colour={colour} />}
      <div className={`${kind} ${outside ? 'ground' : 'wall'}`}>{children}</div>
    </div>
  );
}

export const Brand = () => (
  <svg width="46" height="40" viewBox="-4 -24 54 46" aria-hidden="true"><rect x="4" y="2" width="38" height="18" fill="#FBF0D5" stroke="#2A1509" strokeWidth="2" /><path d="M18 20V8h10v12" fill="#A33420" /><path d="M-3 5Q8 -8 12 -18H34Q38 -8 49 5Z" fill="#B9472B" stroke="#7C2A18" strokeWidth="2.2" /><path d="M14 4L18 -17M23 4V-17M32 4L28 -17" stroke="#D9694A" strokeWidth="2.4" /></svg>
);

/** The village gate. The amount hangs in it. */
export function Add({ title, note, check, types, amount, choices, form }) {
  const { wide, mainWidth, height } = useContext(Stage);
  const { from, to, input } = amount;
  const W = wide ? Math.round(mainWidth * 0.46) : 390, H = wide ? height : 262;
  const post = wide ? 44 : 34, side = wide ? 36 : 22, top = wide ? 130 : 52, foot = wide ? 56 : 26;
  const size = wide ? 84 : 60;
  const gate = (
    <div className="gate" style={{ width: W, height: H }}>
      <View slot="village" x={0.4935} y={wide ? 1 : 0.3} width={wide ? Math.max(1750, H * 2.25) : 1070} />
      <svg width={W} height={H} aria-hidden="true" style={{ position: 'absolute', inset: 0 }}>
        {[side, W - side - post].map((x) => (
          <g key={x}>
            <rect x={x} y={top} width={post} height={H - top} fill="#A33F28" stroke="#4A1A0E" strokeWidth="2.6" />
            <path d={`M${x + post * 0.3} ${top}V${H}`} stroke="#C4593D" strokeWidth={post * 0.18} />
            <rect x={x - 6} y={H - foot} width={post + 12} height={foot + 4} fill="#B9AE94" stroke="#4C4434" strokeWidth="2.4" />
          </g>
        ))}
        <rect x={side - 12} y={top + 8} width={W - side * 2 + 24} height={wide ? 20 : 13} fill="#A33F28" stroke="#4A1A0E" strokeWidth="2.6" />
      </svg>
      <div style={{ position: 'absolute', left: side - 8, top: top + 6, width: W - side * 2 + 16 }}><Roof width={W - side * 2 + 16} height={wide ? 50 : 34} colour="green" /></div>
      <label className={`gate-sign${amount.saving ? ' saving' : ''}`} style={{ width: wide ? 352 : 242, height: wide ? 156 : 112, top: top + (wide ? 120 : 52) }}>
        <i style={{ height: wide ? 96 : 32 }} /><i style={{ height: wide ? 96 : 32 }} />
        <span className="gate-amount" style={{ fontSize: size }}>₹<input {...input} style={{ width: Math.min(wide ? 270 : 178, Math.max(1, input.value.length) * size * 0.56 + 8) }} /></span>
        <span className="gate-words">{from}{to ? ` → ${to}` : ''}</span>
      </label>
    </div>
  );
  if (wide) {
    return (
      <div className="village add-wide">
        {gate}
        <div className="wall stack add-form">
          <div className="add-title"><h1>{title}</h1><span>{note}</span></div>
          {check}{types}{choices}{form}
        </div>
      </div>
    );
  }
  return (
    <div className="scroll village">
      <h1 className="unseen">{title}</h1>
      {gate}
      <Eaves colour="green" />
      <div className="wall stack add-form">{check}{types}{choices}{form}</div>
    </div>
  );
}

/** The stone faces and the lake that mirrors them. */
function Lake({ children }) {
  const { wide, width, height } = useContext(Stage);
  const src = useTheme().picture('stone-faces');
  const W = wide ? width : 390, shore = height * (wide ? 0.6 : 0.58);
  const view = wide ? Math.max(W * 1.03, 1380) : Math.max(1165, height * 1.35);
  const place = { position: 'absolute', width: view, left: W / 2 - view * (wide ? 0.5 : 0.512) };
  return (
    <div className="lake">
      <svg width="0" height="0" aria-hidden="true" style={{ position: 'absolute' }}>
        <filter id="lake-water" colorInterpolationFilters="sRGB" x="-5%" y="-5%" width="110%" height="110%"><feTurbulence type="fractalNoise" baseFrequency=".006 .085" numOctaves="2" seed="4" /><feDisplacementMap in="SourceGraphic" scale="26" xChannelSelector="R" yChannelSelector="G" /><feGaussianBlur stdDeviation="1.6 .5" /></filter>
      </svg>
      <div style={{ position: 'absolute', left: 0, right: 0, top: 0, height: shore, overflow: 'hidden' }}>
        <Picture src={src} label="Picture: stone-faces" className="village-far" style={{ ...place, bottom: -view * 0.04 }} />
      </div>
      <div className="lake-water" style={{ top: shore }}>
        {src && <div style={{ position: 'absolute', inset: 0, filter: 'url(#lake-water)' }}><Picture src={src} label="" aria-hidden="true" style={{ ...place, top: -view * 0.04, transform: 'scaleY(-1)' }} /></div>}
        <i />
        <svg width={W} height={height - shore} aria-hidden="true" style={{ position: 'absolute', inset: 0 }}><Ripples x={0} y={6} width={W} height={height - shore} count={wide ? 44 : 18} seed={37} /></svg>
      </div>
      <Sign colour="red" roof={38} post={140} className="lake-sign" style={{ width: wide ? 440 : 334, top: shore + (wide ? 50 : 58) }}>{children}</Sign>
    </div>
  );
}
export const SignIn = Lake;
export const Waiting = Lake;
