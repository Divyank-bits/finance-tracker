// Everything River draws. Names: ../../names.js
import { useContext, useMemo } from 'react';
import { Stage } from '../../../ui/parts.jsx';
import { Boat, House, Tree } from './drawings.jsx';
import { HeaderShore } from './scenery.jsx';
import RiverWater from './RiverWater.jsx';
import { HEADER_FOAM, HEADER_RIVERS, headerWater } from './waterways.js';
import './river.css';

export { default as Home } from './Home.jsx';
export { DaySign, Entry, HistoryEnd } from './History.jsx';
export { AccountBar, Plant, SpendingChart } from './Charts.jsx';
export { AccountLevel, BudgetGauge, CardRack, ImportPicture, LoanMark } from './small.jsx';

export function Screen({ page, kind = '', title, note, onBack, children }) {
  const { wide, mainWidth } = useContext(Stage);
  const width = wide ? Math.ceil(mainWidth) : 390;
  const water = useMemo(() => (wide ? headerWater(width) : null), [wide, width]);
  const side = wide ? 32 : 18;
  return (
    <>
      <header style={{ position: 'absolute', left: 0, top: 0, width, height: 92, zIndex: 3, color: 'var(--on-water)' }}>
        {!wide && <HeaderShore />}
        <RiverWater width={width} height={92} rivers={wide ? water.rivers : HEADER_RIVERS} foam={wide ? water.foam : HEADER_FOAM} />
        <div style={{ position: 'absolute', left: side, right: side, top: 15, display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', zIndex: 2 }}>
          <h1 style={{ margin: 0, fontSize: onBack ? 28 : 36, fontWeight: 800, lineHeight: 1.1, letterSpacing: -0.5 }}>
            {onBack && <button type="button" onClick={onBack} aria-label="Back" style={{ border: 0, background: 'none', color: 'inherit', font: 'inherit', padding: '0 10px 0 0' }}>‹</button>}
            {title}
          </h1>
          <div style={{ fontSize: 16, fontWeight: 700 }}>{note}</div>
        </div>
      </header>
      <div className={`scroll river-page ${kind} ${page}-page`}>{children}</div>
    </>
  );
}

export const Brand = ({ compact }) => <><Boat style={{ animation: 'none' }} />{!compact && 'River'}</>;

const POUR = 'M72 118C150 118 170 160 230 156C280 153 300 150 326 150';

export function Add({ title, note, check, types, amount, choices, form }) {
  const { paise, inward, saving, from, to, input } = amount;
  const pourWidth = paise > 0 ? Math.max(7, Math.min(40, 10 * Math.log10(paise / 100) - 12)) : 4;
  return (
    <Screen page="add" kind="stack" title={title} note={note}>
      <div className="columns">
        <div className="col main">
          {check}
          {types}
          <div style={{ position: 'relative', height: 196, flex: 'none', width: 390, alignSelf: 'center', margin: '0 -16px' }}>
            <svg width="390" height="196" viewBox="0 0 390 196" fill="none" strokeLinecap="round" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
              <path d={POUR} stroke="var(--shore)" style={{ strokeWidth: pourWidth + 10, transition: 'stroke-width .5s' }} />
              <path d={POUR} stroke="var(--water)" style={{ strokeWidth: pourWidth, transition: 'stroke-width .5s cubic-bezier(.3,1.6,.5,1)' }} />
              <path d={POUR} stroke="var(--foam)" strokeWidth="3" strokeDasharray="16 44" style={{ animation: `flow 1.6s linear infinite ${inward ? 'reverse' : 'normal'}` }} />
              <House x={40} y={92} />
              <House x={322} y={120} roof="#B8327A" />
              <Tree x={376} y={152} scale={0.8} delay={0.9} />
            </svg>
            <label style={{ position: 'absolute', left: 0, right: 0, top: 0, display: 'flex', justifyContent: 'center', alignItems: 'center', fontSize: 70, fontWeight: 800, lineHeight: 1, letterSpacing: -2 }}>
              ₹<input {...input} style={{ width: Math.min(300, Math.max(1, input.value.length) * 36 + 10), border: 0, borderBottom: '4px solid var(--line)', background: 'none', color: 'var(--ink)', font: 'inherit', letterSpacing: -2, padding: 0 }} />
            </label>
            <div style={{ position: 'absolute', left: 16, top: 140, maxWidth: 140, fontSize: 17, fontWeight: 800 }}>{from}</div>
            <div style={{ position: 'absolute', right: 16, top: 168, maxWidth: 170, textAlign: 'right', fontSize: 17, fontWeight: 800 }}>{to}</div>
            <div aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, width: 34, height: 26, offsetPath: `path('${saving ? POUR : 'M84 118C150 118 170 160 230 156'}')`, offsetRotate: '0deg', offsetDistance: saving ? '96%' : '8%', animation: saving ? `cross 1.1s cubic-bezier(.5,0,.3,1) ${inward ? 'reverse' : 'normal'} both` : 'none' }}>
              <Boat />
            </div>
          </div>
          {choices}
        </div>
        <div className="col form">{form}</div>
      </div>
    </Screen>
  );
}

export function SignIn({ children }) {
  const { wide, width, height } = useContext(Stage);
  // on a wide window the river stands beside the words
  const zoom = wide ? Math.min(height / 520, (width * 0.5) / 390) : 1;
  return (
    <div style={{ position: 'absolute', inset: 0, display: wide ? 'flex' : 'block', alignItems: 'center' }}>
      <div style={{ position: wide ? 'relative' : 'static', width: wide ? 390 : undefined, height: wide ? 520 : undefined, flex: 'none', zoom }}>
        <svg width="390" height="520" viewBox="0 0 390 520" fill="none" strokeLinecap="round" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
          <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="var(--shore)" strokeWidth="92" />
          <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="var(--water)" strokeWidth="76" />
          <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="var(--foam)" strokeWidth="3" strokeDasharray="16 44" style={{ animation: 'flow 2.2s linear infinite' }} />
          <House x={50} y={190} />
          <House x={270} y={240} roof="#B8327A" />
          <Tree x={320} y={130} delay={0.4} />
          <Tree x={90} y={350} scale={1.3} delay={1} />
        </svg>
        <div style={{ position: 'absolute', left: 124, top: 232 }}><Boat /></div>
      </div>
      <div className="signin">{children}</div>
    </div>
  );
}

export const Waiting = ({ children }) => (
  <div style={{ position: 'absolute', inset: 0, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', gap: 14, padding: 28, boxSizing: 'border-box', textAlign: 'center' }}>
    <div style={{ transform: 'scale(2)', marginBottom: 14 }}><Boat /></div>
    {children}
  </div>
);
