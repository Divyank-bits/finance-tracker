// Everything the Realm Map draws. Names: ../../names.js
import { useContext } from 'react';
import { Stage } from '../../../ui/parts.jsx';
import { Art } from './art.jsx';
import './realm.css';

export { default as Home } from './Home.jsx';
export { DaySign, Entry, HistoryEnd } from './History.jsx';
export { AccountBar, Plant, SpendingChart } from './Charts.jsx';
export { AccountLevel, BudgetGauge, CardRack, ImportPicture, LoanMark } from './small.jsx';

// which part of the strip of map a phone sees, in percent from the left
const LOOK = { history: 89, charts: 13, cards: 50, import: 81, categories: 50, summary: 13, settings: 93, copy: 50 };

/** A strip of the map, the screen's name on a dark board, and the table below. */
export function Screen({ page, kind = '', title, note, onBack, children }) {
  return (
    <div className={`scroll realm ${page}-page`}>
      <header className="strip">
        <Art name={`strip-${page}`} className="strip-map" style={{ objectPosition: `${LOOK[page]}% 50%` }} />
        <div className="board title-board">
          {onBack && <button type="button" onClick={onBack} aria-label="Back"><svg width="13" height="22" viewBox="0 0 14 22" fill="none" stroke="currentColor" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M11 2L2 11l9 9" /></svg></button>}
          <h1>{title}</h1>
        </div>
        {note && <div className="strip-note">{note}</div>}
      </header>
      <div className={`${kind} ${page === 'history' ? 'ground' : 'wall'}`}>{children}</div>
    </div>
  );
}

export const Brand = ({ compact }) => (
  <>
    <svg width="40" height="40" viewBox="0 0 40 40" aria-hidden="true" stroke="#F0C66A" strokeWidth="2" strokeLinejoin="round" fill="#35200F">
      <path d="M3 37V15h4v4h4v-4h4v4M25 19v-4h4v4h4v-4h4v22Z" /><path d="M12 37V7h4v4h3V7h3v4h3V7h4v30Z" /><path d="M17 37v-8q3.5 -5 7 0v8" fill="#F0C66A" stroke="none" />
    </svg>
    {!compact && <span className="brand-name">Realm</span>}
  </>
);

/** Writing a decree. The quill signs it and the wax seal comes down when it is saved. */
export function Add({ title, note, check, types, amount, choices, form }) {
  const { wide } = useContext(Stage);
  const { from, to, input } = amount;
  const size = wide ? 78 : 56;
  const decree = (
    <div className={`decree${amount.saving ? ' saving' : ''}`}>
      <i className="rod" />
      <div className="decree-title"><h1>{title}</h1>{wide && <span>{note}</span>}</div>
      <label>
        <span className="decree-amount" style={{ fontSize: size }}>₹<input {...input} style={{ width: Math.min(wide ? 300 : 214, Math.max(1, input.value.length) * size * 0.55 + 8) }} /></span>
        <span className="decree-words">{from}{to ? ` → ${to}` : ''}</span>
      </label>
      <Art name="quill" className="quill" />
      <Art name="seal" className="decree-seal" />
      <i className="rod" />
    </div>
  );
  const fields = <div className="add-form">{check}<section className="card">{types}{choices}{form}</section></div>;
  if (wide) return <div className="scroll realm"><div className="wall add-wide">{decree}{fields}</div></div>;
  return <div className="scroll realm"><div className="wall add-phone">{decree}{fields}</div></div>;
}

// the gate in the two castle pictures: [width, height, middle, foot, size]
const GATES = { phone: [390, 844, 195, 536, 1.12], wide: [1280, 800, 640, 588, 1.5] };

/** The castle gate at dawn. */
function Gate({ waiting, children }) {
  const { wide, width, height } = useContext(Stage);
  const size = wide ? 'wide' : 'phone', [w, h, x, foot, z] = GATES[size];
  const scale = Math.max((wide ? width : 390) / w, height / h);
  const arch = `M${x - 33 * z} ${foot + 3}V${foot - 53 * z}a${33 * z} ${33 * z} 0 0 1 ${66 * z} 0V${foot + 3}Z`;
  return (
    <div className={`gate${waiting ? ' waiting' : ''}`}>
      <div className="gate-view" style={{ width: w, height: h, marginLeft: -w / 2, transform: `scale(${scale})` }}>
        <Art name={`gate-${size}`} width={w} height={h} />
        <svg width={w} height={h} aria-hidden="true">
          <radialGradient id="realm-torch"><stop stopColor="#FFC064" stopOpacity=".75" /><stop offset="1" stopColor="#FF7A1E" stopOpacity="0" /></radialGradient>
          <clipPath id="realm-arch"><path d={arch} /></clipPath>
          <g clipPath="url(#realm-arch)">
            <g className="bars-down" fill="#2A1A18">
              {[-3, -2, -1, 0, 1, 2, 3].map((i) => <path key={i} d={`M${x + i * 10 * z - 1.7 * z} ${foot - 90 * z}h${3.4 * z}v${50 * z}l${-1.7 * z} ${7 * z}l${-1.7 * z} ${-7 * z}Z`} />)}
              {[78, 66, 54].map((y) => <rect key={y} x={x - 34 * z} y={foot - y * z} width={68 * z} height={2.6 * z} />)}
            </g>
          </g>
          {[-44, 44].map((dx, i) => <circle key={dx} className="torch" cx={x + dx * z} cy={foot - 50 * z} r={40 * z} fill="url(#realm-torch)" style={{ animationDelay: `${-i * 0.8}s` }} />)}
        </svg>
      </div>
      <div className="board gate-board">{children}</div>
    </div>
  );
}
export const SignIn = ({ children }) => <Gate>{children}</Gate>;
export const Waiting = ({ children }) => <Gate waiting>{children}</Gate>;
