// Everything Smoke & Brass draws. Names: ../../names.js
import { useContext } from 'react';
import { rupees } from '../../../data/calc.js';
import { Stage } from '../../../ui/parts.jsx';
import { Art, Back, Board, CHALK, Pile, YELLOW, wobble } from './art.jsx';
import './smoke.css';

export { default as Home } from './Home.jsx';
export { AccountBar, DaySign, Entry, HistoryEnd, Plant, SpendingChart } from './book.jsx';
export { AccountLevel, BudgetGauge, CardRack, ImportPicture, LoanMark } from './small.jsx';

// which part of the street each page looks at, in percent: on a phone, on a computer
const LOOK = { history: [30, 50], charts: [34, 50], cards: [20, 50], import: [30, 50], categories: [22, 50], summary: [4, 50], settings: [26, 50], copy: [4, 50] };

export function Screen({ page, kind = '', title, note, onBack, children }) {
  const { wide } = useContext(Stage);
  const x = LOOK[page][wide ? 1 : 0];
  return (
    <div className={`scroll room ${page}-page`}>
      <header className="strip">
        <Art name="strip" className="strip-street" style={{ left: `${x}%`, transform: `translate(${-x}%, -50%)` }} />
        <div className="name-plate">{onBack && <Back onClick={onBack} />}<h1>{title}</h1></div>
        {note && <span className="strip-note">{note}</span>}
      </header>
      <div className={`${kind} inside`}>{children}</div>
    </div>
  );
}

export const Brand = ({ compact }) => (compact
  ? <svg width="46" height="52" viewBox="0 0 46 52" fill="none" stroke="#E8B557" strokeWidth="2.600" strokeLinejoin="round" strokeLinecap="round" aria-hidden="true"><path d="M23 3v4M11 16l12 -9 12 9zM13 16l4 20h12l4 -20M17 36h12v5H17zM23 41v9" /><ellipse cx="23" cy="26" rx="3.500" ry="5.500" fill="#E8B557" /></svg>
  : <span className="brand-name">Smoke<br />&amp; Brass</span>);

/** The chalk writes the amount, then the brass stamp comes down on the page. */
const Stamped = ({ paise, words }) => (
  <div className="stamped" role="status">
    <div className="desk" aria-hidden="true">
      <Art name="desk" />
      <svg viewBox="0 0 780 860"><g className="stamp-ring" fill="none" stroke="#B3261A"><ellipse rx="97" ry="62" strokeWidth="9" /><ellipse rx="79" ry="49" strokeWidth="4" /></g></svg>
      <Art name="stamp" className="stamp" />
    </div>
    <div className="stamped-words"><strong>Written down</strong><b>{rupees(paise)}</b><span>{words}</span></div>
  </div>
);

export function Add({ title, note, check, types, amount, choices, form }) {
  const { wide } = useContext(Stage);
  const { from, to, inward, input } = amount;
  const W = wide ? 400 : 314;
  const length = Math.max(1, input.value.length);
  const size = Math.min(wide ? 84 : 56, Math.floor(W / ((length + 1.9) * 0.655)));
  const words = `${from}${to ? ` → ${to}` : ''}`;
  return (
    <>
      <div className="scroll room">
        <div className="add-room">
          <Board className="add-board">
            <div className="add-head"><h1>{title}</h1><span>{note}</span></div>
            <label>
              <span className="add-amount" style={{ fontSize: size }}>{inward ? '+' : '−'}₹<input {...input} style={{ width: length * size * 0.68 + 8 }} /></span>
            </label>
            {/* drawn once, when the first digit is written */}
            <svg className={input.value ? 'line written' : 'line'} viewBox={`0 0 ${W} 15`} aria-hidden="true" fill="none" stroke={YELLOW} strokeLinecap="round">
              <path pathLength="1" d={wobble(3, 6, W - 4, 4)} strokeWidth="4" /><path pathLength="1" d={wobble(W * 0.3, 12, W - 18, 11)} strokeWidth="2.200" />
            </svg>
            <span className="add-words">{words}</span>
            {wide && (
              <svg className="chalk coins" viewBox="0 0 390 150" aria-hidden="true">
                <Pile x={70} y={132} count={5} width={27} step={12} /><Pile x={140} y={132} count={8} width={27} step={12} colour={YELLOW} /><Pile x={210} y={132} count={3} width={27} step={12} /><Pile x={280} y={132} count={6} width={27} step={12} />
                <path d={wobble(20, 146, 350, 146)} stroke={CHALK} strokeWidth="2.400" fill="none" />
              </svg>
            )}
          </Board>
          <div className="add-form">{check}<section className="card">{types}{choices}{form}</section></div>
        </div>
      </div>
      {amount.saving && <Stamped paise={amount.paise} words={words} />}
    </>
  );
}

// how wide and high each picture of the street is
const GATES = { 'gate-phone': [390, 844], 'gate-wide': [1280, 800], 'phone-0': [390, 746], 'wide-0': [1080, 800] };

/** The street from its end. It is dark while the app opens; Home lights the lamps. */
function Gate({ dark, children }) {
  const { wide, width, height } = useContext(Stage);
  const name = dark ? (wide ? 'wide-0' : 'phone-0') : (wide ? 'gate-wide' : 'gate-phone');
  const [w, h] = GATES[name], W = wide ? width : 390, scale = Math.max(W / w, height / h);
  return (
    <div className={`gate${W / height > 1.25 ? ' side' : ''}`}>
      <Art name={name} style={{ width: w * scale, height: h * scale, left: (W - w * scale) / 2, top: (height - h * scale) * (dark ? 0 : 0.5) }} />
      <Board className="gate-board">{children}</Board>
    </div>
  );
}
export const SignIn = ({ children }) => <Gate>{children}</Gate>;
export const Waiting = ({ children }) => <Gate dark>{children}</Gate>;
