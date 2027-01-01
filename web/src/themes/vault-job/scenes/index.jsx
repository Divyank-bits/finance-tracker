// Everything The Vault Job draws. Names: ../../names.js
import { useContext, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import { Stage } from '../../../ui/parts.jsx';
import { Art, Back, Dial } from './art.jsx';
import './vault.css';

export { default as Home } from './Home.jsx';
export { AccountBar, DaySign, Entry, HistoryEnd, Plant, SpendingChart } from './Plan.jsx';
export { AccountLevel, BudgetGauge, CardRack, ImportPicture, LoanMark } from './small.jsx';

// which part of the wall a phone sees, in percent from the left
const LOOK = { cards: 92, import: 8, categories: 78, summary: 62, settings: 30, copy: 55 };

/** The secret plan is a blueprint (History and Charts). Every other screen is a room in the vault. */
export function Screen({ page, kind = '', title, note, onBack, children }) {
  const plan = page === 'history' || page === 'charts';
  return (
    <div className={`scroll ${plan ? 'plan' : 'room'} ${page}-page`}>
      {plan ? (
        <header className="plan-head"><h1>{title}</h1>{note && <span>{note}</span>}</header>
      ) : (
        <header className="strip">
          <Art name={`strip-${page}`} className="strip-wall" style={{ objectPosition: `${LOOK[page]}% 50%` }} />
          <div className="title-plate">{onBack && <Back onClick={onBack} />}<h1>{title}</h1></div>
          {note && <span className="strip-note">{note}</span>}
        </header>
      )}
      <div className={`${kind} inside`}>{children}</div>
    </div>
  );
}

export const Brand = ({ compact }) => (compact ? <Dial size={56} /> : <span className="brand-name">The Vault Job</span>);

/** The dial spins and locks over the whole screen while the entry is being saved. */
const Locked = ({ paise, words }) => (
  <div className="locked" role="status">
    <Dial size={290} turn={-128} className="spin" />
    <div className="locked-words">
      <strong>Locked in</strong>
      <b>{rupees(paise)}</b>
      <span>{words}</span>
    </div>
  </div>
);

/** Packing the bag: what goes out, or comes in, and where. */
export function Add({ title, note, check, types, amount, choices, form }) {
  const { wide } = useContext(Stage);
  const { from, to, input } = amount;
  const size = wide ? 62 : 46;
  const words = `${from}${to ? ` → ${to}` : ''}`;
  return (
    <>
      <div className="scroll room">
        <div className="add-room">
          <div className="bag">
            <Art name="bag" className="bag-picture" />
            <div className="bag-top">
              <div className="bag-title"><h1>{title}</h1><span>{note}</span></div>
              <label>
                <span className="bag-amount" style={{ fontSize: size }}>₹<input {...input} style={{ width: Math.min(wide ? 330 : 236, Math.max(1, input.value.length) * size * 0.6 + 8) }} /></span>
                <span className="bag-words">{words}</span>
              </label>
            </div>
          </div>
          <div className="add-form">{check}<section className="card">{types}{choices}{form}</section></div>
        </div>
      </div>
      {amount.saving && <Locked paise={amount.paise} words={words} />}
    </>
  );
}

// the door in the two gate pictures: size of the picture, the middle of the dial, and how wide the hand wheel is
const GATES = { phone: [390, 844, 194.3, 324.4, 168], wide: [1280, 800, 429.8, 389.5, 288] };

/** The shut vault door. Its wheel turns when you sign in, and slowly while you wait. */
function Gate({ waiting, children }) {
  const { wide, width, height } = useContext(Stage);
  const [turning, setTurning] = useState(false);
  const size = wide ? 'wide' : 'phone', [w, h, x, y, wheel] = GATES[size];
  const W = wide ? width : 390;
  const scale = Math.max(W / w, height / h);
  const side = W / height > 1.25; // room for the plate beside the door
  const left = side || !wide ? (W - w * scale) * (wide ? 0 : 0.5) : Math.min(0, Math.max(W - w * scale, W / 2 - x * scale));
  return (
    <div className={`gate${side ? ' side' : ''}${waiting ? ' waiting' : ''}${turning ? ' turning' : ''}`}
      onClick={(e) => { if (e.target.closest('.button')) setTurning(true); }} onAnimationEnd={(e) => { if (e.animationName === 'vault-job-wheel') setTurning(false); }}>
      <div className="gate-view" style={{ width: w * scale, height: h * scale, left }}>
        <Art name={`gate-${size}`} />
        <div className="wheel" style={{ left: (x - wheel / 2) * scale, top: (y - wheel / 2) * scale, width: wheel * scale, height: wheel * scale }}>
          <Art name={`gate-${size}`} style={{ left: -(x - wheel / 2) * scale, top: -(y - wheel / 2) * scale, width: w * scale, height: h * scale, transformOrigin: `${x * scale}px ${y * scale}px` }} />
        </div>
      </div>
      <div className="plate gate-plate">{children}</div>
    </div>
  );
}
export const SignIn = ({ children }) => <Gate>{children}</Gate>;
export const Waiting = ({ children }) => <Gate waiting>{children}</Gate>;
