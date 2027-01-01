import { useContext } from 'react';
import { rupees } from '../../../data/calc.js';
import Stack from '../../../reactbits/Stack.jsx';
import { Stage } from '../../../ui/parts.jsx';
import { Art, Candle, CandlePaint, INK } from './art.jsx';

/** A sealed letter with one card's name and what it has spent. */
const Letter = ({ name, spent }) => (
  <div className="letter">
    <svg viewBox="0 0 290 160" preserveAspectRatio="none" aria-hidden="true" stroke={INK} strokeLinejoin="round">
      <path d="M2 2H288V158H2Z" fill="#EEDCB2" strokeWidth="1.8" />
      <path d="M2 158L112 74M288 158L178 74" stroke="#8A6B42" strokeWidth="1.2" />
      <path d="M2 2L145 98L288 2Z" fill="#D9C08A" stroke="none" />
      <path d="M2 2L145 92L288 2Z" fill="#F8EDD0" strokeWidth="1.5" />
    </svg>
    <Art name="seal" className="letter-seal" />
    <span>{name}</span>
    <b>{rupees(spent)}</b>
  </div>
);

/** On a phone the letters are a pile to swipe; with more room they lie side by side. */
export function CardRack({ cards, top, onPick }) {
  const { wide } = useContext(Stage);
  if (wide) {
    return (
      <div className="letter-row">
        {cards.map((card, i) => <button key={card.id} type="button" aria-pressed={i === top} onClick={() => onPick(i)}><Letter {...card} /></button>)}
      </div>
    );
  }
  return (
    <div className="letter-pile">
      <Stack layout="fan" visible={3} spread={0.35} tilt={10} radius={0} sendToBackOnClick onChange={onPick} cards={cards.map((card) => <Letter key={card.id} {...card} />)} />
    </div>
  );
}

/** The raven beside the scrolls it can carry. It bows and the scrolls slide over while a file is held here or read. */
export const ImportPicture = ({ open, files }) => (
  <div className={`raven-post${open ? ' open' : ''}`} aria-hidden="true">
    {files.slice(0, 2).map((name) => (
      <svg key={name} width="66" height="96" viewBox="-7 -6 74 106">
        <path d="M0 0H60V94H0Z" fill="#FFF9E8" stroke={INK} strokeWidth="1.5" />
        <text x="30" y="30" textAnchor="middle" fontSize="15.5" fontWeight="800" fill="#2E1D10">{name.replace(/ .*/, '')}</text>
        <path d="M9 44h40M9 54h42M9 64h36M9 74h40" stroke="#A88C5C" strokeWidth="1.5" />
        <path d="M-5 -5H65V6H-5ZM-5 88H65V99H-5Z" fill="#E6CD98" stroke={INK} strokeWidth="1.5" />
      </svg>
    ))}
    <div className="perch"><Art name="raven" width="126" /><i /></div>
  </div>
);

/** The budget is one tall candle. Drag it, or use the arrow keys. */
export function BudgetGauge({ value, onChange, label }) {
  const marks = Array.from({ length: 11 }, (_, i) => `M76 ${158 - i * 11}h${i % 5 ? 7 : 13}`).join('');
  return (
    <div className="niche">
      <svg width="108" height="172" viewBox="0 0 108 172" aria-hidden="true">
        <CandlePaint />
        <path d={marks} stroke="#D9B66A" strokeWidth="1.8" />
        <g transform="translate(44 158)"><Candle width={26} height={6 + value * 1.04} lit={value > 0} /></g>
      </svg>
      <input type="range" min="1" max="100" value={Math.round(value)} onChange={(e) => onChange(Number(e.target.value))} aria-label={label} />
    </div>
  );
}

export const AccountLevel = ({ share, paise }) => (
  <>
    <div className="level" aria-hidden="true"><i style={{ width: `${share * 100}%` }} /></div>
    <strong style={{ flex: 'none', minWidth: 66, fontSize: 17, textAlign: 'right' }}>{rupees(paise)}</strong>
  </>
);

/** The wax seal is broken when the debt is paid. */
export const LoanMark = ({ paid }) => <Art name={paid ? 'seal-broken' : 'seal'} width="40" style={{ flex: 'none', alignSelf: 'flex-start' }} />;
