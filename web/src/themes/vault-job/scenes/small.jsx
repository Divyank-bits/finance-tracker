import { rupees } from '../../../data/calc.js';
import { Art, Dial } from './art.jsx';

/** A wall of deposit boxes, one for each card. The chosen one is pulled out. */
export const CardRack = ({ cards, top, onPick }) => (
  <div className="box-wall">
    {cards.map((card, i) => (
      <button key={card.id} type="button" className={i === top ? 'box out' : 'box'} aria-pressed={i === top} onClick={() => onPick(i)}>
        <Art name={i === top ? 'box-open' : 'box-shut'} />
        <span className="box-tag"><span>{card.name}</span><b>{rupees(card.spent)}</b></span>
      </button>
    ))}
  </div>
);

/** Our printing press. The paper rolls out of it once, when a file is held here or read. */
export const ImportPicture = ({ open, files }) => (
  <div className={open ? 'press open' : 'press'} aria-hidden="true">
    <Art name="press-empty" />
    <Art name="press" className="press-paper" />
    <div className="press-files">{files.map((name) => <span key={name}>{name}</span>)}</div>
  </div>
);

/** The budget is a number on the dial. Drag across it, or use the arrow keys. */
export const BudgetGauge = ({ value, onChange, label }) => (
  <div className="budget-dial">
    <Dial size={132} turn={-value * 3.6} />
    <input type="range" min="1" max="100" value={Math.round(value)} onChange={(e) => onChange(Number(e.target.value))} aria-label={label} />
  </div>
);

export const AccountLevel = ({ share, paise }) => (
  <>
    <div className="level" aria-hidden="true"><i style={{ width: `${share * 100}%` }} /></div>
    <strong className="level-sum">{rupees(paise)}</strong>
  </>
);

/** Each loan is a case file. A pin holds it, and red string joins it to the next one. */
export const LoanMark = ({ paid }) => (
  <svg className={paid ? 'loan-pin paid' : 'loan-pin'} width="18" height="22" viewBox="0 0 18 22" aria-hidden="true">
    <ellipse cx="11" cy="14" rx="6" ry="5" fill="#000" opacity=".3" /><circle cx="8.500" cy="9" r="7" fill="#C4161C" /><circle cx="6.500" cy="6.500" r="2.300" fill="#FF9C94" />
  </svg>
);
