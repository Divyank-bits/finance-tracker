import { rupees } from '../../../data/calc.js';
import { Art, Gauge } from './art.jsx';

/** A row of iron safes, one for each card. The chosen one is open. */
export const CardRack = ({ cards, top, onPick }) => (
  <div className="safes">
    {cards.map((card, i) => (
      <button key={card.id} type="button" className={i === top ? 'safe open' : 'safe'} aria-pressed={i === top} onClick={() => onPick(i)}>
        <Art name={i === top ? 'safe-open' : 'safe-shut'} />
        <span className="safe-tag"><span>{card.name}</span><b>{rupees(card.spent)}</b></span>
      </button>
    ))}
  </div>
);

/** The letter box. The statement comes through it once, when a file is held here or read. */
export const ImportPicture = ({ open, files }) => (
  <div className={open ? 'letter open' : 'letter'} aria-hidden="true">
    <Art name="letter-box" />
    <Art name="letter" className="letter-in" />
    <div className="letter-files">{files.map((name) => <span key={name}>{name}</span>)}</div>
  </div>
);

/** The budget is where the needle points. Drag across the gauge, or use the arrow keys. */
export const BudgetGauge = ({ value, onChange, label }) => (
  <div className="budget-gauge">
    <Gauge size={136} share={value / 100} />
    <input type="range" min="1" max="100" value={Math.round(value)} onChange={(e) => onChange(Number(e.target.value))} aria-label={label} />
  </div>
);

export const AccountLevel = ({ share, paise }) => (
  <>
    <div className="level" aria-hidden="true"><i style={{ width: `${share * 100}%` }} /></div>
    <strong className="level-sum">{rupees(paise)}</strong>
  </>
);

/** Each loan is a slip on the brass spike. */
export const LoanMark = ({ paid }) => <span className={paid ? 'iou paid' : 'iou'} aria-hidden="true">IOU</span>;
