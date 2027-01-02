// The bookmaker's ledger (History) and the chalk boards (Charts).
import { rupees } from '../../../data/calc.js';
import { Moment } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';
import { CHALK, Pile, wobble } from './art.jsx';

/** A day is a brass tab on the edge of the page. */
export const DaySign = ({ name, delay }) => <div className="day" style={{ animationDelay: delay }}><h2>{name}</h2></div>;

export const Entry = ({ delay, children }) => <div className="entry" style={{ animationDelay: delay }}>{children}</div>;

export const HistoryEnd = () => <p className="book-end"><strong>End of the page.</strong> That is every entry here.</p>;

/** Chalk bars, as long as the share of the biggest part. Yellow chalk marks the biggest. */
export function SpendingChart({ parts }) {
  const { words } = useTheme();
  if (!parts.length) return <div className="nothing"><Moment name="nothing-found" /><p>{words.nothingSpent}</p></div>;
  // room for the longest sum beside the longest bar
  const room = Math.max(...parts.map(([, paise]) => rupees(paise).length)) * 9.6 + 8;
  return (
    <div className="bars" style={{ '--room': `${room}px` }}>
      {parts.map(([name, paise], i) => (
        <div key={name}>
          <span>{name}</span>
          <div className={i ? '' : 'top'}><i style={{ width: `${Math.max(3, (paise / parts[0][1]) * 100)}%`, animationDelay: `${i * 40}ms` }} /><b>{rupees(paise)}</b></div>
        </div>
      ))}
    </div>
  );
}

export const AccountBar = ({ share, index }) => <div className={`account-bar${index ? '' : ' top'}`} aria-hidden="true"><i style={{ width: `${Math.max(3, share * 100)}%` }} /></div>;

/** A month's coins: a pile of up to eight. */
export const Plant = ({ share, index }) => {
  const coins = share > 0 ? Math.max(1, Math.round(share * 8)) : 0;
  return (
    <svg className="chalk pile" width="100%" height="88" viewBox="-24 -80 48 88" aria-hidden="true">
      <Pile x={0} y={0} count={coins} delay={index * 40} />
      {!coins && <path d={wobble(-16, 0, 16, 0, 0.6)} stroke={CHALK} strokeWidth="2.200" fill="none" />}
    </svg>
  );
};
