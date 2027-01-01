// The secret plan: white lines on a blueprint, for History and Charts.
import { rupees } from '../../../data/calc.js';
import { Moment } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';

const LINE = '#EAF2FB';

/** A day is a marked point on the way through the plan. */
export const DaySign = ({ name, first, delay }) => (
  <div className={`day${first ? ' first' : ''}`} style={{ animationDelay: delay }}>
    <svg width="62" height="50" aria-hidden="true"><circle cx="31" cy="26" r="11" fill="#123A70" stroke={LINE} strokeWidth="2.5" /><circle cx="31" cy="26" r="4" fill="#E3262C" /></svg>
    <h2>{name}</h2>
  </div>
);

export const Entry = ({ inward, delay, children }) => (
  <div className={`stop${inward ? ' in' : ''}`} style={{ animationDelay: delay }}><div className="slip">{children}</div></div>
);

export const HistoryEnd = () => (
  <div className="plan-end">
    <svg width="62" height="60" aria-hidden="true" fill="none" stroke={LINE} strokeWidth="2.5"><path d="M11 30H51V54H11Z" fill="#123A70" /><path d="M18 36l12 12M30 36L18 48" stroke="#FF8E84" strokeWidth="3" /><path d="M38 36v12M45 36v12" /></svg>
    <p><strong>End of the plan.</strong> That is every entry here.</p>
  </div>
);

/** White bars, as long as the share of the biggest part. Gold marks the biggest. */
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
          <div className={i ? '' : 'top'}><i style={{ width: `${Math.max(1.5, (paise / parts[0][1]) * 100)}%`, animationDelay: `${i * 40}ms` }} /><b>{rupees(paise)}</b></div>
        </div>
      ))}
    </div>
  );
}

export const AccountBar = ({ share, index }) => <div className={`account-bar${index ? '' : ' top'}`} aria-hidden="true"><i style={{ width: `${Math.max(1.5, share * 100)}%` }} /></div>;

/** A month's gold: up to eight bars, one on top of the other. The chosen month is real gold, the others are only drawn. */
export const Plant = ({ share, index }) => {
  const bars = share > 0 ? Math.max(1, Math.round(share * 8)) : 0;
  return (
    <svg className="gold-bars" width="100%" height="98" viewBox="-24 -92 48 98" aria-hidden="true">
      {Array.from({ length: bars }, (_, i) => <path key={i} d={`M-18 ${-i * 10.5}h36l-4 -8.500h-28z`} fill="#153F78" stroke={LINE} strokeWidth="1.7" strokeLinejoin="round" style={{ animationDelay: `${index * 40 + i * 35}ms` }} />)}
      {!bars && <path d="M-16 0h32" stroke={LINE} strokeWidth="2" strokeDasharray="4 4" />}
    </svg>
  );
};
