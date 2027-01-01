import { rupees } from '../../../data/calc.js';
import { Moment } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';
import { Leaves } from './art.jsx';

/** Plain bars: as long as the share of the biggest part. */
export function SpendingChart({ parts }) {
  const { words } = useTheme();
  if (!parts.length) return <div className="nothing" style={{ padding: '0 16px' }}><Moment name="nothing-found" /><p>{words.nothingSpent}</p></div>;
  return (
    <div className="bars">
      {parts.map(([name, paise], i) => (
        <div key={name}>
          <span>{name}</span>
          <div><i style={{ width: `${Math.max(1.5, (paise / parts[0][1]) * 100)}%`, animationDelay: `${i * 40}ms` }} /><b>{rupees(paise)}</b></div>
        </div>
      ))}
    </div>
  );
}

export const AccountBar = ({ share }) => <div className="account-bar" aria-hidden="true"><i style={{ width: `${Math.max(1.5, share * 100)}%` }} /></div>;

export const Plant = ({ share, index }) => (
  <svg width="100%" height="70" viewBox="0 0 48 70" aria-hidden="true" className="plant" style={{ animationDelay: `${index * 50}ms` }}>
    <path d="M-2 62q26 -6 52 0v6H-2Z" fill="#9CB36B" />
    {share > 0
      ? <Leaves x={24} y={62} size={16 + 26 * Math.sqrt(share)} seed={30 + index} />
      : <path d="M24 62v-9q-7 0 -7 -6 7 -1 7 6 0 -7 7 -7 0 7 -7 7" stroke="#2F6A47" strokeWidth="2" fill="#67A05B" />}
  </svg>
);
