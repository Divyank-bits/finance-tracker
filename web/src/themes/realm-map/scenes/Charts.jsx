import { rupees } from '../../../data/calc.js';
import { Moment } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';
import { INK, Tower } from './art.jsx';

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

/** A month's tower: as high as the money put away. The best month flies a flag. */
export const Plant = ({ share, index }) => (
  <svg width="100%" height="98" viewBox="-24 -92 48 98" aria-hidden="true" className="tower" style={{ animationDelay: `${index * 50}ms` }}>
    {share > 0
      ? <Tower width={22} height={12 + 56 * share} flag={share > 0.999} />
      : <path d="M-9 0h18M0 0v-9" stroke={INK} strokeWidth="1.8" strokeLinecap="round" />}
  </svg>
);
