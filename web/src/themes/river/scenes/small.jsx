import { Suspense, lazy } from 'react';
import { rupees } from '../../../data/calc.js';
import Stack from '../../../reactbits/Stack.jsx';
import { SloshGauge } from '../../../ui/widgets.jsx';
import { useTheme } from '../../index.js';
import { Boat } from './drawings.jsx';

// only fetched when Import is opened
const Folder = lazy(() => import('../../../reactbits/Folder.jsx'));

const FACES = [['var(--ink)', 'var(--paper)'], ['var(--water)', 'var(--on-water)'], ['#D8402B', '#fff'], ['var(--paper)', 'var(--ink)']];

/** cards: { id, name, spent }. */
export const CardRack = ({ cards, onPick }) => (
            <div style={{ width: '100%', maxWidth: 290, height: 172, margin: '14px auto 6px', flex: 'none' }}>
              <Stack layout="fan" visible={3} spread={0.35} tilt={16} radius={18} sendToBackOnClick onChange={onPick}
                cards={cards.map(({ id, name, spent }, i) => {
                  const [background, color] = FACES[i % FACES.length];
                  return (
                    <div key={id} style={{ width: '100%', height: '100%', boxSizing: 'border-box', padding: 18, background, color, display: 'flex', flexDirection: 'column', justifyContent: 'space-between' }}>
                      <div style={{ fontSize: 20, fontWeight: 800 }}>{name}</div>
                      <svg width="38" height="28" viewBox="0 0 38 28" aria-hidden="true"><rect width="38" height="28" rx="6" fill="#F4B942" /><path d="M0 10H38M0 18H38M13 0V28" stroke="#17205C" strokeWidth="1.5" /></svg>
                      <div style={{ fontSize: 26, fontWeight: 800 }}>{rupees(spent)}</div>
                    </div>
                  );
                })}
              />
            </div>
);

export function ImportPicture({ open, files }) {
  const { colours } = useTheme();
  return (
              <Suspense fallback={null}>
                <Folder decorative size={0.75} open={open} onOpenChange={() => {}} items={files} color={colours.water} theme="light" draggable={false} zoomOnClick={false} closeOnOutsideClick={false} />
              </Suspense>
  );
}

/** value: 0 to 100. */
export function BudgetGauge({ value, onChange, label }) {
  const { colours } = useTheme();
  return (
          <div style={{ border: '4px solid var(--line)', borderRadius: 20, height: 170, flex: 'none' }}>
            <SloshGauge value={value} onChange={onChange} interactive width={112} height={170} radius={15} ticks={5} showValue={false} liquidColor={colours.water} glassColor={colours.paper} splash={0.5} aria-label={label} />
          </div>
  );
}

/** share: 0 to 1 of the account that spent the most this month. */
export const AccountLevel = ({ share }) => (
              <svg width="194" height="22" viewBox="0 0 194 22" fill="none" strokeLinecap="round" aria-hidden="true">
                <path d="M6 11C40 2 60 20 97 11C134 2 154 20 188 11" stroke="var(--water)" strokeWidth={4 + 12 * share} />
                <path d="M6 11C40 2 60 20 97 11C134 2 154 20 188 11" stroke="var(--foam)" strokeWidth="2" strokeDasharray="12 22" style={{ animation: 'flow34 1.4s linear infinite' }} />
              </svg>
);

export const LoanMark = ({ paid }) => (
              <div style={{ flex: 'none', position: 'relative', width: 64, height: 42, borderRadius: 12, background: 'var(--water)', overflow: 'hidden' }}>
                <div style={{ position: 'absolute', left: paid ? 4 : 28, top: 5, animation: paid ? 'none' : 'away 3s ease-in-out infinite alternate' }}><Boat /></div>
              </div>
);
