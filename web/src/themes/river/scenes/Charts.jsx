import { rupees } from '../../../data/calc.js';
import { useTheme } from '../../index.js';
import { Tree } from './drawings.jsx';

/** parts: [name, paise], at most six, biggest first. */
export function SpendingChart({ parts, total }) {
  const { words } = useTheme();
  if (!parts.length) {
    return (
      <div style={{ textAlign: 'center', padding: '12px 16px 0', fontWeight: 700 }}>
              {/* an empty river bed, with the boat resting on it */}
              <svg width="220" height="70" viewBox="0 0 220 70" fill="none" strokeLinecap="round" aria-hidden="true">
                <path d="M8 50C60 30 120 68 212 44" stroke="var(--bed)" strokeWidth="26" />
                <path d="M30 46l14 4M92 50l18 2M150 52l12-3" stroke="#C98A1B" strokeWidth="3" />
                <path d="M100 38h34l-6 10h-22z" fill="#FFF8E3" stroke="#17205C" strokeWidth="2.5" strokeLinejoin="round" />
                <path d="M117 38V14l15 20h-15" fill="#D8402B" stroke="#17205C" strokeWidth="2" strokeLinejoin="round" />
              </svg>
        <div>{words.nothingSpent}</div>
      </div>
    );
  }
  let y = 78;
  const streams = parts.map(([name, paise], i) => {
    const w = Math.max(3, (paise / total) * 120), at = y + w / 2, to = 23 + i * 46;
    y += w;
    const d = `M-12 ${at.toFixed(1)}C90 ${at.toFixed(1)} 80 ${to} 164 ${to}`;
    return { name, paise, top: i * 46, d, w: Math.min(w, 38) + 0.8, bank: Math.min(w, 38) + 9 };
  });
  return (
            <div style={{ position: 'relative', height: Math.max(streams.length * 46, 210), marginTop: 10 }}>
              <svg width="390" height="276" viewBox="0 0 390 276" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
                {streams.map((s) => <path key={`bank-${s.name}`} d={s.d} stroke="var(--bed)" strokeLinecap="round" strokeWidth={s.bank} />)}
                {streams.map((s, i) => (
                  <g key={s.name}>
                    <path d={s.d} stroke={i % 2 ? 'var(--chart-alt)' : 'var(--chart)'} strokeLinecap="round" strokeWidth={s.w} />
                    <path d={s.d} stroke="var(--foam)" strokeWidth="2.5" strokeDasharray="16 44" strokeLinecap="round" style={{ animation: `flow ${1.8 + i * 0.25}s linear infinite` }} />
                  </g>
                ))}
              </svg>
              {streams.map((s) => (
                <div key={s.name} style={{ position: 'absolute', left: 184, right: 14, top: s.top, height: 46, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                  <span style={{ fontSize: 14, fontWeight: 700, lineHeight: 1.1 }}>{s.name}</span>
                  <span style={{ fontSize: 17, fontWeight: 800 }}>{rupees(s.paise)}</span>
                </div>
              ))}
            </div>
  );
}

/** share: 0 to 1 of the biggest account. */
export const AccountBar = ({ share, index }) => (
<div aria-hidden="true" style={{ height: 18, borderRadius: 9, background: 'var(--bed)', padding: 3, boxSizing: 'border-box', marginTop: 4 }}>
                  <svg width="100%" height="12" style={{ display: 'block', width: `${Math.max(6, share * 100)}%`, borderRadius: 6, background: 'var(--chart)' }}>
                    <line x1="0" y1="6" x2="100%" y2="6" stroke="var(--foam)" strokeWidth="2.5" strokeDasharray="16 44" strokeLinecap="round" style={{ animation: `flow ${1.8 + index * 0.25}s linear infinite` }} />
                  </svg>
                </div>
);

/** One month in the orchard. share: 0 to 1 of the best month. */
export const Plant = ({ share, index }) => (
                <svg width="100%" height="70" viewBox="0 0 48 70" aria-hidden="true" style={{ display: 'block', overflow: 'visible' }}>
                  <ellipse cx="24" cy="63" rx="22" ry="5" fill="#C98A1B" />
                  {share > 0
                    ? <Tree x={24} y={62} scale={0.5 + Math.sqrt(share) * 0.75} delay={index * 0.3} />
                    : <path d="M24 62v-9m0 2q-8 0-9-7q8-1 9 7q1-8 9-7q-1 7-9 7" stroke="#1F6B3A" strokeWidth="2" fill="#3C9152" />}
                </svg>
);
