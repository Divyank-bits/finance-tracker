// The realm's own building blocks: candles, flags, towers and the roughly torn paper behind the map.
import { Picture } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';

export const INK = '#3A2616';
const r1 = (v) => Math.round(v * 10) / 10;

/** One of the theme's pictures, by name. */
export const Art = ({ name, ...props }) => <Picture src={useTheme().picture(name)} label={name} aria-hidden="true" {...props} />;

/** A candle on a brass dish. Its foot is at 0, 0. `burn` 0 is a stub that has gone out. */
export function Candle({ width: w, height: h, lit, delay = 0 }) {
  const z = w / 13;
  return (
    <g>
      {lit && <circle className="glow" cx="0" cy={-h - 10 * z} r={w * 3} fill="url(#realm-glow)" style={{ animationDelay: `${delay}s` }} />}
      <ellipse rx={w * 0.95} ry={w * 0.34} fill="#6E4D1C" stroke="#1C100A" strokeWidth=".8" />
      <ellipse cy="-1.5" rx={w * 0.9} ry={w * 0.3} fill="#B98A38" />
      <path d={`M${-w / 2} -1V${r1(-h)}Q0 ${r1(-h - 4)} ${w / 2} ${r1(-h + 1)}V-1Q0 3 ${-w / 2} -1Z`} fill="url(#realm-wax)" />
      <path d={`M${r1(w * 0.3)} ${r1(-h + 1)}v${r1(h * 0.45)}`} stroke="#FBEFCB" strokeWidth={r1(w * 0.22)} strokeLinecap="round" />
      <path d={`M0 ${r1(-h - 1)}v-4`} stroke="#1C100A" strokeWidth="1.3" />
      {lit ? (
        <g transform={`translate(0 ${r1(-h - 3)}) scale(${r1(z * 10) / 10})`}>
          <g className="flame" style={{ animationDelay: `${delay}s` }}>
            <path d="M0 -19C7 -8 5 1 0 1S-7 -8 0 -19Z" fill="#F08A24" />
            <path d="M0 -14C5 -6 3.6 .6 0 .6S-5 -6 0 -14Z" fill="#FFC94D" />
            <path d="M0 -8.5C3 -3.6 2 .4 0 .4S-3 -3.6 0 -8.5Z" fill="#FFF6CF" />
          </g>
        </g>
      ) : <path className="smoke" d={`M0 ${r1(-h - 7)}q-5 -7 0 -12t0 -11`} fill="none" stroke="#D6CCBE" strokeOpacity=".45" strokeWidth="1.5" strokeLinecap="round" />}
    </g>
  );
}

export const CandlePaint = () => (
  <defs>
    <linearGradient id="realm-wax"><stop stopColor="#F7E7BE" /><stop offset=".5" stopColor="#E6CD98" /><stop offset="1" stopColor="#9C7B4A" /></linearGradient>
    <radialGradient id="realm-glow"><stop stopColor="#FFBA54" stopOpacity=".55" /><stop offset="1" stopColor="#FF781E" stopOpacity="0" /></radialGradient>
  </defs>
);

// our own flags: plain shapes only
const ARMS = [
  ['#A2362A', <path key="a" d="M0 0h5l12 8v3h-5L0 3Z" fill="#F1DFB4" />],
  ['#3C6291', <path key="b" d="M0 9l7.5 -5.5L15 9v3L7.5 6.5 0 12Z" fill="#F1DFB4" />],
  ['#3F7348', <path key="c" d="M0 2h17v2.2H0ZM0 6.6h17v2.2H0Z" fill="#F1DFB4" />],
  ['#C4952F', <circle key="d" cx="7" cy="5.5" r="2.8" fill="#3A2616" />],
];
export const FLAGS = ARMS.map(([colour]) => colour);

/** A flag on its pole; the pole's foot is at the bottom left. */
export function Flag({ arms, size = 1, style }) {
  const [colour, shape] = ARMS[arms % 4];
  return (
    <svg className="realm-flag" width={22 * size} height={24 * size} viewBox="-2 -3 22 24" aria-hidden="true" style={style}>
      <path d="M0 21V-2" stroke="#1C100A" strokeWidth="1.5" />
      <g className="cloth" style={{ animationDelay: `${-arms * 0.9}s` }}>
        <clipPath id={`realm-cloth-${arms}`}><path d="M0 0H17L13 5.5L17 11H0Z" /></clipPath>
        <g clipPath={`url(#realm-cloth-${arms})`}><path d="M0 0H17V11H0Z" fill={colour} />{shape}</g>
        <path d="M0 0H17L13 5.5L17 11H0Z" fill="none" stroke="#1C100A" strokeWidth="1.1" strokeLinejoin="round" />
      </g>
    </svg>
  );
}

/** A stone tower `h` high, its foot at 0, 0. */
export function Tower({ width: w, height: h, flag }) {
  const o = w * 0.17, u = (w + 2 * o) / 5, left = -w / 2 - o, top = -h;
  const marks = [];
  for (let y = 7; y < h - 12; y += 8) marks.push(`M${r1(w * 0.12)} ${-y}h${r1(w * 0.3)}`);
  return (
    <g stroke={INK} strokeWidth="1.5" strokeLinejoin="round">
      <ellipse cy="1" rx={w * 0.95} ry="4" fill="#DCC594" stroke="none" />
      {flag && <><path d={`M0 ${top}v-20`} /><path d={`M0 ${top - 20}h14l-4 4.5 4 4.5H0Z`} fill="#8E2A22" /></>}
      <path d={`M${-w / 2} 0V${top + 9}H${w / 2}V0Z`} fill="#EFE1C0" />
      <path d={`M${r1(w * 0.08)} 0V${top + 9}H${w / 2}V0Z`} fill="#BFA673" stroke="none" opacity=".55" />
      <path d={marks.join('')} strokeWidth=".9" />
      <path d={`M${r1(left)} ${top + 10}V${top}h${r1(u)}v4h${r1(u)}v-4h${r1(u)}v4h${r1(u)}v-4h${r1(u)}V${top + 10}Z`} fill="#F4E8CC" />
    </g>
  );
}
