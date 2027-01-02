// The street's own building blocks: its pictures, the chalk board and the brass gauge.
import { Picture } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';

export const CHALK = '#F1EAD8';
export const YELLOW = '#EDB44B';

/** One of the theme's pictures, by name. */
export const Art = ({ name, ...props }) => <Picture src={useTheme().picture(name)} label={name} aria-hidden="true" {...props} />;

export const Back = ({ onClick }) => (
  <button type="button" onClick={onClick} aria-label="Back"><svg width="13" height="22" viewBox="0 0 14 22" fill="none" stroke="currentColor" strokeWidth="3.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M11 2L2 11l9 9" /></svg></button>
);

/** A slate in a wooden frame with brass corners. `hung` adds the two brass rods it hangs from. */
export const Board = ({ hung, className = '', children }) => (
  <section className={`board ${hung ? 'hung ' : ''}${className}`}>{children}</section>
);

/** A line drawn by hand: never quite straight. */
export function wobble(x, y, X, Y, far = 1.1) {
  const steps = Math.max(3, Math.floor(Math.hypot(X - x, Y - y) / 26));
  return `M${Array.from({ length: steps + 1 }, (_, i) => `${(x + ((X - x) * i) / steps + Math.sin(i * 2.3 + y) * far * 0.6).toFixed(1)} ${(y + ((Y - y) * i) / steps + Math.cos(i * 1.7 + x) * far * 0.7).toFixed(1)}`).join('L')}`;
}

/** A coin pile in chalk, `count` coins high. */
export const Pile = ({ x, y, count, width = 17, step = 8.5, colour = CHALK, delay = 0 }) => Array.from({ length: count }, (_, i) => (
  <ellipse key={i} cx={x + (i % 2)} cy={y - i * step} rx={width} ry={width * 0.3} fill="#141917" stroke={colour} strokeWidth="2.2" style={{ animationDelay: `${delay + i * 35}ms` }} />
));

/** The brass gauge. Our picture has no needle; the app draws it, so it can move. `share` is 0 to 1. */
export const Gauge = ({ size, share, children }) => (
  <div className="gauge" style={{ width: size, height: size }}>
    <Art name="gauge" />
    <svg viewBox="-100 -100 200 200" aria-hidden="true">
      <g className="needle" style={{ rotate: `${-120 + 240 * Math.max(0, Math.min(1, share))}deg` }}><path d="M-4 18L-2.400 -46 0 -60 2.400 -46 4 18Z" fill="#17130E" /></g>
      <circle r="8.500" fill="#B98433" stroke="#3B260B" strokeWidth="1.800" />
    </svg>
    {children}
  </div>
);
