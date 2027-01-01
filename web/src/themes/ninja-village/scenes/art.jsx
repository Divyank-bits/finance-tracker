// The village's own building blocks: tiled roofs, wooden signs, eaves and trees.
import { useLayoutEffect, useRef, useState } from 'react';
import { Picture } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';

const TILES = { red: ['#B9472B', '#D9694A', '#7C2A18'], gold: ['#D08A35', '#EBB05C', '#8A5217'], blue: ['#47779B', '#74A3C2', '#274A66'], green: ['#4C7F57', '#77A97D', '#2A4F36'] };
export const COLOURS = ['red', 'blue', 'gold', 'green'];
const r1 = (v) => Math.round(v * 10) / 10;

/** The same "random" numbers every time, so a drawing never jumps when it is drawn again. */
export function steady(seed) {
  let s = seed;
  return () => {
    s = (s + 0x6D2B79F5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** A tiled roof standing on the top edge of a box `width` wide. */
export function Roof({ width: w, height: rh, colour }) {
  const [base, light, dark] = TILES[colour];
  const over = Math.min(14, w * 0.05);
  const left = -over, right = w + over, span = right - left, eave = 4, top = 6 - rh;
  const count = Math.max(6, Math.round(span / (rh * 0.5))), r = span / count / 2;
  return (
    <svg aria-hidden="true" width={r1(span + 6)} height={r1(rh + r + 12)} viewBox={`${r1(left - 3)} ${r1(-rh - 2)} ${r1(span + 6)} ${r1(rh + r + 12)}`} style={{ position: 'absolute', left: left - 3, top: -rh - 2, overflow: 'visible', pointerEvents: 'none' }}>
      <path d={`M${left} ${eave}Q6 ${-rh * 0.35} 12 ${top}H${w - 12}Q${w - 6} ${-rh * 0.35} ${right} ${eave}Z`} fill={base} stroke={dark} strokeWidth="2.2" strokeLinejoin="round" />
      {Array.from({ length: count - 1 }, (_, n) => {
        const t = (n + 1) / count, a = left + span * t, c = 12 + (w - 24) * t, odd = (n + 1) % 2;
        return <path key={n} d={`M${r1(a)} ${eave}Q${r1((a + c) / 2 + (c - a) * 0.2)} ${r1(-rh * 0.35)} ${r1(c)} ${top}`} stroke={odd ? dark : light} strokeWidth={odd ? 1.6 : 2.4} fill="none" opacity=".85" />;
      })}
      <g fill={light} stroke={dark} strokeWidth="1.6">{Array.from({ length: count }, (_, n) => <circle key={n} cx={r1(left + r * (2 * n + 1))} cy={eave + 1} r={r1(r * 0.92)} />)}</g>
      <rect x="6" y={top - 5} width={w - 12} height="9" rx="4" fill={light} stroke={dark} strokeWidth="2" />
    </svg>
  );
}

/** A notice board with its own tiled roof. The roof stands above the box, so leave `roof` px of room. */
export function Sign({ colour = 'red', roof = 30, post = 0, className = '', children, ...props }) {
  const box = useRef(null);
  const [width, setWidth] = useState(0);
  useLayoutEffect(() => {
    const measure = () => setWidth(box.current.offsetWidth);
    measure();
    const watch = new ResizeObserver(measure);
    watch.observe(box.current);
    return () => watch.disconnect();
  }, []);
  return (
    <div {...props} ref={box} className={`sign ${className}`}>
      {post > 0 && <i className="sign-post" style={{ height: post }} />}
      <div className="sign-paper">{children}</div>
      {width > 0 && <Roof width={width} height={roof} colour={colour} />}
    </div>
  );
}

const uri = (svg) => `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;

/** The edge of a roof, as wide as the screen. */
export function Eaves({ colour }) {
  const [base, light, dark] = TILES[colour];
  const tile = `<svg xmlns="http://www.w3.org/2000/svg" width="26" height="42"><path d="M0 8h26v26H0z" fill="${base}"/><path d="M0 8v26M26 8v26" stroke="${light}" stroke-width="2.4"/><path d="M13 8v26" stroke="${dark}" stroke-width="1.6"/><path d="M0 3.5h26v8H0z" fill="${light}"/><path d="M0 3.5h26M0 11.5h26" stroke="${dark}" stroke-width="1.6"/><g fill="${light}" stroke="${dark}" stroke-width="1.5"><circle cx="6.5" cy="34" r="6.2"/><circle cx="19.5" cy="34" r="6.2"/></g></svg>`;
  return <div className="eaves" aria-hidden="true" style={{ backgroundImage: uri(tile) }} />;
}

/**
 * A picture `width` wide that always fills its box. x and y say which part shows: 0 is the left or top end, 1 the other.
 * If the file is missing, a labelled box fills the same place.
 */
export function View({ slot, width, x, y }) {
  return (
    <Picture src={useTheme().picture(slot)} label={`Picture: ${slot}`} className="village-view"
      style={{ width, left: `${x * 100}%`, top: `${y * 100}%`, transform: `translate(${-x * 100}%, ${-y * 100}%)` }} />
  );
}

/** A round green tree `size` high, standing on x, y. */
export function Leaves({ x, y, size, seed }) {
  const random = steady(seed);
  const w = size * 0.95, cy = y - 12 - size * 0.16;
  const puffs = Array.from({ length: 5 }, (_, i) => {
    const t = (i + 0.5) / 5;
    return [x - w / 2 + w * t, cy - Math.sin(t * Math.PI) * size * 0.45 * (0.6 + random() * 0.5), size * (0.24 + random() * 0.14)];
  });
  const layer = (fill, dx, dy, grow) => <g fill={fill}>{puffs.map(([px, py, r], i) => <circle key={i} cx={r1(px + dx * r)} cy={r1(py + dy * r)} r={r1(r * grow)} />)}</g>;
  return (
    <>
      <rect x={x - 2.5} y={y - 17} width="5" height="18" fill="#7C4B28" />
      {layer('#1E4733', 0, 0, 1.14)}
      <rect x={r1(x - w / 2)} y={r1(cy - size * 0.2)} width={r1(w)} height={r1(size * 0.42)} rx={r1(size * 0.2)} fill="#1E4733" />
      {layer('#2F6A47', -0.12, -0.12, 0.92)}
      {layer('#67A05B', -0.34, -0.4, 0.44)}
    </>
  );
}

/** Small moving marks on water. Box: x, y, width, height. */
export function Ripples({ x, y, width, height, count, seed = 8 }) {
  const random = steady(seed);
  return Array.from({ length: count }, (_, i) => {
    const t = random() ** 0.8, w = (16 + 50 * t) * (0.6 + random()), px = x + random() * Math.max(0, width - w), py = y + 6 + (height - 12) * t;
    return <path key={i} className="drift" style={{ animationDelay: `${r1(-random() * 5)}s` }} d={`M${r1(px)} ${r1(py)}q${r1(w / 2)} ${r1(-3 - 3 * t)} ${r1(w)} 0q${r1(-w / 2)} ${r1(1.5 + t)} ${r1(-w)} 0Z`} fill={random() > 0.5 ? '#F1FCF6' : '#9ADBD2'} opacity={r1(0.45 + random() * 0.4)} />;
  });
}
