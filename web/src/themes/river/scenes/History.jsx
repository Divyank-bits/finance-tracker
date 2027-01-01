import { useEffect, useRef, useState } from 'react';
import { Boat, Fish } from './drawings.jsx';

// the river bends one way, then the other, so the rows join up
function riverPath(h, bend) {
  const a = 42 + bend, b = 42 - bend;
  return `M${a} -1V0C${a} ${h / 2} ${b} ${h / 2} ${b} ${h}V${h + 1}`;
}
const bank = (path) => path.replace(' -1V0', ' 0').replace(/V\d+$/, '');


export function DaySign({ name, first, bend, delay }) {
  const head = riverPath(44, bend * 10);
  return (
    <div style={{ position: 'relative', height: 44, animation: `slide .45s ${delay} ease both` }}>
      <svg width="390" height="44" viewBox="0 0 390 44" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
        <path d={bank(head)} stroke="var(--shore)" strokeWidth="44" strokeLinecap={first ? 'round' : 'butt'} />
        <path d={head} stroke="var(--water)" strokeWidth="35" strokeLinecap={first ? 'round' : 'butt'} />
        <path d="M6 13Q42 2 78 13V34Q42 23 6 34Z" fill="#B5652B" />
        <path d="M17 12V29M27 9V27M37 8V25M47 8V25M57 9V27M67 12V29" stroke="#7A3E16" strokeWidth="2.5" />
        <path d="M6 11Q42 0 78 11M6 35Q42 24 78 35" stroke="#7A3E16" strokeWidth="4" strokeLinecap="round" />
      </svg>
      <h2 style={{ position: 'absolute', left: 92, top: 12, margin: 0, fontSize: 20, fontWeight: 800, lineHeight: 1.1 }}>{name}</h2>
    </div>
  );
}

/** A stream from the river to one entry: the bigger the amount, the wider it is. */
export function Entry({ paise, inward, bend, delay, children }) {
  const path = riverPath(68, bend * 10);
  const width = Math.max(4, Math.min(20, 5 + 4.4 * Math.log10(Math.max(1, paise / 10000))));
  return (
    <div style={{ position: 'relative', height: 68, animation: `slide .45s ${delay} ease both` }}>
      <svg width="390" height="68" viewBox="0 0 390 68" fill="none" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
        <path d={bank(path)} stroke="var(--shore)" strokeWidth="44" />
        <path d="M42 26C66 26 70 40 104 38" stroke="var(--shore)" strokeWidth={width + 8} strokeLinecap="round" />
        <path d={path} stroke="var(--water)" strokeWidth="35" />
        <path d="M42 26C66 26 70 40 104 38" stroke="var(--water)" strokeWidth={width} strokeLinecap="round" />
        <path d={path} stroke="var(--foam)" strokeWidth="3" strokeDasharray="14 20" strokeLinecap="round" style={{ animation: 'flow34 1.3s linear infinite' }} />
        <path d="M50 27C68 28 72 40 104 38" stroke="var(--foam)" strokeWidth="2.5" strokeDasharray="10 24" strokeLinecap="round" style={{ animation: `flow34 1.1s linear infinite ${inward ? 'reverse' : 'normal'}` }} />
      </svg>
      <div style={{ position: 'absolute', left: 110, right: 8, top: 9 }}>{children}</div>
    </div>
  );
}

// the river opens into a lake with a shore all round, drawn to the width it has;
// its mouth is as wide as the river itself (35) and opens out gradually
export function HistoryEnd({ bend }) {
  const mouth = 42 - bend * 10;
  const box = useRef(null);
  const [width, setWidth] = useState(390);
  useEffect(() => {
    const watch = new ResizeObserver(([entry]) => setWidth(Math.max(260, Math.round(entry.contentRect.width))));
    watch.observe(box.current);
    return () => watch.disconnect();
  }, []);
  const w = width - 5;
  const left = mouth - 17.5, right = mouth + 17.5;
  // from the river's right bank, along the far shore, round the end, back along the near shore
  const shore = `M${right} 0C${right} 26 ${mouth + 34} 40 ${mouth + 68} 40C${w * 0.46} 48 ${w * 0.57} 28 ${w * 0.72} 38S${w - 50} 34 ${w - 22} 56`
    + `C${w + 2} 78 ${w - 8} 118 ${w - 46} 136C${w * 0.74} 164 ${w * 0.62} 134 ${w * 0.47} 152S${w * 0.2} 168 52 148`
    + `C16 132 3 108 5 84C7 56 ${left} 42 ${left} 0`;
  return (
    <div ref={box} style={{ position: 'relative', height: 176, marginTop: -1 }}>
      <svg width={width} height="176" fill="none" strokeLinecap="round" aria-hidden="true" style={{ display: 'block', overflow: 'visible' }}>
        <path d={shore} fill="var(--water)" stroke="var(--shore)" strokeWidth="9" strokeLinecap="butt" paintOrder="stroke" />
        {/* the current carries on from the river into the lake */}
        <path d={`M${mouth} 0C${mouth} 40 ${mouth + 18} 66 ${mouth + 74} 66`} stroke="var(--foam)" strokeWidth="3" strokeDasharray="14 20" style={{ animation: 'flow34 1.3s linear infinite' }} />
        {[[140, 0.76, 66, 1.9], [104, 0.88, 96, 2.6], [76, 0.66, 124, 2.2]].map(([from, to, y, seconds]) => (
          <line key={y} x1={from} y1={y} x2={w * to} y2={y} stroke="var(--foam)" strokeWidth="3" strokeDasharray="16 44" style={{ animation: `flow ${seconds}s linear infinite` }} />
        ))}
        {[0, 1.5].map((delay) => (
          <ellipse key={delay} cx="58" cy="96" rx="34" ry="12" stroke="var(--foam)" strokeWidth="2" style={{ transformBox: 'fill-box', transformOrigin: 'center', opacity: 0, animation: `ripple 3s ${delay}s ease-out infinite` }} />
        ))}
      </svg>
      <Boat style={{ position: 'absolute', left: w - 80, top: 74 }} />
      <Fish style={{ left: '40%', top: 102 }} />
    </div>
  );
}
